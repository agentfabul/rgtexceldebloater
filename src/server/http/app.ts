import express, { type ErrorRequestHandler, type Request, type Response } from 'express';
import helmet from 'helmet';
import { pipeline } from 'node:stream/promises';
import { DebloatError, RULES, RULE_IDS, type RuleId, type RuleOptions } from '../../engine/index.js';
import { AppError, jobNotFound } from '../errors.js';
import { isJobId } from '../jobs/ids.js';
import type { JobService } from '../jobs/service.js';
import type { Job } from '../jobs/types.js';
import type { ConfigView, JobRef, JobStatusView, RulesResponse } from '../../shared/apiTypes.js';
import { UploadTooLargeError } from '../persistence/types.js';
import { localAccessGuard } from './access.js';
import { receiveUpload, tooLarge } from './upload.js';

export interface AppOptions {
  service: JobService;
  maxUploadBytes: number;
  jobTtlMs: number;
  /** Serves the browser UI when set: static files (index.html, CSS) and compiled scripts. */
  web?: { staticDir: string; scriptDir: string };
  /** Desktop app mode: only the app window (holding this per-launch secret) may use the server. */
  desktop?: { accessToken: string };
}

/** Status view of a job: what GET /api/jobs/:id returns. The analysis has its own endpoint. */
function statusView(job: Job): JobStatusView {
  return {
    id: job.id,
    status: job.status,
    stage: job.stage,
    progress: job.progress,
    fileName: job.originalName,
    inputBytes: job.inputBytes,
    rules: job.rules,
    createdAt: job.createdAt,
    updatedAt: job.updatedAt,
    expiresAt: job.expiresAt,
    ...(job.error ? { error: job.error } : {}),
    ...(job.result ? { result: job.result } : {}),
  };
}

/** Validates `{ rules?: { RULE_ID: boolean } }`. Missing rules use the defaults. */
export function parseRulesBody(body: unknown): Partial<RuleOptions> {
  if (body === undefined || body === null || (typeof body === 'object' && Object.keys(body).length === 0)) return {};
  if (typeof body !== 'object' || Array.isArray(body)) throw invalid(['The body must be a JSON object.']);
  const { rules, ...rest } = body as Record<string, unknown>;
  const problems = Object.keys(rest).map((k) => `Unknown field "${k}".`);
  if (rules === undefined) {
    if (problems.length) throw invalid(problems);
    return {};
  }
  if (typeof rules !== 'object' || rules === null || Array.isArray(rules)) throw invalid([...problems, '"rules" must be an object.']);
  const out: Partial<RuleOptions> = {};
  for (const [key, value] of Object.entries(rules)) {
    if (!(RULE_IDS as readonly string[]).includes(key)) problems.push(`Unknown rule "${key}". Known rules: ${RULE_IDS.join(', ')}.`);
    else if (typeof value !== 'boolean') problems.push(`Rule "${key}" must be true or false.`);
    else out[key as RuleId] = value;
  }
  if (problems.length) throw invalid(problems);
  return out;
}

const invalid = (details: string[]) => new AppError(400, 'VALIDATION_ERROR', 'The request body is invalid.', details);

function sendError(res: Response, status: number, code: string, message: string, details?: unknown): void {
  if (res.headersSent) {
    res.destroy();
    return;
  }
  res.status(status).json({ error: { code, message, ...(details === undefined ? {} : { details }) } });
}

/** Engine errors raised while validating an upload. */
function debloatErrorStatus(err: DebloatError): number {
  return err.code === 'UNSUPPORTED_FORMAT' ? 415 : 422;
}

export function createApp({ service, maxUploadBytes, jobTtlMs, web, desktop }: AppOptions): express.Express {
  const app = express();
  app.disable('x-powered-by');
  app.use(
    helmet({
      contentSecurityPolicy: {
        // The app is served over plain http on 127.0.0.1 (browser or desktop window), where
        // upgrading requests to https would break the page. Re-enable with HSTS if ever served over https.
        directives: { upgradeInsecureRequests: null },
      },
      strictTransportSecurity: false,
    }),
  );
  // No CORS middleware: the API is same-origin only (the UI is served by this server).
  if (desktop) app.use(localAccessGuard(desktop.accessToken));

  if (web) {
    app.use('/js', express.static(web.scriptDir, { index: false }));
    app.use(express.static(web.staticDir));
  }

  app.get('/health', (_req, res) => {
    res.json({ status: 'ok' });
  });

  const api = express.Router();
  api.use((_req, res, next) => {
    res.set('Cache-Control', 'no-store');
    next();
  });

  api.get('/rules', (_req, res) => {
    res.json({ data: [...RULES] } satisfies RulesResponse);
  });

  api.get('/config', (_req, res) => {
    res.json({ maxUploadBytes, jobTtlMinutes: Math.round(jobTtlMs / 60_000), desktop: Boolean(desktop) } satisfies ConfigView);
  });

  api.post('/jobs', async (req, res) => {
    const job = await receiveUpload(req, service, maxUploadBytes);
    res.status(202).location(`/api/jobs/${job.id}`).json({ jobId: job.id } satisfies JobRef);
  });

  api.param('id', (_req, _res, next, id: string) => {
    next(isJobId(id) ? undefined : jobNotFound());
  });

  api.get('/jobs/:id', async (req: Request<{ id: string }>, res) => {
    res.json(statusView(await service.get(req.params.id)));
  });

  api.get('/jobs/:id/analysis', async (req: Request<{ id: string }>, res) => {
    const job = await service.get(req.params.id);
    if (!job.analysis) throw new AppError(409, 'JOB_NOT_READY', `The analysis is not available (status: ${job.status}).`);
    res.json(job.analysis);
  });

  api.post('/jobs/:id/debloat', express.json({ limit: '16kb' }), async (req: Request<{ id: string }>, res) => {
    const job = await service.startDebloat(req.params.id, parseRulesBody(req.body));
    res.status(202).location(`/api/jobs/${job.id}`).json({ jobId: job.id } satisfies JobRef);
  });

  api.get('/jobs/:id/download', async (req: Request<{ id: string }>, res) => {
    const download = await service.openDownload(req.params.id);
    res.status(200);
    res.attachment(download.fileName);
    res.type(download.contentType);
    res.set('Content-Length', String(download.bytes));
    try {
      await pipeline(download.stream, res);
    } catch {
      // The client went away mid-download; nothing to answer.
    }
  });

  api.delete('/jobs/:id', async (req: Request<{ id: string }>, res) => {
    await service.delete(req.params.id);
    res.status(204).end();
  });

  app.use('/api', api);

  app.use((_req, res) => {
    sendError(res, 404, 'NOT_FOUND', 'No such endpoint.');
  });

  const errorHandler: ErrorRequestHandler = (err: unknown, _req, res, _next) => {
    if (err instanceof AppError) return sendError(res, err.status, err.code, err.message, err.details);
    if (err instanceof DebloatError) return sendError(res, debloatErrorStatus(err), err.code, err.message);
    if (err instanceof UploadTooLargeError) {
      const e = tooLarge(maxUploadBytes);
      return sendError(res, e.status, e.code, e.message);
    }
    const type = (err as { type?: unknown } | null)?.type;
    if (type === 'entity.parse.failed') return sendError(res, 400, 'INVALID_JSON', 'The request body is not valid JSON.');
    if (type === 'entity.too.large') return sendError(res, 413, 'BODY_TOO_LARGE', 'The request body is too large.');
    console.error('Unhandled API error:', err);
    sendError(res, 500, 'INTERNAL_ERROR', 'Something went wrong on the server.');
  };
  app.use(errorHandler);

  return app;
}
