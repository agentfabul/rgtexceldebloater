import busboy from 'busboy';
import type { Request } from 'express';
import { AppError } from '../errors.js';
import type { Job } from '../jobs/types.js';
import type { JobService } from '../jobs/service.js';

/** Multipart overhead allowed on top of the file itself before Content-Length is rejected. */
const MULTIPART_SLACK_BYTES = 64 * 1024;

/**
 * Streams the multipart field "file" straight into the FileStore (never buffered in
 * memory) and creates the job. Resolves once the whole request body has been read.
 */
export async function receiveUpload(req: Request, service: JobService, maxUploadBytes: number): Promise<Job> {
  if (!req.is('multipart/form-data')) {
    throw new AppError(415, 'INVALID_REQUEST', 'Send the workbook as multipart/form-data in a field named "file".');
  }
  const declared = Number(req.headers['content-length']);
  if (Number.isFinite(declared) && declared > maxUploadBytes + MULTIPART_SLACK_BYTES) {
    throw tooLarge(maxUploadBytes);
  }

  let parser: busboy.Busboy;
  try {
    // Busboy truncates the file one byte past the limit; the FileStore then rejects it.
    parser = busboy({ headers: req.headers, limits: { files: 1, fileSize: maxUploadBytes + 1, fields: 5, fieldSize: 1024, parts: 10 } });
  } catch {
    throw new AppError(400, 'INVALID_REQUEST', 'Malformed multipart request.');
  }

  let created: Promise<Job> | undefined;
  const parsed = new Promise<void>((resolve, reject) => {
    parser.on('file', (field, stream, info) => {
      if (field !== 'file' || created) {
        stream.resume();
        return;
      }
      created = service.createFromUpload(info.filename ?? '', stream);
      // If the job is rejected before the stream is read (e.g. wrong extension), drain it
      // so the rest of the request can still be parsed and the error answered cleanly.
      created.catch(() => stream.resume());
    });
    parser.once('close', resolve);
    parser.once('error', (err) => reject(new AppError(400, 'INVALID_REQUEST', `Malformed multipart request: ${(err as Error).message}`)));
    req.once('aborted', () => reject(new AppError(400, 'UPLOAD_ABORTED', 'The upload was interrupted.')));
  });
  req.pipe(parser);

  try {
    await parsed;
  } catch (err) {
    const job = await created?.catch(() => undefined);
    if (job) await service.delete(job.id).catch(() => undefined);
    throw err;
  }
  if (!created) throw new AppError(400, 'NO_FILE', 'No file received. Send the workbook in a form field named "file".');
  return created;
}

export function tooLarge(maxUploadBytes: number): AppError {
  return new AppError(413, 'FILE_TOO_LARGE', `The file is larger than the ${Math.round(maxUploadBytes / (1024 * 1024))} MB upload limit.`);
}
