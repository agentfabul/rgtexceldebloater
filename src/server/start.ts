import { createServer, type Server } from 'node:http';
import type { AddressInfo } from 'node:net';
import { fileURLToPath } from 'node:url';
import type { ServerConfig } from './config.js';
import { createApp } from './http/app.js';
import { ChildProcessExecutor } from './jobs/executor.js';
import { JobService } from './jobs/service.js';
import { lockDataDir } from './persistence/dataDirLock.js';
import { MemoryJobRepository } from './persistence/memoryJobRepository.js';
import { TempFileStore } from './persistence/tempFileStore.js';

const SWEEP_INTERVAL_MS = 60_000;
/** Generous so large uploads over slow links are not cut off (Node's default is 5 minutes). */
const REQUEST_TIMEOUT_MS = 60 * 60_000;

export interface StartOptions {
  config: ServerConfig;
  /** If the configured port is taken, listen on any free port instead of failing. */
  fallbackToRandomPort?: boolean;
  /** Desktop app mode (see localAccessGuard). */
  desktop?: { accessToken: string };
}

export interface RunningServer {
  port: number;
  url: string;
  /** Stops the server, cancels running jobs and deletes all temp files. */
  stop(): Promise<void>;
}

const fromHere = (relative: string) => fileURLToPath(new URL(relative, import.meta.url));

/** Starts the web UI + API. Used by `npm start` and by the desktop app. */
export async function startServer({ config, fallbackToRandomPort = false, desktop }: StartOptions): Promise<RunningServer> {
  // Before anything touches the data folder: startup cleanup must never see another live
  // server's job folders as leftovers.
  const lock = await lockDataDir(config.dataDir);
  try {
    return await startLocked(config, fallbackToRandomPort, desktop, lock.release);
  } catch (err) {
    await lock.release();
    throw err;
  }
}

async function startLocked(
  config: ServerConfig,
  fallbackToRandomPort: boolean,
  desktop: StartOptions['desktop'],
  releaseLock: () => Promise<void>,
): Promise<RunningServer> {
  const files = new TempFileStore(config.dataDir);
  await files.init();
  const service = new JobService({
    repo: new MemoryJobRepository(),
    files,
    executor: new ChildProcessExecutor({
      workerScript: fromHere('./jobs/worker.js'),
      timeoutMs: config.jobTimeoutMs,
      maxMemoryMb: config.workerMaxMemoryMb,
    }),
    maxUploadBytes: config.maxUploadBytes,
    ttlMs: config.jobTtlMs,
    concurrency: config.concurrency,
    maxJobs: config.maxJobs,
  });
  await service.init();
  service.startCleanup(SWEEP_INTERVAL_MS);

  const app = createApp({
    service,
    maxUploadBytes: config.maxUploadBytes,
    jobTtlMs: config.jobTtlMs,
    web: { staticDir: fromHere('../../web'), scriptDir: fromHere('../browser') },
    ...(desktop ? { desktop } : {}),
  });
  const server = createServer(app);
  server.requestTimeout = REQUEST_TIMEOUT_MS;

  let port: number;
  try {
    port = await listen(server, config.port, config.host).catch((err: NodeJS.ErrnoException) => {
      if (err.code === 'EADDRINUSE' && fallbackToRandomPort) return listen(server, 0, config.host);
      throw err;
    });
  } catch (err) {
    await service.shutdown();
    throw err;
  }

  return {
    port,
    url: `http://${config.host}:${port}`,
    async stop() {
      server.close();
      server.closeAllConnections();
      await service.shutdown();
      await releaseLock();
    },
  };
}

function listen(server: Server, port: number, host: string): Promise<number> {
  return new Promise((resolve, reject) => {
    const onError = (err: Error) => {
      server.off('listening', onListening);
      reject(err);
    };
    const onListening = () => {
      server.off('error', onError);
      resolve((server.address() as AddressInfo).port);
    };
    server.once('error', onError);
    server.once('listening', onListening);
    server.listen(port, host);
  });
}
