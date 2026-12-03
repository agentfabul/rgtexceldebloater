/** An error with a stable code and the HTTP status the API should answer with. */
export class AppError extends Error {
  constructor(
    readonly status: number,
    readonly code: string,
    message: string,
    readonly details?: unknown,
  ) {
    super(message);
    this.name = 'AppError';
  }
}

export const jobNotFound = (): AppError =>
  new AppError(404, 'JOB_NOT_FOUND', 'Job not found. It may have expired or been deleted.');
