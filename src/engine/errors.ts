/** Stable machine-readable error codes surfaced to the CLI and (later) the API. */
export type DebloatErrorCode =
  | 'UNSUPPORTED_FORMAT'
  | 'PASSWORD_PROTECTED'
  | 'CORRUPT_FILE'
  | 'INTEGRITY_FAILED'
  | 'LIMIT_EXCEEDED';

export class DebloatError extends Error {
  readonly code: DebloatErrorCode;

  constructor(code: DebloatErrorCode, message: string, options?: { cause?: unknown }) {
    super(message, options);
    this.name = 'DebloatError';
    this.code = code;
  }
}

export class UnsupportedFileError extends DebloatError {
  constructor(message: string) {
    super('UNSUPPORTED_FORMAT', message);
    this.name = 'UnsupportedFileError';
  }
}

export class PasswordProtectedError extends DebloatError {
  constructor() {
    super(
      'PASSWORD_PROTECTED',
      'This workbook is password-protected (encrypted). Remove the password in Excel (File > Info > Protect Workbook) and try again.',
    );
    this.name = 'PasswordProtectedError';
  }
}

export class CorruptFileError extends DebloatError {
  constructor(message: string, options?: { cause?: unknown }) {
    super('CORRUPT_FILE', message, options);
    this.name = 'CorruptFileError';
  }
}

export class IntegrityError extends DebloatError {
  readonly failures: string[];

  constructor(failures: string[]) {
    super('INTEGRITY_FAILED', `Integrity verification failed: ${failures.slice(0, 5).join('; ')}`);
    this.name = 'IntegrityError';
    this.failures = failures;
  }
}

export class LimitExceededError extends DebloatError {
  constructor(message: string) {
    super('LIMIT_EXCEEDED', message);
    this.name = 'LimitExceededError';
  }
}
