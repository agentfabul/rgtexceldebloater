/**
 * Excel Debloater engine — public API.
 * Pure processing on local file paths: no HTTP, storage or UI concerns.
 */
export { analyzeWorkbook, debloatWorkbook } from './debloat.js';
export { RULES, RULE_IDS, DEFAULT_RULES, resolveRules } from './rules.js';
export type { RuleId, RuleInfo, RuleOptions } from './rules.js';
export { assertSupportedExtension, assertWorkbookSignature, SUPPORTED_EXTENSIONS } from './validate.js';
export {
  DebloatError,
  UnsupportedFileError,
  PasswordProtectedError,
  CorruptFileError,
  IntegrityError,
  LimitExceededError,
} from './errors.js';
export type { DebloatErrorCode } from './errors.js';
export type * from './types.js';
