export const RULE_IDS = [
  'TRAILING_EMPTY_ROWS',
  'EMPTY_STYLED_CELLS',
  'ROW_SPANS',
  'DIMENSION',
  'RANGE_TRIMMING',
  'CALC_CHAIN',
  'METADATA',
] as const;

export type RuleId = (typeof RULE_IDS)[number];

export type RuleOptions = Record<RuleId, boolean>;

export interface RuleInfo {
  id: RuleId;
  title: string;
  description: string;
  defaultEnabled: boolean;
  warning?: string;
}

export const RULES: readonly RuleInfo[] = [
  {
    id: 'TRAILING_EMPTY_ROWS',
    title: 'Trailing empty rows',
    description: 'Remove rows after the last row that holds a value or formula. Blank rows inside the data are kept.',
    defaultEnabled: true,
  },
  {
    id: 'EMPTY_STYLED_CELLS',
    title: 'Empty styled cells',
    description: 'Remove empty formatted cells more than 2 columns to the right of the last column with data.',
    defaultEnabled: true,
  },
  {
    id: 'ROW_SPANS',
    title: 'Row spans',
    description: 'Remove the optional "spans" hint attribute from rows.',
    defaultEnabled: true,
  },
  {
    id: 'DIMENSION',
    title: 'Sheet dimension',
    description: 'Rewrite each sheet\'s declared used range to the real used range.',
    defaultEnabled: true,
  },
  {
    id: 'RANGE_TRIMMING',
    title: 'Conditional format / validation ranges',
    description: 'Shrink conditional formatting and data validation ranges that reach far beyond the used range. Rules are kept.',
    defaultEnabled: true,
  },
  {
    id: 'CALC_CHAIN',
    title: 'Calculation chain',
    description: 'Remove the calculation chain cache (xl/calcChain.xml). Excel rebuilds it on open.',
    defaultEnabled: true,
  },
  {
    id: 'METADATA',
    title: 'Metadata',
    description: 'Remove the thumbnail preview, unreferenced printer settings and unused named cell styles.',
    defaultEnabled: false,
    warning: 'Removes the file preview thumbnail and named cell styles that no cell uses. They will no longer appear in Excel\'s Cell Styles gallery.',
  },
];

export const DEFAULT_RULES: RuleOptions = Object.fromEntries(
  RULES.map((r) => [r.id, r.defaultEnabled]),
) as RuleOptions;

export function resolveRules(partial: Partial<RuleOptions> | undefined): RuleOptions {
  return { ...DEFAULT_RULES, ...(partial ?? {}) };
}
