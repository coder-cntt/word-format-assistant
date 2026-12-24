
export type FormatCheckStatus =
  | "pass"
  | "fail"
  | "unknown";

export type FormatCheckSeverity =
  | "error"
  | "warning"
  | "info";

export interface FormatCheckIssue {
  id: string;
  ruleId: string;
  category: string;
  title: string;
  status: FormatCheckStatus;
  severity: FormatCheckSeverity;
  lineIndex?: number;
  message: string;
  actualValue: string | null;
  expectedValue: string | null;

  legalReference: string;
  paragraphNumber?: number;
  sectionNumber?: number;
  recommendation: string;
}

export interface FormatCheckCategoryResult {
  categoryId: string;
  categoryName: string;
  total: number;
  passed: number;
  failed: number;
  unknown: number;
  issues: FormatCheckIssue[];
}

export interface FormatCheckResult {
  documentName: string | null;
  checkedAt: string;

  legalBasis: string;

  totalRules: number;
  passedRules: number;
  failedRules: number;
  unknownRules: number;

  categories: FormatCheckCategoryResult[];
  issues: FormatCheckIssue[];
}
