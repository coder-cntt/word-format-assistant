import type { DocumentModel } from "./document-model";

export type IssueSeverity = "error" | "warning" | "info";

export type IssueStatus = "detected" | "approved" | "rejected" | "fixed" | "ignored";

export type DocumentElementType =
  "document" | "section" | "paragraph" | "text" | "table" | "header" | "footer";

export interface DocumentIssue {
  id: string;
  ruleId: string;

  severity: IssueSeverity;
  status: IssueStatus;

  elementType: DocumentElementType;
  elementIndex?: number;

  title: string;
  description: string;

  currentValue?: string | number | boolean | null;
  expectedValue?: string | number | boolean | null;

  source?: {
    documentName?: string;
    regulationName: string;
    annex?: string;
    section?: string;
    item?: string;
    page?: number;
    version?: string;
    effectiveDate?: string;
  };

  detectedAt: string;
}

export interface DocumentCheckResult {
  document: DocumentModel;
  issues: DocumentIssue[];

  summary: {
    total: number;
    errors: number;
    warnings: number;
    infos: number;
  };

  checkedAt: string;
}
