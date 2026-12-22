// import type {
//   DocumentModel,
//   DocumentReadResult,
//   PageSetupSnapshot,
//   SectionSnapshot,
//   ParagraphSnapshot,
// } from "../models/document-model";
import type { DocumentElementType } from "./document-issue";

export type RuleCategory =
  | "page"
  | "font"
  | "paragraph"
  | "structure"
  | "content"
  | "capitalization"
  | "table"
  | "header-footer";

export type RuleOperator =
  "equals" | "notEquals" | "greaterThan" | "lessThan" | "between" | "contains" | "matches";

export interface RuleSource {
  regulationName: string;
  annex?: string;
  section?: string;
  item?: string;
  page?: number;
  version?: string;
  effectiveDate?: string;
  url?: string;
}

export interface RuleDefinition {
  id: string;
  name: string;
  description: string;

  category: RuleCategory;
  severity: "error" | "warning" | "info";

  applicableProfiles: string[];
  targetElements: DocumentElementType[];

  property: string;
  operator: RuleOperator;
  expectedValue: unknown;

  source: RuleSource;

  enabled: boolean;
}
