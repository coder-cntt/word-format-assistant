
export type DocumentComponentType =
  | "national-header"
  | "national-motto"
  | "agency-name"
  | "document-number"
  | "place-date"
  | "document-type"
  | "document-summary"
  | "legal-basis"
  | "chapter-heading"
  | "section-heading"
  | "article-heading"
  | "clause-heading"
  | "body"
  | "signing-authority"
  | "signer-name"
  | "recipient-heading"
  | "recipient-list"
  | "unknown";

export type RecognitionConfidence =
  | "high"
  | "medium"
  | "low";

export interface ClassifiedParagraph {
  paragraphNumber: number;
  text: string;
  lineIndex: number;
  component: DocumentComponentType;
  confidence: RecognitionConfidence;

  reason: string;
}

export interface DocumentClassificationResult {
  totalParagraphs: number;

  recognizedParagraphs: number;
  unrecognizedParagraphs: number;

  paragraphs: ClassifiedParagraph[];
}
