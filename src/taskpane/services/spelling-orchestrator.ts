
import { checkSpellingWithAI } from "./spelling-ai-client";

export interface SpellingParagraphInput {
  paragraphNumber: number;
  text: string;
}

export interface DocumentSpellingIssue {
  id: string;
  paragraphNumber: number;
  originalWord: string;
  replacement: string;
  start: number;
  length: number;
  confidence: number;
  message: string;
}

export interface DocumentSpellingResult {
  paragraphCount: number;
  issues: DocumentSpellingIssue[];
}

export async function checkDocumentSpelling(
  paragraphs: SpellingParagraphInput[]
): Promise<DocumentSpellingResult> {
  const issues: DocumentSpellingIssue[] = [];

  for (const paragraph of paragraphs) {
    if (!paragraph.text.trim()) {
      continue;
    }

    const result = await checkSpellingWithAI(paragraph.text);

    for (const suggestion of result.suggestions) {
      // Bảo vệ kết quả khỏi vị trí không hợp lệ do model trả về.
      if (
        suggestion.start < 0 ||
        suggestion.length <= 0 ||
        suggestion.start + suggestion.length > paragraph.text.length
      ) {
        continue;
      }

      const original = paragraph.text.slice(
        suggestion.start,
        suggestion.start + suggestion.length
      );

      // Chỉ nhận đề xuất khớp với nội dung gốc.
      if (original !== suggestion.original) {
        continue;
      }

      issues.push({
        id: `ai-${paragraph.paragraphNumber}-${suggestion.start}`,
        paragraphNumber: paragraph.paragraphNumber,
        originalWord: suggestion.original,
        replacement: suggestion.replacement,
        start: suggestion.start,
        length: suggestion.length,
        confidence: suggestion.confidence,
        message: suggestion.explanation,
      });
    }
  }

  return {
    paragraphCount: paragraphs.length,
    issues,
  };
}
