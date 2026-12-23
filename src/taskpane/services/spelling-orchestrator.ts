
import { checkSpellingWithAI } from "./spelling-ai-client";

export interface SpellingParagraphInput {
  paragraphNumber: number;
  text: string;
  previousParagraphText: string | null;
  nextParagraphText: string | null;
}

export interface DocumentSpellingIssue {
  id: string;
  paragraphNumber: number;
  originalWord: string;
  replacement: string;
  start: number;
  length: number;
  message: string;
  paragraphText: string;
  previousParagraphText: string | null;
  nextParagraphText: string | null;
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
      if (
        !Number.isInteger(suggestion.start) ||
        !Number.isInteger(suggestion.length) ||
        suggestion.start < 0 ||
        suggestion.length <= 0 ||
        suggestion.start + suggestion.length > paragraph.text.length ||
        !suggestion.original ||
        !suggestion.replacement ||
        suggestion.original === suggestion.replacement 
      ) {
        continue;
      }

      const original = paragraph.text.slice(
        suggestion.start,
        suggestion.start + suggestion.length
      );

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
        message: suggestion.explanation,
        paragraphText: paragraph.text,
        previousParagraphText: paragraph.previousParagraphText,
        nextParagraphText: paragraph.nextParagraphText,
      });
    }
  }

  return {
    paragraphCount: paragraphs.length,
    issues,
  };
}
