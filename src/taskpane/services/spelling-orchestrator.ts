
import { COMMON_DICTIONARY } from "../data/spelling/common-dictionary";
import type { SpellingIssue } from "../models/spelling";
import { createDictionaryIndex } from "./dictionary-service";
import { checkSpelling } from "./spell-checker";

export interface SpellingParagraphInput {
  paragraphNumber: number;
  text: string;
}

export interface DocumentSpellingIssue extends SpellingIssue {
  paragraphNumber: number;
}

export interface DocumentSpellingResult {
  paragraphCount: number;
  totalWords: number;
  checkedWords: number;
  issues: DocumentSpellingIssue[];
}

export function checkDocumentSpelling(
  paragraphs: SpellingParagraphInput[]
): DocumentSpellingResult {
  const dictionaryIndex = createDictionaryIndex(COMMON_DICTIONARY);

  let totalWords = 0;
  let checkedWords = 0;

  const issues: DocumentSpellingIssue[] = [];

  for (const paragraph of paragraphs) {
    if (!paragraph.text.trim()) {
      continue;
    }

    const result = checkSpelling(paragraph.text, dictionaryIndex);

    totalWords += result.totalWords;
    checkedWords += result.checkedWords;

    for (const issue of result.issues) {
      issues.push({
        ...issue,
        paragraphNumber: paragraph.paragraphNumber,
      });
    }
  }

  return {
    paragraphCount: paragraphs.length,
    totalWords,
    checkedWords,
    issues,
  };
}
