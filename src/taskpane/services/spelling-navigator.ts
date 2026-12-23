
/* global Word */

import type { DocumentSpellingIssue } from "./spelling-orchestrator";

export interface NavigateSpellingResult {
  success: boolean;
  message: string;
}

function isWordCharacter(value: string | undefined): boolean {
  return value !== undefined && /[\p{L}\p{N}_]/u.test(value);
}

function findWholeWordOccurrenceIndexes(
  text: string,
  word: string
): number[] {
  const indexes: number[] = [];
  let searchFrom = 0;

  while (searchFrom < text.length) {
    const index = text.indexOf(word, searchFrom);

    if (index === -1) {
      break;
    }

    const before = index > 0 ? text[index - 1] : undefined;
    const after = text[index + word.length];

    if (!isWordCharacter(before) && !isWordCharacter(after)) {
      indexes.push(index);
    }

    searchFrom = index + word.length;
  }

  return indexes;
}

export async function navigateToSpellingIssue(
  issue: DocumentSpellingIssue
): Promise<NavigateSpellingResult> {
  try {
    return await Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;

      paragraphs.load("items/text");
      await context.sync();

      const paragraphIndex = issue.paragraphNumber - 1;

      if (
        paragraphIndex < 0 ||
        paragraphIndex >= paragraphs.items.length
      ) {
        return {
          success: false,
          message: "Không tìm thấy đoạn văn chứa từ cần kiểm tra.",
        };
      }

      const paragraph = paragraphs.items[paragraphIndex];
      const currentText = paragraph.text;

      if (currentText !== issue.paragraphText) {
        return {
          success: false,
          message:
            "Đoạn văn đã thay đổi. Vui lòng kiểm tra chính tả lại.",
        };
      }

      const actualText = currentText.slice(
        issue.start,
        issue.start + issue.length
      );

      if (actualText !== issue.originalWord) {
        return {
          success: false,
          message: "Từ cần tìm không còn khớp với đề xuất AI.",
        };
      }

      const occurrences = findWholeWordOccurrenceIndexes(
        currentText,
        issue.originalWord
      );

      const occurrenceIndex = occurrences.indexOf(issue.start);

      if (occurrenceIndex === -1) {
        return {
          success: false,
          message: "Không xác định được vị trí từ cần tìm.",
        };
      }

      const matches = paragraph.search(issue.originalWord, {
        matchCase: true,
        matchWholeWord: true,
      });

      matches.load("items/text");
      await context.sync();

      if (
        matches.items.length !== occurrences.length ||
        occurrenceIndex >= matches.items.length
      ) {
        return {
          success: false,
          message:
            "Không xác định được vị trí duy nhất của từ trong Word.",
        };
      }

      const targetRange = matches.items[occurrenceIndex];

      if (targetRange.text !== issue.originalWord) {
        return {
          success: false,
          message: "Từ trong Word không khớp với đề xuất AI.",
        };
      }

      targetRange.select();
      await context.sync();

      return {
        success: true,
        message: `Đã tìm đến từ "${issue.originalWord}" trong Word.`,
      };
    });
  } catch (error) {
    return {
      success: false,
      message: error instanceof Error ? error.message : String(error),
    };
  }
}
