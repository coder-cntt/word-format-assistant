
/* global Word */

import type { DocumentSpellingIssue } from "./spelling-orchestrator";

export interface ApplySpellingResult {
  success: boolean;
  message: string;
  updatedParagraphText?: string;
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

export async function applySpellingSuggestion(
  issue: DocumentSpellingIssue
): Promise<ApplySpellingResult> {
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
          message: "Không tìm thấy đoạn văn ban đầu. Vui lòng kiểm tra lại.",
        };
      }

      const currentParagraph = paragraphs.items[paragraphIndex];
      const currentText = currentParagraph.text;

      // Chỉ tiếp tục nếu đoạn văn vẫn khớp với phiên bản
      // mới nhất được quản lý trong danh sách đề xuất.
      if (currentText !== issue.paragraphText) {
        return {
          success: false,
          message:
            "Nội dung đoạn văn đã thay đổi ngoài dự kiến. Vui lòng kiểm tra chính tả lại.",
        };
      }

      // Xác định đúng vị trí từ sai dựa trên offset hiện tại.
      const actualText = currentText.slice(
        issue.start,
        issue.start + issue.length
      );

      if (actualText !== issue.originalWord) {
        return {
          success: false,
          message:
            "Từ tại vị trí đề xuất không còn khớp. Không thực hiện sửa.",
        };
      }

      // Tìm các lần xuất hiện đúng từ độc lập trong đoạn.
      const occurrences = findWholeWordOccurrenceIndexes(
        currentText,
        issue.originalWord
      );

      const occurrenceIndex = occurrences.indexOf(issue.start);

      if (occurrenceIndex === -1) {
        return {
          success: false,
          message: "Không xác định được vị trí chính xác của từ cần sửa.",
        };
      }

      const matches = currentParagraph.search(issue.originalWord, {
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
            "Số vị trí khớp trong Word không thống nhất với văn bản. Không thực hiện sửa.",
        };
      }

      const matchedRange = matches.items[occurrenceIndex];

      if (matchedRange.text !== issue.originalWord) {
        return {
          success: false,
          message: "Nội dung từ cần sửa không còn khớp với đề xuất AI.",
        };
      }

      matchedRange.insertText(
        issue.replacement,
        Word.InsertLocation.replace
      );

      await context.sync();

      // Đọc lại đoạn văn sau khi thay thế để cập nhật
      // vị trí các đề xuất còn lại.
      currentParagraph.load("text");
      await context.sync();

      return {
        success: true,
        message: `Đã thay "${issue.originalWord}" bằng "${issue.replacement}".`,
        updatedParagraphText: currentParagraph.text,
      };
    });
  } catch (error) {
    return {
      success: false,
      message: error instanceof Error ? error.message : String(error),
    };
  }
}
