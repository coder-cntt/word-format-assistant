
/* global Word */

import type { DocumentSpellingIssue } from "./spelling-orchestrator";

export interface ApplySpellingResult {
  success: boolean;
  message: string;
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
      const previousParagraph =
        paragraphIndex > 0
          ? paragraphs.items[paragraphIndex - 1]
          : null;
      const nextParagraph =
        paragraphIndex < paragraphs.items.length - 1
          ? paragraphs.items[paragraphIndex + 1]
          : null;

      if (currentParagraph.text !== issue.paragraphText) {
        return {
          success: false,
          message:
            "Đoạn văn đã thay đổi. Vui lòng kiểm tra chính tả lại.",
        };
      }

      const currentPreviousText = previousParagraph
        ? previousParagraph.text
        : null;

      const currentNextText = nextParagraph
        ? nextParagraph.text
        : null;

      if (
        currentPreviousText !== issue.previousParagraphText ||
        currentNextText !== issue.nextParagraphText
      ) {
        return {
          success: false,
          message:
            "Ngữ cảnh đoạn văn đã thay đổi. Không thực hiện sửa để tránh nhầm vị trí.",
        };
      }

      const matches = currentParagraph.search(issue.originalWord, {
        matchCase: true,
        matchWholeWord: true,
      });

      matches.load("items/text");
      await context.sync();

      if (matches.items.length !== 1) {
        return {
          success: false,
          message:
            "Không tìm thấy duy nhất một vị trí khớp với từ cần sửa. Không có nội dung nào bị thay đổi.",
        };
      }

      const matchedRange = matches.items[0];

      if (matchedRange.text !== issue.originalWord) {
        return {
          success: false,
          message:
            "Nội dung tại vị trí cần sửa không còn khớp với đề xuất AI.",
        };
      }

      matchedRange.insertText(
        issue.replacement,
        Word.InsertLocation.replace
      );

      await context.sync();

      return {
        success: true,
        message: `Đã thay "${issue.originalWord}" bằng "${issue.replacement}".`,
      };
    });
  } catch (error) {
    return {
      success: false,
      message:
        error instanceof Error ? error.message : String(error),
    };
  }
}
