
/* global Word */

import type { DocumentSpellingIssue } from "./spelling-orchestrator";

export interface SpellingHighlightResult {
  success: boolean;
  highlightCount: number;
  message: string;
}

export async function highlightSpellingIssues(
  issues: DocumentSpellingIssue[]
): Promise<SpellingHighlightResult> {
  if (issues.length === 0) {
    return {
      success: true,
      highlightCount: 0,
      message: "Không phát hiện lỗi chính tả cần đánh dấu.",
    };
  }

  try {
    return await Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items/text");
      await context.sync();

      const pending: {
        issue: DocumentSpellingIssue;
        matches: Word.RangeCollection;
        occurrenceIndex: number;
      }[] = [];

      const processed = new Set<string>();

      // Xác minh nội dung và vị trí trước khi tìm từ sai.
      for (const issue of issues) {
        const paragraphIndex = issue.paragraphNumber - 1;

        if (
          paragraphIndex < 0 ||
          paragraphIndex >= paragraphs.items.length
        ) {
          continue;
        }

        const paragraph = paragraphs.items[paragraphIndex];

        if (paragraph.text !== issue.paragraphText) {
          continue;
        }

        const actualText = issue.paragraphText.slice(
          issue.start,
          issue.start + issue.length
        );

        if (
          actualText !== issue.originalWord ||
          issue.length <= 0
        ) {
          continue;
        }

        const key =
          `${issue.paragraphNumber}:${issue.start}:${issue.length}`;

        if (processed.has(key)) {
          continue;
        }

        processed.add(key);

        // Xác định lần xuất hiện của từ trong đoạn.
        const occurrenceIndex = issue.paragraphText
          .slice(0, issue.start)
          .split(issue.originalWord).length - 1;

        const matches = paragraph.search(issue.originalWord, {
          matchCase: true,
          matchWholeWord: true,
        });

        matches.load("items/text");

        pending.push({
          issue,
          matches,
          occurrenceIndex,
        });
      }

      await context.sync();

      let highlightCount = 0;

      // Chỉ bôi màu những từ đã xác minh đúng vị trí.
      for (const item of pending) {
        const matchedRange =
          item.matches.items[item.occurrenceIndex];

        if (
          !matchedRange ||
          matchedRange.text !== item.issue.originalWord
        ) {
          continue;
        }

        matchedRange.font.highlightColor = "#FFF2CC";
        highlightCount++;
      }

      await context.sync();

      return {
        success: true,
        highlightCount,
        message:
          `Đã đánh dấu ${highlightCount} từ nghi vấn chính tả.`,
      };
    });
  } catch (error) {
    return {
      success: false,
      highlightCount: 0,
      message:
        error instanceof Error ? error.message : String(error),
    };
  }
}
