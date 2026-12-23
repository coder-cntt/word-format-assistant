
/* global Word */

import type { DocumentSpellingIssue } from "./spelling-orchestrator";

export interface HighlightSpellingResult {
  success: boolean;
  highlightedCount: number;
  message: string;
}

export async function highlightSpellingIssues(
  issues: DocumentSpellingIssue[]
): Promise<HighlightSpellingResult> {
  try {
    return await Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;

      paragraphs.load("items/text");
      await context.sync();

      let highlightedCount = 0;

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

        const actualText = paragraph.text.slice(
          issue.start,
          issue.start + issue.length
        );

        if (actualText !== issue.originalWord) {
          continue;
        }

        const matches = paragraph.search(issue.originalWord, {
          matchCase: true,
          matchWholeWord: true,
        });

        matches.load("items/text");
        await context.sync();

        if (matches.items.length === 0) {
          continue;
        }

        const occurrenceIndexes: number[] = [];
        let searchFrom = 0;

        while (searchFrom < paragraph.text.length) {
          const index = paragraph.text.indexOf(
            issue.originalWord,
            searchFrom
          );

          if (index === -1) break;

          const before = paragraph.text[index - 1];
          const after =
            paragraph.text[index + issue.originalWord.length];

          const isWordChar = (value: string | undefined) =>
            value !== undefined && /[\p{L}\p{N}_]/u.test(value);

          if (!isWordChar(before) && !isWordChar(after)) {
            occurrenceIndexes.push(index);
          }

          searchFrom = index + issue.originalWord.length;
        }

        const occurrenceIndex = occurrenceIndexes.indexOf(issue.start);

        if (
          occurrenceIndex === -1 ||
          matches.items.length !== occurrenceIndexes.length
        ) {
          continue;
        }

        const target = matches.items[occurrenceIndex];

        if (target.text !== issue.originalWord) {
          continue;
        }

        target.font.highlightColor = "#FFFF00";
        highlightedCount++;
      }

      await context.sync();

      return {
        success: true,
        highlightedCount,
        message: `Đã đánh dấu ${highlightedCount} vị trí nghi vấn chính tả.`,
      };
    });
  } catch (error) {
    return {
      success: false,
      highlightedCount: 0,
      message: error instanceof Error ? error.message : String(error),
    };
  }
}
