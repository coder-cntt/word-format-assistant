
/* global Word, Office */

import type { DocumentSpellingIssue } from "./spelling-orchestrator";

export interface SpellingAnnotationResult {
  success: boolean;
  annotationCount: number;
  message: string;
}

export async function insertSpellingAnnotations(
  issues: DocumentSpellingIssue[]
): Promise<SpellingAnnotationResult> {
  try {
    const supportsWordApi17 =
      Office.context.requirements.isSetSupported("WordApi", "1.7");

    const supportsWordApi18 =
      Office.context.requirements.isSetSupported("WordApi", "1.8");

    if (!supportsWordApi17) {
      return {
        success: false,
        annotationCount: 0,
        message: "Word hiện tại chưa hỗ trợ WordApi 1.7.",
      };
  }

    return await Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items/text");

      await context.sync();

      const groupedIssues = new Map<number, DocumentSpellingIssue[]>();

      for (const issue of issues) {
        const index = issue.paragraphNumber - 1;

        if (
          index < 0 ||
          index >= paragraphs.items.length ||
          paragraphs.items[index].text !== issue.paragraphText
        ) {
          continue;
        }

        const actualText = issue.paragraphText.slice(
          issue.start,
          issue.start + issue.length
        );

        if (actualText !== issue.originalWord) {
          continue;
        }

        const current = groupedIssues.get(index) ?? [];
        current.push(issue);
        groupedIssues.set(index, current);
      }

      let annotationCount = 0;

      for (const [paragraphIndex, paragraphIssues] of groupedIssues) {
        const paragraph = paragraphs.items[paragraphIndex];

      const critiques: Word.Critique[] = paragraphIssues.map((issue) => {
        const critique: Word.Critique = {
          colorScheme: Word.CritiqueColorScheme.red,
          start: issue.start,
          length: issue.length,
        };

        if (supportsWordApi18) {
          critique.popupOptions = {
            brandingTextResourceId: "KT09.Branding",
            titleResourceId: "KT09.PopupTitle",
            subtitleResourceId: "KT09.PopupSubtitle",
            suggestions: [issue.replacement],
          };
        }

        return critique;
      });

        paragraph.insertAnnotations({ critiques });
        annotationCount += critiques.length;
      }

      await context.sync();

    return {
      success: true,
      annotationCount,
      message: supportsWordApi18
        ? `Đã tạo ${annotationCount} đề xuất chính tả có popup.`
        : `Đã tạo ${annotationCount} dấu đánh dấu. Word chưa hỗ trợ popup WordApi 1.8.`,
    };
    });
  } catch (error) {
    return {
      success: false,
      annotationCount: 0,
      message: error instanceof Error ? error.message : String(error),
    };
  }
}
