
/* global Word, Office */

import type { DocumentSpellingIssue } from "./spelling-orchestrator";

export interface SpellingAnnotationResult {
  success: boolean;
  annotationCount: number;
  message: string;
}

async function insertWordAnnotations(
  issues: DocumentSpellingIssue[]
): Promise<number> {
  if (!Office.context.requirements.isSetSupported("WordApi", "1.7")) {
    throw new Error("Word không hỗ trợ Annotation API 1.7.");
  }

  const supportsPopup =
    Office.context.requirements.isSetSupported("WordApi", "1.8");

  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();

    const grouped = new Map<number, DocumentSpellingIssue[]>();

    for (const issue of issues) {
      const index = issue.paragraphNumber - 1;

      if (
        index < 0 ||
        index >= paragraphs.items.length ||
        paragraphs.items[index].text !== issue.paragraphText
      ) {
        continue;
      }

      if (
        issue.paragraphText.slice(
          issue.start,
          issue.start + issue.length
        ) !== issue.originalWord
      ) {
        continue;
      }

      const current = grouped.get(index) ?? [];
      current.push(issue);
      grouped.set(index, current);
    }

    let count = 0;

    for (const [index, paragraphIssues] of grouped) {
      const critiques: Word.Critique[] = paragraphIssues.map((issue) => {
        const critique: Word.Critique = {
          colorScheme: Word.CritiqueColorScheme.red,
          start: issue.start,
          length: issue.length,
        };

        if (supportsPopup) {
          critique.popupOptions = {
            brandingTextResourceId: "KT09.Branding",
            titleResourceId: "KT09.PopupTitle",
            subtitleResourceId: "KT09.PopupSubtitle",
            suggestions: [issue.replacement],
          };
        }

        return critique;
      });

      paragraphs.items[index].insertAnnotations({ critiques });
      count += critiques.length;
    }

    await context.sync();
    return count;
  });
}

async function insertCommentFallback(
  issues: DocumentSpellingIssue[]
): Promise<number> {
  if (!Office.context.requirements.isSetSupported("WordApi", "1.4")) {
    throw new Error("Word không hỗ trợ WordApi 1.4 để tạo comment dự phòng.");
  }

  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();

    let count = 0;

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

      if (actualText !== issue.originalWord) {
        continue;
      }

      // Xác định lần xuất hiện của từ sai trong đoạn.
      const occurrenceIndex = issue.paragraphText
        .slice(0, issue.start)
        .split(issue.originalWord).length - 1;

      const matches = paragraph.search(issue.originalWord, {
        matchCase: true,
        matchWholeWord: true,
      });

      matches.load("items/text");
      await context.sync();

      const matchedRange = matches.items[occurrenceIndex];

      if (!matchedRange || matchedRange.text !== issue.originalWord) {
        continue;
      }

      matchedRange.insertComment(
        `Đề xuất chính tả từ AI\n` +
        `Nội dung hiện tại: ${issue.originalWord}\n` +
        `Đề xuất: ${issue.replacement}\n` +
        `Lý do: ${issue.message}\n\n` +
        `Vui lòng xem xét trước khi tự sửa văn bản.`
      );

      count++;
    }

    await context.sync();
    return count;
  });
}

export async function insertSpellingAnnotations(
  issues: DocumentSpellingIssue[]
): Promise<SpellingAnnotationResult> {
  if (issues.length === 0) {
    return {
      success: true,
      annotationCount: 0,
      message: "Không có lỗi chính tả cần đánh dấu.",
    };
  }

  try {
    const count = await insertWordAnnotations(issues);

    return {
      success: true,
      annotationCount: count,
      message: `Đã tạo ${count} Annotation chính tả trong Word.`,
    };
  } catch (annotationError) {
    console.warn(
      "[KT09] Annotation API không hoạt động, chuyển sang comment dự phòng:",
      annotationError
    );
  }

  try {
    const count = await insertCommentFallback(issues);

    return {
      success: count > 0,
      annotationCount: count,
      message: count > 0
        ? `Annotation không khả dụng. Đã gắn ${count} comment đề xuất vào vị trí từ sai.`
        : "Không thể gắn comment vào các vị trí lỗi đã xác minh.",
    };
  } catch (fallbackError) {
    return {
      success: false,
      annotationCount: 0,
      message: fallbackError instanceof Error
        ? fallbackError.message
        : String(fallbackError),
    };
  }
}
