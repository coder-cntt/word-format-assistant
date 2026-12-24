/* global Office, Word */

import type {
  DocumentReadResult,
  ParagraphSnapshot,
  ParagraphLineSnapshot,
  SectionSnapshot,
} from "../models/document-model";

function normalizeMixed<T extends string | number | boolean>(value: T): T | null {
  if (String(value).toLowerCase() === "mixed") {
    return null;
  }

  return value;
}

export async function readDocumentModel(): Promise<DocumentReadResult> {
  const supported = Office.context.requirements.isSetSupported("WordApiDesktop", "1.3");

  if (!supported) {
    return {
      supported: false,
      reason: "Word hiện tại chưa hỗ trợ WordApiDesktop 1.3. Không thể đọc đầy đủ cấu hình trang.",
    };
  }

  return Word.run(async (context) => {
    // 1. Đọc cấu hình từng section
    const sections = context.document.sections;
    sections.load("items");

    // 2. Đọc danh sách đoạn văn trong phần thân tài liệu
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");

    await context.sync();

        // 3.1. Tách từng đoạn thành các vùng văn bản theo ngắt dòng.
    const paragraphRanges = paragraphs.items.map((paragraph, index) => {
      const ranges = paragraph.split(
        ["\v", "\r", "\n"],
        true,
        true,
      );

      ranges.load("items");

      return {
        paragraphNumber: index + 1,
        ranges,
      };
    });

    await context.sync();

    // 3.2. Đọc định dạng riêng của từng vùng văn bản.
    const pendingLineRanges: {
      paragraphNumber: number;
      range: Word.Range;
    }[] = [];

    paragraphRanges.forEach(({ paragraphNumber, ranges }) => {
      ranges.items.forEach((range) => {
        range.load("text");
        range.font.load("size,bold,italic");

        pendingLineRanges.push({
          paragraphNumber,
          range,
        });
      });
    });

    await context.sync();

    // 3.3. Chuẩn hóa kết quả theo thứ tự từng dòng.
    const lineIndexes = new Map<number, number>();

    const lineSnapshots: ParagraphLineSnapshot[] = [];

    pendingLineRanges.forEach(({ paragraphNumber, range }) => {
      const text = range.text.trim();

      if (!text) {
        return;
      }

      const lineIndex = lineIndexes.get(paragraphNumber) ?? 0;

      lineSnapshots.push({
        paragraphNumber,
        lineIndex,
        text,
        fontSizePt: normalizeMixed(range.font.size),
        bold: normalizeMixed(range.font.bold),
        italic: normalizeMixed(range.font.italic),
      });

      lineIndexes.set(paragraphNumber, lineIndex + 1);
    });

    const pageSetups = sections.items.map((section) => {
      const pageSetup = section.pageSetup;

      pageSetup.load(
        "paperSize,orientation,pageWidth,pageHeight,topMargin,bottomMargin,leftMargin,rightMargin"
      );

      return pageSetup;
    });

    // 3. Đọc thuộc tính đoạn văn và font
    paragraphs.items.forEach((paragraph) => {
      paragraph.load("text,alignment,firstLineIndent,lineSpacing,spaceBefore,spaceAfter");

      paragraph.font.load("name,size,color,bold,italic");
    });

    await context.sync();

    // 4. Chuẩn hóa dữ liệu section
    const sectionSnapshots: SectionSnapshot[] = pageSetups.map((pageSetup, index) => ({
      sectionNumber: index + 1,
      pageSetup: {
        paperSize: pageSetup.paperSize,
        orientation: pageSetup.orientation,
        pageWidthPt: pageSetup.pageWidth,
        pageHeightPt: pageSetup.pageHeight,
        topMarginPt: pageSetup.topMargin,
        bottomMarginPt: pageSetup.bottomMargin,
        leftMarginPt: pageSetup.leftMargin,
        rightMarginPt: pageSetup.rightMargin,
      },
    }));

    // 5. Chuẩn hóa dữ liệu đoạn văn
    const paragraphSnapshots: ParagraphSnapshot[] = paragraphs.items.map((paragraph, index) => ({
      paragraphNumber: index + 1,
      text: paragraph.text,

      alignment: normalizeMixed(paragraph.alignment),
      firstLineIndentPt: normalizeMixed(paragraph.firstLineIndent),
      lineSpacingPt: normalizeMixed(paragraph.lineSpacing),
      spaceBeforePt: normalizeMixed(paragraph.spaceBefore),
      spaceAfterPt: normalizeMixed(paragraph.spaceAfter),

      fontName: normalizeMixed(paragraph.font.name),
      fontSizePt: normalizeMixed(paragraph.font.size),
      fontColor: normalizeMixed(paragraph.font.color),
      bold: normalizeMixed(paragraph.font.bold),
      italic: normalizeMixed(paragraph.font.italic),
    }));

    return {
      supported: true,
      model: {
        sectionCount: sectionSnapshots.length,
        sections: sectionSnapshots,
        paragraphCount: paragraphSnapshots.length,
        paragraphs: paragraphSnapshots,
        lineSnapshots,
      },
    };
  });
}


export interface SpellingParagraphSnapshot {
  paragraphNumber: number;
  text: string;
  previousParagraphText: string | null;
  nextParagraphText: string | null;
}

export async function readDocumentText(): Promise<SpellingParagraphSnapshot[]> {
  return Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;

    paragraphs.load("items/text");

    await context.sync();

    return paragraphs.items.map((paragraph, index) => ({
      paragraphNumber: index + 1,
      text: paragraph.text,
      previousParagraphText:
        index > 0 ? paragraphs.items[index - 1].text : null,
      nextParagraphText:
        index < paragraphs.items.length - 1
          ? paragraphs.items[index + 1].text
          : null,
    }));
  });
}
