/* global Office, Word */
export interface PageSetupSnapshot {
  paperSize: string;
  orientation: string;
  pageWidthPt: number;
  pageHeightPt: number;
  topMarginPt: number;
  bottomMarginPt: number;
  leftMarginPt: number;
  rightMarginPt: number;
}

export interface SectionSnapshot {
  sectionNumber: number;
  pageSetup: PageSetupSnapshot;
}

export interface ParagraphSnapshot {
  paragraphNumber: number;
  text: string;
  alignment: string | null;
  firstLineIndentPt: number | null;
  lineSpacingPt: number | null;
  spaceBeforePt: number | null;
  spaceAfterPt: number | null;
  fontName: string | null;
  fontSizePt: number | null;
  fontColor: string | null;
  bold: boolean | null;
  italic: boolean | null;
}

export interface DocumentModel {
  sectionCount: number;
  sections: SectionSnapshot[];
  paragraphCount: number;
  paragraphs: ParagraphSnapshot[];
}

export type DocumentReadResult =
  | {
      supported: true;
      model: DocumentModel;
    }
  | {
      supported: false;
      reason: string;
    };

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
      },
    };
  });
}
