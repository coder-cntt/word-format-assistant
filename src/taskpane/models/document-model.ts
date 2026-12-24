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
  lineSnapshots?: ParagraphLineSnapshot[];
  paragraphCount: number;
  paragraphs: ParagraphSnapshot[];
}

export interface ParagraphLineSnapshot {
  paragraphNumber: number;
  lineIndex: number;
  text: string;
  fontSizePt: number | null;
  bold: boolean | null;
  italic: boolean | null;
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
