
import type {
  ParagraphSnapshot,
} from "../models/document-model";

import type {
  ClassifiedParagraph,
  DocumentClassificationResult,
  DocumentComponentType,
  RecognitionConfidence,
} from "../models/document-component-model";

interface RecognitionResult {
  component: DocumentComponentType;
  confidence: RecognitionConfidence;
  reason: string;
}

function normalizeText(text: string): string {
  return text
    .replace(/\r/g, "")
    .replace(/\u00a0/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function normalizeUpper(text: string): string {
  return normalizeText(text)
    .normalize("NFC")
    .toLocaleUpperCase("vi-VN");
}

function isMostlyUppercase(text: string): boolean {
  const letters = text.match(/\p{L}/gu) ?? [];

  if (letters.length < 3) {
    return false;
  }

  const upperLetters = letters.filter(
    (letter) => letter === letter.toLocaleUpperCase("vi-VN"),
  );

  return upperLetters.length / letters.length >= 0.85;
}

function isNationalHeader(text: string): boolean {
  const normalized = normalizeUpper(text)
    .replace(/[.,]/g, "")
    .replace(/\s+/g, " ");

  return (
    normalized.includes("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM") ||
    normalized.includes("CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM")
  );
}

function isNationalMotto(text: string): boolean {
  const normalized = normalizeUpper(text)
    .replace(/[.,]/g, "")
    .replace(/\s+/g, " ");

  return (
    normalized.includes("ĐỘC LẬP - TỰ DO - HẠNH PHÚC") ||
    normalized.includes("ĐỘC LẬP – TỰ DO – HẠNH PHÚC") ||
    normalized.includes("ĐỘC LẬP — TỰ DO — HẠNH PHÚC")
  );
}

function isDocumentNumber(text: string): boolean {
  return /^SỐ\s*:/i.test(normalizeText(text));
}

function isPlaceDate(text: string): boolean {
  const normalized = normalizeText(text);

  return (
    /,\s*ngày\s+\d{1,2}\s+tháng\s+\d{1,2}\s+năm\s+\d{4}/i.test(normalized) ||
    /^ngày\s+\d{1,2}\s+tháng\s+\d{1,2}\s+năm\s+\d{4}/i.test(normalized)
  );
}

const DOCUMENT_TYPES = [
  "QUYẾT ĐỊNH",
  "THÔNG BÁO",
  "BÁO CÁO",
  "TỜ TRÌNH",
  "KẾ HOẠCH",
  "CHƯƠNG TRÌNH",
  "CÔNG VĂN",
  "BIÊN BẢN",
  "GIẤY MỜI",
  "GIẤY GIỚI THIỆU",
  "GIẤY ỦY QUYỀN",
  "HƯỚNG DẪN",
  "QUY CHẾ",
  "QUY ĐỊNH",
  "NỘI QUY",
  "PHƯƠNG ÁN",
  "THÔNG CÁO",
  "ĐỀ ÁN",
  "PHIẾU GỬI",
  "PHIẾU CHUYỂN",
];

function isDocumentType(text: string): boolean {
  const normalized = normalizeUpper(text)
    .replace(/[:：]$/, "")
    .trim();

  return DOCUMENT_TYPES.some(
    (type) => normalized === type,
  );
}

function isDocumentSummary(text: string): boolean {
  const normalized = normalizeText(text);

  return (
    /^(về việc|về|v\/v|trích yếu)\s*[:\-–]?\s*/i.test(normalized)
  );
}

function isLegalBasis(text: string): boolean {
  return /^(căn cứ|xét đề nghị|theo đề nghị)\b/i.test(
    normalizeText(text),
  );
}

function isChapterHeading(text: string): boolean {
  return /^CHƯƠNG\s+([IVXLCDM]+|\d+)\b/i.test(
    normalizeUpper(text),
  );
}

function isArticleHeading(text: string): boolean {
  return /^ĐIỀU\s+\d+\s*[.:]?\s*/i.test(
    normalizeUpper(text),
  );
}

function isSectionHeading(text: string): boolean {
  return /^(MỤC\s+[IVXLCDM\d]+|PHẦN\s+[IVXLCDM\d]+)\b/i.test(
    normalizeUpper(text),
  );
}

function isClauseHeading(text: string): boolean {
  return /^(\d+\.|[a-zđ]\)|[IVXLCDM]+\.)\s+/i.test(
    normalizeText(text),
  );
}

function isRecipientHeading(text: string): boolean {
  return /^NƠI NHẬN\s*:/i.test(
    normalizeUpper(text),
  );
}

function isSigningAuthority(text: string): boolean {
  const normalized = normalizeUpper(text);

  return (
    /^(KT\.|TL\.|TUQ\.|Q\.)\s*/.test(normalized) ||
    /^(TM\.)\s*/.test(normalized) ||
    /^(CHỦ TỊCH|PHÓ CHỦ TỊCH|GIÁM ĐỐC|PHÓ GIÁM ĐỐC|BỘ TRƯỞNG|THỨ TRƯỞNG|CHÁNH VĂN PHÒNG|TỔNG GIÁM ĐỐC|PHÓ TỔNG GIÁM ĐỐC)\b/.test(normalized)
  );
}

function isPotentialSignerName(text: string): boolean {
  const normalized = normalizeText(text);

  if (normalized.length > 80) {
    return false;
  }

  if (!isMostlyUppercase(normalized)) {
    return false;
  }

  const words = normalized.split(/\s+/);

  return (
    words.length >= 2 &&
    words.length <= 6 &&
    !/^(CỘNG HÒA|ĐỘC LẬP|QUYẾT ĐỊNH|THÔNG BÁO|BÁO CÁO|NƠI NHẬN)/i.test(normalized)
  );
}

function isPotentialAgencyName(
  text: string,
  paragraphNumber: number,
): boolean {
  if (paragraphNumber > 8) {
    return false;
  }

  const normalized = normalizeText(text);

  if (normalized.length < 4 || normalized.length > 120) {
    return false;
  }

  if (!isMostlyUppercase(normalized)) {
    return false;
  }

  if (
    isNationalHeader(normalized) ||
    isNationalMotto(normalized) ||
    isDocumentType(normalized)
  ) {
    return false;
  }

  return true;
}

function isRecipientList(
  text: string,
  previousComponent: DocumentComponentType | null,
): boolean {
  if (
    previousComponent !== "recipient-heading" &&
    previousComponent !== "recipient-list"
  ) {
    return false;
  }

  return normalizeText(text).length > 0;
}

function classifyParagraph(
  paragraph: ParagraphSnapshot,
  previousComponent: DocumentComponentType | null,
  nextParagraph: ParagraphSnapshot | undefined,
): RecognitionResult {
  const text = normalizeText(paragraph.text);

  if (!text) {
    return {
      component: "unknown",
      confidence: "low",
      reason: "Đoạn văn trống.",
    };
  }

  if (isNationalHeader(text)) {
    return {
      component: "national-header",
      confidence: "high",
      reason: "Khớp nội dung Quốc hiệu.",
    };
  }

  if (isNationalMotto(text)) {
    return {
      component: "national-motto",
      confidence: "high",
      reason: "Khớp nội dung Tiêu ngữ.",
    };
  }

  if (isRecipientHeading(text)) {
    return {
      component: "recipient-heading",
      confidence: "high",
      reason: "Đoạn văn bắt đầu bằng nhãn Nơi nhận.",
    };
  }

  if (isRecipientList(text, previousComponent)) {
    return {
      component: "recipient-list",
      confidence: "medium",
      reason: "Đoạn văn nằm sau thành phần Nơi nhận.",
    };
  }

  if (isDocumentNumber(text)) {
    return {
      component: "document-number",
      confidence: "high",
      reason: "Đoạn văn có cấu trúc Số:.",
    };
  }

  if (isPlaceDate(text)) {
    return {
      component: "place-date",
      confidence: "high",
      reason: "Phát hiện cấu trúc địa danh và ngày tháng năm.",
    };
  }

  if (isDocumentType(text)) {
    return {
      component: "document-type",
      confidence: "high",
      reason: "Khớp tên một loại văn bản hành chính thông dụng.",
    };
  }

  if (isDocumentSummary(text)) {
    return {
      component: "document-summary",
      confidence: "medium",
      reason: "Đoạn văn có dấu hiệu là trích yếu hoặc nội dung về việc.",
    };
  }

  if (isLegalBasis(text)) {
    return {
      component: "legal-basis",
      confidence: "high",
      reason: "Đoạn văn bắt đầu bằng cụm từ căn cứ hoặc xét đề nghị.",
    };
  }

  if (isChapterHeading(text)) {
    return {
      component: "chapter-heading",
      confidence: "high",
      reason: "Phát hiện tiêu đề chương.",
    };
  }

  if (isSectionHeading(text)) {
    return {
      component: "section-heading",
      confidence: "high",
      reason: "Phát hiện tiêu đề phần hoặc mục.",
    };
  }

  if (isArticleHeading(text)) {
    return {
      component: "article-heading",
      confidence: "high",
      reason: "Phát hiện tiêu đề điều.",
    };
  }

  if (isClauseHeading(text)) {
    return {
      component: "clause-heading",
      confidence: "medium",
      reason: "Đoạn văn có dấu hiệu là tiêu đề khoản hoặc điểm.",
    };
  }

  if (isSigningAuthority(text)) {
    return {
      component: "signing-authority",
      confidence: "medium",
      reason: "Đoạn văn có dấu hiệu thể hiện chức vụ hoặc quyền hạn ký.",
    };
  }

  if (
    previousComponent === "signing-authority" &&
    isPotentialSignerName(text)
  ) {
    return {
      component: "signer-name",
      confidence: "medium",
      reason: "Tên có dạng chữ in hoa nằm ngay sau thành phần chức vụ ký.",
    };
  }

  if (isPotentialAgencyName(text, paragraph.paragraphNumber)) {
    return {
      component: "agency-name",
      confidence: "low",
      reason: "Đoạn văn in hoa ở phần đầu tài liệu, có thể là tên cơ quan.",
    };
  }

  if (
    previousComponent === "document-summary" ||
    previousComponent === "legal-basis" ||
    previousComponent === "article-heading" ||
    previousComponent === "clause-heading" ||
    previousComponent === "chapter-heading" ||
    previousComponent === "section-heading" ||
    previousComponent === "body"
  ) {
    return {
      component: "body",
      confidence: "medium",
      reason: "Đoạn văn thuộc vùng nội dung sau phần mở đầu hoặc đề mục.",
    };
  }

  if (nextParagraph && isLegalBasis(nextParagraph.text)) {
    return {
      component: "body",
      confidence: "low",
      reason: "Đoạn văn nằm ngay trước phần căn cứ.",
    };
  }

  return {
    component: "unknown",
    confidence: "low",
    reason: "Chưa đủ dấu hiệu để xác định thành phần thể thức.",
  };
}

export function classifyDocumentComponents(
  paragraphs: ParagraphSnapshot[],
): DocumentClassificationResult {
  const classified: ClassifiedParagraph[] = [];

  let previousComponent: DocumentComponentType | null = null;

  for (let index = 0; index < paragraphs.length; index += 1) {
    const paragraph = paragraphs[index];
    const nextParagraph = paragraphs[index + 1];

    const result = classifyParagraph(
      paragraph,
      previousComponent,
      nextParagraph,
    );

    classified.push({
      paragraphNumber: paragraph.paragraphNumber,
      text: paragraph.text,
      component: result.component,
      confidence: result.confidence,
      reason: result.reason,
    });

    if (result.component !== "unknown") {
      previousComponent = result.component;
    }
  }

  const recognizedParagraphs = classified.filter(
    (item) => item.component !== "unknown",
  ).length;

  return {
    totalParagraphs: classified.length,
    recognizedParagraphs,
    unrecognizedParagraphs:
      classified.length - recognizedParagraphs,
    paragraphs: classified,
  };
}
