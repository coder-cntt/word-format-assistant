
import type { DocumentModel } from "../models/document-model";
import type {
  DocumentClassificationResult,
  DocumentComponentType,
} from "../models/document-component-model";
import type {
  FormatCheckIssue,
  FormatCheckStatus,
} from "../models/format-check-model";

interface TypographyRule {
  component: DocumentComponentType;
  title: string;
  minSize: number;
  maxSize: number;
  bold: boolean;
  italic: boolean;
}

const LEGAL_REFERENCE =
  "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, Mục V";

const RULES: TypographyRule[] = [
  {
    component: "national-header",
    title: "Quốc hiệu",
    minSize: 12,
    maxSize: 13,
    bold: true,
    italic: false,
  },
  {
    component: "national-motto",
    title: "Tiêu ngữ",
    minSize: 13,
    maxSize: 14,
    bold: true,
    italic: false,
  },
  {
    component: "document-number",
    title: "Số, ký hiệu văn bản",
    minSize: 13,
    maxSize: 13,
    bold: false,
    italic: false,
  },
  {
    component: "place-date",
    title: "Địa danh và ngày tháng năm",
    minSize: 13,
    maxSize: 14,
    bold: false,
    italic: true,
  },
  {
    component: "document-type",
    title: "Tên loại văn bản",
    minSize: 13,
    maxSize: 14,
    bold: true,
    italic: false,
  },
  {
    component: "document-summary",
    title: "Trích yếu nội dung",
    minSize: 13,
    maxSize: 14,
    bold: true,
    italic: false,
  },
  {
    component: "body",
    title: "Nội dung văn bản",
    minSize: 13,
    maxSize: 14,
    bold: false,
    italic: false,
  },
  {
    component: "recipient-heading",
    title: "Tiêu đề Nơi nhận",
    minSize: 12,
    maxSize: 12,
    bold: true,
    italic: false,
  },
  {
    component: "recipient-list",
    title: "Danh sách nơi nhận",
    minSize: 11,
    maxSize: 11,
    bold: false,
    italic: false,
  },
];

function createIssue(
  id: string,
  title: string,
  status: FormatCheckStatus,
  actualValue: string | null,
  expectedValue: string,
  paragraphNumber: number,
  lineIndex: number,
  recommendation: string,
): FormatCheckIssue {
  return {
    id,
    ruleId: id.split("-P")[0],
    category: "typography",
    title,
    status,
    severity:
      status === "fail"
        ? "warning"
        : status === "unknown"
          ? "warning"
          : "info",
    message:
      status === "pass"
        ? "Đạt yêu cầu."
        : status === "fail"
          ? "Định dạng chưa phù hợp với quy định."
          : "Chưa đủ dữ liệu để kết luận.",
    actualValue,
    expectedValue,
    legalReference: LEGAL_REFERENCE,
    paragraphNumber,
    lineIndex,
    recommendation,
  };
}

export function checkComponentTypography(
  model: DocumentModel,
  classification: DocumentClassificationResult,
): FormatCheckIssue[] {
  const issues: FormatCheckIssue[] = [];

  const linesPerParagraph = new Map<number, number>();

  for (const item of classification.paragraphs) {
    linesPerParagraph.set(
      item.paragraphNumber,
      (linesPerParagraph.get(item.paragraphNumber) ?? 0) + 1,
    );
  }

  const paragraphMap = new Map(
    model.paragraphs.map((paragraph) => [
      paragraph.paragraphNumber,
      paragraph,
    ]),
  );

  const lineSnapshotMap = new Map(
    (model.lineSnapshots ?? []).map((line) => [
      `${line.paragraphNumber}-${line.lineIndex}`,
      line,
    ]),
  );

  for (const item of classification.paragraphs) {
    const rule = RULES.find(
      (candidate) => candidate.component === item.component,
    );

    if (!rule) {
      continue;
    }

        const paragraph = paragraphMap.get(item.paragraphNumber);

    const lineSnapshot = lineSnapshotMap.get(
      `${item.paragraphNumber}-${item.lineIndex}`,
    );

    const lineCount =
      linesPerParagraph.get(item.paragraphNumber) ?? 0;

    // Chỉ dùng định dạng cấp đoạn làm phương án dự phòng
    // khi đoạn đó thực sự chỉ có một dòng.
    const fontSizePt = lineSnapshot
      ? lineSnapshot.fontSizePt
      : lineCount === 1
        ? paragraph?.fontSizePt ?? null
        : null;

    const bold = lineSnapshot
      ? lineSnapshot.bold
      : lineCount === 1
        ? paragraph?.bold ?? null
        : null;

    const italic = lineSnapshot
      ? lineSnapshot.italic
      : lineCount === 1
        ? paragraph?.italic ?? null
        : null;

    const expectedSize =
      rule.minSize === rule.maxSize
        ? `${rule.minSize} pt`
        : `${rule.minSize}–${rule.maxSize} pt`;

    const expectedStyle =
      `${rule.bold ? "Đậm" : "Thường"} · ` +
      `${rule.italic ? "Nghiêng" : "Không nghiêng"}`;

    const location = `P${item.paragraphNumber}-L${item.lineIndex}`;

    // Một đoạn Word có nhiều dòng: định dạng đọc ở cấp đoạn
    // không đủ để kết luận định dạng của từng dòng.
    if (
      !paragraph ||
      item.confidence === "low" ||
      (lineCount > 1 && !lineSnapshot)
    ) {
      issues.push(
        createIssue(
          `TYPO-SIZE-${location}`,
          `${rule.title} – Cỡ chữ`,
          "unknown",
          null,
          expectedSize,
          item.paragraphNumber,
          item.lineIndex,
          "Cần đọc định dạng riêng của dòng này trong Word.",
        ),
      );

      issues.push(
        createIssue(
          `TYPO-STYLE-${location}`,
          `${rule.title} – Đậm/nghiêng`,
          "unknown",
          null,
          expectedStyle,
          item.paragraphNumber,
          item.lineIndex,
          "Cần đọc định dạng riêng của dòng này trong Word.",
        ),
      );

      continue;
    }

    if (fontSizePt === null) {
      issues.push(
        createIssue(
          `TYPO-SIZE-${location}`,
          `${rule.title} – Cỡ chữ`,
          "unknown",
          null,
          expectedSize,
          item.paragraphNumber,
          item.lineIndex,
          "Word không trả về được cỡ chữ thống nhất.",
        ),
      );
    } else {
      const passed =
        fontSizePt  >= rule.minSize &&
        fontSizePt  <= rule.maxSize;

      issues.push(
        createIssue(
          `TYPO-SIZE-${location}`,
          `${rule.title} – Cỡ chữ`,
          passed ? "pass" : "fail",
          `${paragraph.fontSizePt} pt`,
          expectedSize,
          item.paragraphNumber,
          item.lineIndex,
          passed
            ? "Không cần điều chỉnh."
            : `Điều chỉnh cỡ chữ về ${expectedSize}.`,
        ),
      );
    }

    if (bold === null || italic === null) {
      issues.push(
        createIssue(
          `TYPO-STYLE-${location}`,
          `${rule.title} – Đậm/nghiêng`,
          "unknown",
          null,
          expectedStyle,
          item.paragraphNumber,
          item.lineIndex,
          "Word không trả về được trạng thái đậm/nghiêng thống nhất.",
        ),
      );
    } else {
      const passed =
        bold === rule.bold &&
        italic === rule.italic;

      const actualStyle =
        `${bold ? "Đậm" : "Thường"} · ` +
        `${italic ? "Nghiêng" : "Không nghiêng"}`;

      issues.push(
        createIssue(
          `TYPO-STYLE-${location}`,
          `${rule.title} – Đậm/nghiêng`,
          passed ? "pass" : "fail",
          actualStyle,
          expectedStyle,
          item.paragraphNumber,
          item.lineIndex,
          passed
            ? "Không cần điều chỉnh."
            : `Điều chỉnh kiểu chữ thành ${expectedStyle}.`,
        ),
      );
    }
  }

  return issues;
}
