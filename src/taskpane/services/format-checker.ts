
import type {
  DocumentModel,
  PageSetupSnapshot,
  ParagraphSnapshot,
} from "../models/document-model";

import type {
  FormatCheckCategoryResult,
  FormatCheckIssue,
  FormatCheckResult,
  FormatCheckStatus,
  FormatCheckSeverity,
} from "../models/format-check-model";

import {
  FORMAT_RULES,
  PAGE_SIZE_TOLERANCE_PT,
  A4_WIDTH_PT,
  A4_HEIGHT_PT,
} from "./format-rules";

import type { FormatRuleDefinition } from "./format-rules";
import type { DocumentClassificationResult } from "../models/document-component-model";
import { checkComponentTypography } from "./component-typography-checker";

const CATEGORY_NAMES: Record<string, string> = {
  page: "Khổ giấy và hướng trang",
  margin: "Lề trang",
  font: "Phông chữ và màu chữ",
  typography: "Cỡ chữ và kiểu chữ theo thành phần",
};

function formatNumber(value: number): string {
  return `${value.toFixed(2)} pt`;
}

function normalizeOrientation(value: string): string {
  return value.trim().toLowerCase();
}

function normalizeFontName(value: string): string {
  return value.trim().replace(/\s+/g, " ").toLowerCase();
}

function isBlackColor(value: string): boolean | null {
  const normalized = value.trim().toLowerCase();

  if (!normalized || normalized === "auto") {
    return null;
  }

  const hex = normalized.replace(/^#/, "");

  if (/^[0-9a-f]{6}$/.test(hex)) {
    return hex === "000000";
  }

  return null;
}

function createIssue(
  rule: FormatRuleDefinition,
  status: FormatCheckStatus,
  actualValue: string | null,
  expectedValue: string | null,
  recommendation: string,
  location?: {
    paragraphNumber?: number;
    sectionNumber?: number;
  },
): FormatCheckIssue {
  let severity: FormatCheckSeverity;

  if (status === "pass") {
    severity = "info";
  } else if (status === "fail") {
    severity = rule.severity;
  } else {
    severity = "warning";
  }

  const locationId = location?.sectionNumber
    ? `-S${location.sectionNumber}`
    : location?.paragraphNumber
      ? `-P${location.paragraphNumber}`
      : "";

  return {
    id: `${rule.id}${locationId}`,
    ruleId: rule.id,
    category: rule.category,
    title: rule.title,
    status,
    severity,
    message:
      status === "pass"
        ? "Đạt yêu cầu."
        : status === "fail"
          ? "Không đáp ứng quy định."
          : "Chưa đủ dữ liệu để kết luận.",
    actualValue,
    expectedValue,
    legalReference: rule.legalReference,
    paragraphNumber: location?.paragraphNumber,
    sectionNumber: location?.sectionNumber,
    recommendation,
  };
}

function evaluateNumericRule(
  rule: FormatRuleDefinition,
  actual: number | null,
  sectionNumber: number,
  actualLabel: string,
  expectedLabel: string,
  recommendation: string,
): FormatCheckIssue {
  if (actual === null || !Number.isFinite(actual)) {
    return createIssue(
      rule,
      "unknown",
      null,
      expectedLabel,
      "Không đọc được thông số. Hãy kiểm tra trực tiếp cấu hình trang trong Word.",
      { sectionNumber },
    );
  }

  const expected = rule.expected;

  if (typeof expected === "string") {
    return createIssue(
      rule,
      "unknown",
      actualLabel,
      expected,
      recommendation,
      { sectionNumber },
    );
  }

  const passed = actual >= expected.min && actual <= expected.max;

  return createIssue(
    rule,
    passed ? "pass" : "fail",
    actualLabel,
    expectedLabel,
    passed
      ? "Không cần điều chỉnh."
      : recommendation,
    { sectionNumber },
  );
}

function evaluatePageRule(
  rule: FormatRuleDefinition,
  page: PageSetupSnapshot,
  sectionNumber: number,
): FormatCheckIssue {
  const orientation = normalizeOrientation(page.orientation);

  const isPortrait = orientation === "portrait";
  const isLandscape = orientation === "landscape";

  const width = page.pageWidthPt;
  const height = page.pageHeightPt;

  if (
    !Number.isFinite(width) ||
    !Number.isFinite(height) ||
    (!isPortrait && !isLandscape)
  ) {
    return createIssue(
      rule,
      "unknown",
      `${formatNumber(width)} × ${formatNumber(height)}`,
      "Khổ A4: 210 × 297 mm",
      "Không xác định được hướng hoặc kích thước trang. Hãy kiểm tra trực tiếp trong Word.",
      { sectionNumber },
    );
  }

  // A4 dọc: chiều rộng là cạnh ngắn, chiều cao là cạnh dài.
  // A4 ngang: chiều rộng là cạnh dài, chiều cao là cạnh ngắn.
  const expectedWidth = isPortrait ? A4_WIDTH_PT : A4_HEIGHT_PT;
  const expectedHeight = isPortrait ? A4_HEIGHT_PT : A4_WIDTH_PT;

  const actual = rule.target === "page-width" ? width : height;
  const expected = rule.target === "page-width"
    ? expectedWidth
    : expectedHeight;

  const passed =
    Math.abs(actual - expected) <= PAGE_SIZE_TOLERANCE_PT;

  return createIssue(
    rule,
    passed ? "pass" : "fail",
    `${formatNumber(actual)} (${(actual * 25.4 / 72).toFixed(1)} mm)`,
    `${formatNumber(expected)}`,
    passed
      ? "Không cần điều chỉnh."
      : "Thiết lập lại khổ giấy A4 (210 × 297 mm) trong Word.",
    { sectionNumber },
  );
}

function evaluateOrientationRule(
  rule: FormatRuleDefinition,
  page: PageSetupSnapshot,
  sectionNumber: number,
): FormatCheckIssue {
  const orientation = normalizeOrientation(page.orientation);

  if (orientation === "portrait") {
    return createIssue(
      rule,
      "pass",
      "Portrait (dọc)",
      "Portrait (dọc)",
      "Không cần điều chỉnh.",
      { sectionNumber },
    );
  }

  if (orientation === "landscape") {
    return createIssue(
      rule,
      "unknown",
      "Landscape (ngang)",
      "Portrait (dọc) là hướng thông thường",
      "Trang ngang có thể được sử dụng trong trường hợp phù hợp với bảng, biểu không thể tách thành phụ lục. Cần kiểm tra mục đích sử dụng trước khi kết luận.",
      { sectionNumber },
    );
  }

  return createIssue(
    rule,
    "unknown",
    page.orientation || null,
    "Portrait (dọc)",
    "Kiểm tra lại hướng giấy trong Word.",
    { sectionNumber },
  );
}

function evaluateMarginRule(
  rule: FormatRuleDefinition,
  page: PageSetupSnapshot,
  sectionNumber: number,
): FormatCheckIssue {
  let actual: number | null = null;

  switch (rule.target) {
    case "top-margin":
      actual = page.topMarginPt;
      break;
    case "bottom-margin":
      actual = page.bottomMarginPt;
      break;
    case "left-margin":
      actual = page.leftMarginPt;
      break;
    case "right-margin":
      actual = page.rightMarginPt;
      break;
    default:
      return createIssue(
        rule,
        "unknown",
        null,
        null,
        "Không xác định được loại lề cần kiểm tra.",
        { sectionNumber },
      );
  }

  const expected = rule.expected;

  if (typeof expected === "string") {
    return createIssue(
      rule,
      "unknown",
      String(actual),
      expected,
      "Không xác định được khoảng lề cần đối chiếu.",
      { sectionNumber },
    );
  }

  const minMm = expected.min * 25.4 / 72;
  const maxMm = expected.max * 25.4 / 72;

  return evaluateNumericRule(
    rule,
    actual,
    sectionNumber,
    `${formatNumber(actual)} (${(actual * 25.4 / 72).toFixed(1)} mm)`,
    `${minMm.toFixed(0)}–${maxMm.toFixed(0)} mm`,
    `Điều chỉnh lề trong khoảng ${minMm.toFixed(0)}–${maxMm.toFixed(0)} mm.`,
  );
}

function evaluateFontRule(
  rule: FormatRuleDefinition,
  paragraph: ParagraphSnapshot,
): FormatCheckIssue {
  if (rule.target === "font-name") {
    if (!paragraph.fontName) {
      return createIssue(
        rule,
        "unknown",
        null,
        "Times New Roman",
        "Không đọc được phông chữ của đoạn văn.",
        { paragraphNumber: paragraph.paragraphNumber },
      );
    }

    const passed =
      normalizeFontName(paragraph.fontName) ===
      normalizeFontName("Times New Roman");

    return createIssue(
      rule,
      passed ? "pass" : "fail",
      paragraph.fontName,
      "Times New Roman",
      passed
        ? "Không cần điều chỉnh."
        : "Đổi phông chữ của đoạn văn sang Times New Roman.",
      { paragraphNumber: paragraph.paragraphNumber },
    );
  }

  if (rule.target === "font-color") {
    if (!paragraph.fontColor) {
      return createIssue(
        rule,
        "unknown",
        null,
        "Đen (#000000)",
        "Không đọc được màu chữ của đoạn văn.",
        { paragraphNumber: paragraph.paragraphNumber },
      );
    }

    const black = isBlackColor(paragraph.fontColor);

    if (black === null) {
      return createIssue(
        rule,
        "unknown",
        paragraph.fontColor,
        "Đen (#000000)",
        "Không nhận diện được mã màu. Hãy kiểm tra màu chữ trực tiếp trong Word.",
        { paragraphNumber: paragraph.paragraphNumber },
      );
    }

    return createIssue(
      rule,
      black ? "pass" : "fail",
      paragraph.fontColor,
      "Đen (#000000)",
      black
        ? "Không cần điều chỉnh."
        : "Đổi màu chữ sang màu đen.",
      { paragraphNumber: paragraph.paragraphNumber },
    );
  }

  return createIssue(
    rule,
    "unknown",
    null,
    null,
    "Quy tắc chưa được hỗ trợ.",
    { paragraphNumber: paragraph.paragraphNumber },
  );
}

function evaluateSectionRule(
  rule: FormatRuleDefinition,
  page: PageSetupSnapshot,
  sectionNumber: number,
): FormatCheckIssue {
  if (rule.target === "page-width" || rule.target === "page-height") {
    return evaluatePageRule(rule, page, sectionNumber);
  }

  if (rule.target === "orientation") {
    return evaluateOrientationRule(rule, page, sectionNumber);
  }

  return evaluateMarginRule(rule, page, sectionNumber);
}

function buildCategoryResults(
  issues: FormatCheckIssue[],
): FormatCheckCategoryResult[] {
  return Object.entries(CATEGORY_NAMES).map(([categoryId, categoryName]) => {
    const categoryIssues = issues.filter(
      (issue) => issue.category === categoryId,
    );

    return {
      categoryId,
      categoryName,
      total: categoryIssues.length,
      passed: categoryIssues.filter((issue) => issue.status === "pass").length,
      failed: categoryIssues.filter((issue) => issue.status === "fail").length,
      unknown: categoryIssues.filter((issue) => issue.status === "unknown").length,
      issues: categoryIssues,
    };
  });
}

/**
 * Kiểm tra định dạng nền tảng của tài liệu Word.
 *
 * Kết quả chỉ phản ánh những thuộc tính đã đọc được.
 * Chưa kiểm tra cỡ chữ theo từng thành phần thể thức.
 */
export function checkDocumentFormat(
  model: DocumentModel,
  classification?: DocumentClassificationResult,
): FormatCheckResult {
  
  const issues: FormatCheckIssue[] = [];
  
  // Kiểm tra cỡ chữ và kiểu chữ theo thành phần văn bản.
  if (classification) {
    issues.push(
      ...checkComponentTypography(model, classification),
    );
  }

  const sectionRules = FORMAT_RULES.filter(
    (rule) => rule.category === "page" || rule.category === "margin",
  );

  const fontRules = FORMAT_RULES.filter(
    (rule) => rule.category === "font",
  );

  // Kiểm tra từng section.
  for (const section of model.sections) {
    for (const rule of sectionRules) {
      issues.push(
        evaluateSectionRule(
          rule,
          section.pageSetup,
          section.sectionNumber,
        ),
      );
    }
  }

  // Kiểm tra phông và màu chữ của từng đoạn có nội dung.
  const nonEmptyParagraphs = model.paragraphs.filter(
    (paragraph) => paragraph.text.trim().length > 0,
  );

  if (nonEmptyParagraphs.length === 0) {
    for (const rule of fontRules) {
      issues.push(
        createIssue(
          rule,
          "unknown",
          null,
          rule.target === "font-name" ? "Times New Roman" : "Đen (#000000)",
          "Tài liệu không có đoạn văn chứa nội dung để kiểm tra.",
        ),
      );
    }
  } else {
    for (const paragraph of nonEmptyParagraphs) {
      for (const rule of fontRules) {
        issues.push(evaluateFontRule(rule, paragraph));
      }
    }
  }

  const categories = buildCategoryResults(issues);

  const passedRules = issues.filter(
    (issue) => issue.status === "pass",
  ).length;

  const failedRules = issues.filter(
    (issue) => issue.status === "fail",
  ).length;

  const unknownRules = issues.filter(
    (issue) => issue.status === "unknown",
  ).length;

  return {
    documentName: null,
    checkedAt: new Date().toISOString(),
    legalBasis: "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I",
    totalRules: issues.length,
    passedRules,
    failedRules,
    unknownRules,
    categories,
    issues,
  };
}
