
export type FormatRuleTarget =
  | "page-width"
  | "page-height"
  | "orientation"
  | "top-margin"
  | "bottom-margin"
  | "left-margin"
  | "right-margin"
  | "font-name"
  | "font-color";

export interface FormatRuleDefinition {
  id: string;
  category: "page" | "margin" | "font";
  title: string;
  target: FormatRuleTarget;
  expected: string | {
    min: number;
    max: number;
    unit: string;
  };
  severity: "error" | "warning";
  legalReference: string;
  description: string;
}

/**
 * Quy đổi đơn vị:
 * Word API sử dụng point (pt).
 * Nghị định 30/2020/NĐ-CP quy định lề trang bằng milimét (mm).
 */
export const MM_TO_PT = 72 / 25.4;

/**
 * Khổ giấy A4:
 * 210 × 297 mm.
 */
export const A4_WIDTH_PT = 210 * MM_TO_PT;
export const A4_HEIGHT_PT = 297 * MM_TO_PT;

/**
 * Sai số cho phép khi so sánh kích thước trang.
 * Dùng để tránh sai lệch nhỏ do Word lưu giá trị số thực.
 */
export const PAGE_SIZE_TOLERANCE_PT = 1;

/**
 * Các quy tắc nền tảng theo Nghị định 30/2020/NĐ-CP.
 *
 * Lưu ý:
 * - Đây là cấu hình quy tắc, chưa phải kết quả kiểm tra.
 * - Việc đánh giá pass/fail/unknown sẽ được thực hiện ở format-checker.ts.
 * - Không áp dụng quy tắc cỡ chữ chung cho tất cả đoạn văn.
 */
export const FORMAT_RULES: readonly FormatRuleDefinition[] = [
  // --------------------------------------------------
  // 1. KHỔ GIẤY VÀ HƯỚNG TRANG
  // --------------------------------------------------
  {
    id: "PAGE-001",
    category: "page",
    title: "Khổ giấy A4",
    target: "page-width",
    expected: {
      min: A4_WIDTH_PT - PAGE_SIZE_TOLERANCE_PT,
      max: A4_WIDTH_PT + PAGE_SIZE_TOLERANCE_PT,
      unit: "pt",
    },
    severity: "error",
    legalReference: "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, mục I.1",
    description: "Văn bản hành chính sử dụng khổ giấy A4 (210 × 297 mm).",
  },
  {
    id: "PAGE-002",
    category: "page",
    title: "Chiều cao khổ giấy A4",
    target: "page-height",
    expected: {
      min: A4_HEIGHT_PT - PAGE_SIZE_TOLERANCE_PT,
      max: A4_HEIGHT_PT + PAGE_SIZE_TOLERANCE_PT,
      unit: "pt",
    },
    severity: "error",
    legalReference: "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, mục I.1",
    description: "Chiều cao trang A4 là 297 mm.",
  },
  {
    id: "PAGE-003",
    category: "page",
    title: "Hướng trang",
    target: "orientation",
    expected: "portrait",
    severity: "warning",
    legalReference: "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, mục I.2",
    description:
      "Văn bản thông thường trình bày theo chiều dọc. Có thể trình bày theo chiều ngang đối với bảng, biểu nhưng không thể tách thành phụ lục riêng.",
  },

  // --------------------------------------------------
  // 2. LỀ TRANG
  // --------------------------------------------------
  {
    id: "MARGIN-001",
    category: "margin",
    title: "Lề trên",
    target: "top-margin",
    expected: {
      min: 20 * MM_TO_PT,
      max: 25 * MM_TO_PT,
      unit: "pt",
    },
    severity: "error",
    legalReference: "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, mục I.3",
    description: "Lề trên từ 20 mm đến 25 mm.",
  },
  {
    id: "MARGIN-002",
    category: "margin",
    title: "Lề dưới",
    target: "bottom-margin",
    expected: {
      min: 20 * MM_TO_PT,
      max: 25 * MM_TO_PT,
      unit: "pt",
    },
    severity: "error",
    legalReference: "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, mục I.3",
    description: "Lề dưới từ 20 mm đến 25 mm.",
  },
  {
    id: "MARGIN-003",
    category: "margin",
    title: "Lề trái",
    target: "left-margin",
    expected: {
      min: 30 * MM_TO_PT,
      max: 35 * MM_TO_PT,
      unit: "pt",
    },
    severity: "error",
    legalReference: "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, mục I.3",
    description: "Lề trái từ 30 mm đến 35 mm.",
  },
  {
    id: "MARGIN-004",
    category: "margin",
    title: "Lề phải",
    target: "right-margin",
    expected: {
      min: 15 * MM_TO_PT,
      max: 20 * MM_TO_PT,
      unit: "pt",
    },
    severity: "error",
    legalReference: "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, mục I.3",
    description: "Lề phải từ 15 mm đến 20 mm.",
  },

  // --------------------------------------------------
  // 3. PHÔNG CHỮ VÀ MÀU CHỮ
  // --------------------------------------------------
  {
    id: "FONT-001",
    category: "font",
    title: "Phông chữ Times New Roman",
    target: "font-name",
    expected: "Times New Roman",
    severity: "error",
    legalReference: "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, mục I.4",
    description:
      "Sử dụng phông chữ Times New Roman, bộ mã ký tự Unicode theo Tiêu chuẩn Việt Nam TCVN 6909:2001.",
  },
  {
    id: "FONT-002",
    category: "font",
    title: "Màu chữ đen",
    target: "font-color",
    expected: "#000000",
    severity: "warning",
    legalReference: "Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, mục I.4",
    description: "Màu chữ trong văn bản hành chính là màu đen.",
  },
] as const;
