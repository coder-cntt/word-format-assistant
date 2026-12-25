
/**
 * Mô hình dữ liệu mẫu văn bản hành chính.
 *
 * Căn cứ:
 * - Nghị định 30/2020/NĐ-CP.
 * - Phụ lục III: Bảng chữ viết tắt tên loại, mẫu trình bày
 *   văn bản hành chính và bản sao văn bản.
 *
 * File này chỉ khai báo kiểu dữ liệu và cấu trúc mẫu.
 * Nội dung mẫu cụ thể được khai báo trong template registry.
 */

/** Nhóm văn bản. */
export type DocumentFamily =
  | "administrative"
  | "party"
  | "military";

/** Định danh ba mẫu triển khai ở giai đoạn đầu. */
export type DocumentTemplateId =
  | "NQ_CA_BIET"
  | "QD_QUY_DINH_TRUC_TIEP"
  | "QD_QUY_DINH_GIAN_TIEP";

/** Loại thành phần trong cấu trúc văn bản. */
export type TemplateComponentType =
  | "organization-header"
  | "national-header"
  | "document-number"
  | "document-location-date"
  | "document-title"
  | "document-subtitle"
  | "issuing-authority"
  | "legal-basis"
  | "decision-heading"
  | "document-body"
  | "article"
  | "clause"
  | "point"
  | "recipient-list"
  | "signer-block"
  | "attachment-reference"
  | "custom-text";

/** Kiểu dữ liệu của trường nhập liệu. */
export type TemplateFieldType =
  | "text"
  | "multiline"
  | "date"
  | "number"
  | "select"
  | "person"
  | "organization";

/** Quy tắc kiểm tra dữ liệu đầu vào. */
export interface TemplateFieldValidation {
  required?: boolean;
  minLength?: number;
  maxLength?: number;
  pattern?: string;
  message?: string;
}

/** Một trường thông tin được sử dụng khi tạo văn bản. */
export interface TemplateField {
  id: string;
  label: string;
  type: TemplateFieldType;
  placeholder?: string;
  description?: string;
  defaultValue?: string;
  options?: Array<{
    label: string;
    value: string;
  }>;
  validation?: TemplateFieldValidation;

  /** Trường chỉ hiển thị khi điều kiện này được thỏa mãn. */
  visibleWhen?: {
    fieldId: string;
    equals: string;
  };
}

/** Cấu hình trình bày của một thành phần. */
export interface TemplateComponentLayout {
  alignment?: "left" | "center" | "right" | "justify";
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  fontName?: string;
  fontSize?: number;

  /** Đơn vị point (pt). */
  spaceBefore?: number;
  spaceAfter?: number;
  firstLineIndent?: number;
  leftIndent?: number;
  rightIndent?: number;
  lineSpacing?: number;
}

/** Một thành phần trong bố cục mẫu. */
export interface TemplateComponent {
  id: string;
  type: TemplateComponentType;
  label: string;

  /** Thứ tự hiển thị trong văn bản. */
  order: number;

  /** Liên kết với trường dữ liệu đầu vào. */
  fieldId?: string;

  /** Nội dung cố định của thành phần, nếu có. */
  defaultText?: string;

  /** Thành phần bắt buộc phải có trong văn bản. */
  required?: boolean;

  /** Cho phép người dùng thêm nhiều thành phần cùng loại. */
  repeatable?: boolean;

  /** Cho phép sửa nội dung sau khi tạo văn bản. */
  editable?: boolean;

  /** Các thành phần con, ví dụ Điều -> Khoản -> Điểm. */
  children?: TemplateComponent[];

  layout?: TemplateComponentLayout;
}

/** Cấu hình trang giấy và định dạng chung. */
export interface TemplatePageLayout {
  paperSize: "A4" | "A5";
  orientation: "portrait" | "landscape";

  marginTop: number;
  marginBottom: number;
  marginLeft: number;
  marginRight: number;

  unit: "mm";
}

/** Cấu hình tệp đính kèm của mẫu quyết định gián tiếp. */
export interface TemplateAttachmentConfig {
  enabled: boolean;
  required: boolean;
  title: string;
  description?: string;

  /** Thành phần cấu trúc của văn bản được ban hành kèm theo. */
  components: TemplateComponent[];
}

/** Một mẫu văn bản hoàn chỉnh. */
export interface DocumentTemplate {
  id: DocumentTemplateId;
  code: string;
  name: string;
  shortName: string;
  description: string;

  family: DocumentFamily;
  documentType: string;

  legalBasis: string;
  appendix: string;
  sampleNumber: string;

  /** Phiên bản cấu hình mẫu. */
  version: number;

  /** Các trường người dùng cần nhập. */
  fields: TemplateField[];

  /** Các thành phần tạo nên văn bản. */
  components: TemplateComponent[];

  /** Cấu hình trang và định dạng. */
  pageLayout: TemplatePageLayout;

  /** Chỉ sử dụng với mẫu có văn bản ban hành kèm theo. */
  attachment?: TemplateAttachmentConfig;

  /** Cho phép sử dụng mẫu trong giao diện tạo văn bản. */
  enabled: boolean;
}

/** Dữ liệu người dùng nhập khi tạo văn bản. */
export type TemplateFieldValues = Record<string, string>;

/** Một nút nội dung trong cây văn bản. */
export interface DocumentContentNode {
  id: string;
  type: "part" | "chapter" | "section" | "article" | "clause" | "point" | "paragraph";
  number?: string;
  title?: string;
  content?: string;
  children?: DocumentContentNode[];
}

/** Nội dung văn bản được tạo từ mẫu. */
export interface GeneratedDocumentContent {
  templateId: DocumentTemplateId;
  fieldValues: TemplateFieldValues;
  body: DocumentContentNode[];

  /** Nội dung văn bản ban hành kèm theo, nếu có. */
  attachmentBody?: DocumentContentNode[];
}

/** Trạng thái kiểm tra dữ liệu trước khi tạo văn bản. */
export interface TemplateValidationIssue {
  fieldId?: string;
  componentId?: string;
  message: string;
  severity: "error" | "warning";
}

export interface TemplateValidationResult {
  valid: boolean;
  issues: TemplateValidationIssue[];
}
