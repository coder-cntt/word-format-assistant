
import type {
  DocumentTemplate,
  DocumentTemplateId,
  TemplateField,
  TemplateFieldValues,
  TemplateValidationIssue,
  TemplateValidationResult,
} from "../models/document-template-model";

import { getDocumentTemplate } from "./template-registry";

/**
 * Chuyển giá trị trường thành chuỗi để kiểm tra.
 */
function getFieldValue(
  values: TemplateFieldValues,
  fieldId: string
): unknown {
  return (values as Record<string, unknown>)[fieldId];
}

/**
 * Chuẩn hóa giá trị thành chuỗi.
 */
function toText(value: unknown): string {
  if (value === null || value === undefined) {
    return "";
  }

  if (Array.isArray(value)) {
    return value.map((item) => String(item ?? "")).join("\n").trim();
  }

  return String(value).trim();
}

/**
 * Kiểm tra ngày theo định dạng YYYY-MM-DD.
 */
function isValidDate(value: string): boolean {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    return false;
  }

  const [year, month, day] = value.split("-").map(Number);
  const date = new Date(year, month - 1, day);

  return (
    date.getFullYear() === year &&
    date.getMonth() === month - 1 &&
    date.getDate() === day
  );
}

/**
 * Tạo một lỗi kiểm tra.
 */
function createIssue(
  fieldId: string,
  message: string,
  severity: "error" | "warning" = "error"
): TemplateValidationIssue {
  return {
    fieldId,
    message,
    severity,
  } as TemplateValidationIssue;
}

/**
 * Kiểm tra một trường dữ liệu.
 */
function validateField(
  field: TemplateField,
  values: TemplateFieldValues
): TemplateValidationIssue[] {
  const issues: TemplateValidationIssue[] = [];
  const value = getFieldValue(values, field.id);
  const text = toText(value);
  const validation = field.validation;

  const required = validation?.required;

  if (required && !text) {
    issues.push(
      createIssue(field.id, `Vui lòng nhập "${field.label}".`)
    );
    return issues;
  }

  // Không kiểm tra các điều kiện khác nếu trường không bắt buộc
  // và người dùng không nhập dữ liệu.
  if (!text) {
    return issues;
  }

  if (
    validation?.minLength !== undefined &&
    text.length < validation.minLength
  ) {
    issues.push(
      createIssue(
        field.id,
        validation.message ||
          `"${field.label}" phải có ít nhất ${validation.minLength} ký tự.`
      )
    );
  }

  if (
    validation?.maxLength !== undefined &&
    text.length > validation.maxLength
  ) {
    issues.push(
      createIssue(
        field.id,
        validation.message ||
          `"${field.label}" không được vượt quá ${validation.maxLength} ký tự.`
      )
    );
  }

  if (validation?.pattern) {
    try {
      const pattern = new RegExp(validation.pattern);

      if (!pattern.test(text)) {
        issues.push(
          createIssue(
            field.id,
            validation.message ||
              `"${field.label}" không đúng định dạng.`
          )
        );
      }
    } catch {
      issues.push(
        createIssue(
          field.id,
          `Cấu hình kiểm tra định dạng của trường "${field.label}" không hợp lệ.`,
          "warning"
        )
      );
    }
  }

  if (field.type === "date" && !isValidDate(text)) {
    issues.push(
      createIssue(
        field.id,
        `"${field.label}" phải là ngày hợp lệ theo định dạng YYYY-MM-DD.`
      )
    );
  }

  if (field.type === "number" && !Number.isFinite(Number(text))) {
    issues.push(
      createIssue(field.id, `"${field.label}" phải là một số hợp lệ.`)
    );
  }

  return issues;
}

/**
 * Kiểm tra toàn bộ trường dữ liệu của mẫu văn bản.
 */
export function validateTemplateFields(
  template: DocumentTemplate,
  values: TemplateFieldValues
): TemplateValidationResult {
  const issues: TemplateValidationIssue[] = [];

  for (const field of template.fields) {
    issues.push(...validateField(field, values));
  }

  return {
    valid: !issues.some((issue) => issue.severity === "error"),
    issues,
  };
}

/**
 * Kiểm tra dữ liệu theo mã mẫu văn bản.
 */
export function validateTemplateInput(
  templateId: DocumentTemplateId,
  values: TemplateFieldValues
): TemplateValidationResult {
  const template = getDocumentTemplate(templateId);

  if (!template || !template.enabled) {
    return {
      valid: false,
      issues: [
        {
          fieldId: "template",
          message: "Không tìm thấy mẫu văn bản hoặc mẫu đã bị vô hiệu hóa.",
          severity: "error",
        },
      ],
    };
  }

  return validateTemplateFields(template, values);
}

/**
 * Lấy danh sách lỗi để hiển thị ngắn gọn trên giao diện.
 */
export function getValidationMessages(
  result: TemplateValidationResult
): string[] {
  return result.issues.map((issue) => issue.message);
}

/**
 * Lấy các lỗi theo một trường dữ liệu cụ thể.
 */
export function getFieldValidationMessages(
  result: TemplateValidationResult,
  fieldId: string
): string[] {
  return result.issues
    .filter((issue) => issue.fieldId === fieldId)
    .map((issue) => issue.message);
}
