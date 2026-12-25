
import type {
  DocumentContentNode,
  DocumentTemplate,
  DocumentTemplateId,
  GeneratedDocumentContent,
  TemplateFieldValues,
  TemplateValidationIssue,
  TemplateValidationResult,
  TemplatePageLayout,
} from "../models/document-template-model";

import { getDocumentTemplate } from "./template-registry";
import { validateTemplateFields } from "./template-validator";

/**
 * Cấu trúc nội dung đã được chuẩn hóa,
 * sẵn sàng chuyển thành các đoạn văn bản trong Word.
 */
export interface BuiltDocumentBlock {
  id: string;
  type: DocumentContentNode["type"];
  number?: string;
  title?: string;
  content?: string;
  children: BuiltDocumentBlock[];
}

export interface BuiltDocumentContent {
  templateId: DocumentTemplateId;
  templateName: string;
  fieldValues: TemplateFieldValues;
  body: BuiltDocumentBlock[];
  attachmentBody?: BuiltDocumentBlock[];
  pageLayout: TemplatePageLayout;
}

export interface DocumentContentBuildResult {
  success: boolean;
  document?: BuiltDocumentContent;
  validation: TemplateValidationResult;
}

const ALLOWED_CHILDREN: Record<
  DocumentContentNode["type"],
  DocumentContentNode["type"][]
> = {
  part: ["chapter", "section", "article", "paragraph"],
  chapter: ["section", "article", "paragraph"],
  section: ["article", "paragraph"],
  article: ["clause", "paragraph"],
  clause: ["point", "paragraph"],
  point: ["paragraph"],
  paragraph: [],
};

function normalizeText(value?: string): string | undefined {
  const normalized = value?.trim();
  return normalized ? normalized : undefined;
}

function hasMeaningfulContent(
  nodes?: DocumentContentNode[]
): boolean {
  if (!nodes?.length) {
    return false;
  }

  return nodes.some((node) => {
    return Boolean(
      normalizeText(node.title) ||
      normalizeText(node.content) ||
      normalizeText(node.number) ||
      hasMeaningfulContent(node.children)
    );
  });
}

function createIssue(
  message: string,
  fieldId?: string,
  componentId?: string
): TemplateValidationIssue {
  return {
    message,
    severity: "error",
    ...(fieldId ? { fieldId } : {}),
    ...(componentId ? { componentId } : {}),
  };
}

function validateNodeTree(
  nodes: DocumentContentNode[],
  parentType: DocumentContentNode["type"] | null,
  usedIds: Set<string>,
  issues: TemplateValidationIssue[],
  location: string,
  depth = 0
): void {
  if (depth > 12) {
    issues.push(
      createIssue(
        `${location}: Cấu trúc nội dung vượt quá 12 cấp.`,
        undefined,
        "document-body"
      )
    );
    return;
  }

  nodes.forEach((node, index) => {
    const nodeLocation = `${location}, thành phần ${index + 1}`;

    if (!node.id?.trim()) {
      issues.push(
        createIssue(
          `${nodeLocation}: Thiếu mã định danh.`,
          undefined,
          "document-body"
        )
      );
    } else if (usedIds.has(node.id)) {
      issues.push(
        createIssue(
          `${nodeLocation}: Mã định danh "${node.id}" bị trùng.`,
          undefined,
          "document-body"
        )
      );
    } else {
      usedIds.add(node.id);
    }

    if (
      parentType === null &&
      (node.type === "clause" || node.type === "point")
    ) {
      issues.push(
        createIssue(
          `${nodeLocation}: ${node.type} không được đặt trực tiếp ở cấp nội dung gốc.`,
          undefined,
          "document-body"
        )
      );
    }

    if (
      parentType !== null &&
      !ALLOWED_CHILDREN[parentType].includes(node.type)
    ) {
      issues.push(
        createIssue(
          `${nodeLocation}: Không thể đặt "${node.type}" bên trong "${parentType}".`,
          undefined,
          "document-body"
        )
      );
    }

    if (
      node.type === "paragraph" &&
      node.children?.length
    ) {
      issues.push(
        createIssue(
          `${nodeLocation}: Đoạn văn không được chứa thành phần con.`,
          undefined,
          "document-body"
        )
      );
    }

    if (
      node.type === "paragraph" &&
      !normalizeText(node.content)
    ) {
      issues.push(
        createIssue(
          `${nodeLocation}: Đoạn văn chưa có nội dung.`,
          undefined,
          "document-body"
        )
      );
    }

    if (node.children?.length) {
      validateNodeTree(
        node.children,
        node.type,
        usedIds,
        issues,
        nodeLocation,
        depth + 1
      );
    }
  });
}

function normalizeNodes(
  nodes: DocumentContentNode[]
): BuiltDocumentBlock[] {
  return nodes.map((node) => ({
    id: node.id.trim(),
    type: node.type,
    ...(normalizeText(node.number)
      ? { number: normalizeText(node.number) }
      : {}),
    ...(normalizeText(node.title)
      ? { title: normalizeText(node.title) }
      : {}),
    ...(normalizeText(node.content)
      ? { content: normalizeText(node.content) }
      : {}),
    children: normalizeNodes(node.children ?? []),
  }));
}

/**
 * Kiểm tra cấu trúc nội dung văn bản.
 */
export function validateDocumentContent(
  content: GeneratedDocumentContent,
  template?: DocumentTemplate
): TemplateValidationResult {
  const issues: TemplateValidationIssue[] = [];

  const resolvedTemplate =
    template ?? getDocumentTemplate(content.templateId);

  if (!resolvedTemplate || !resolvedTemplate.enabled) {
    return {
      valid: false,
      issues: [
        createIssue(
          "Không tìm thấy mẫu văn bản hoặc mẫu đã bị vô hiệu hóa.",
          "template"
        ),
      ],
    };
  }

  if (resolvedTemplate.id !== content.templateId) {
    issues.push(
      createIssue(
        "Mã mẫu văn bản không khớp với dữ liệu nội dung.",
        "template"
      )
    );
  }

  const fieldValidation = validateTemplateFields(
    resolvedTemplate,
    content.fieldValues ?? {}
  );

  issues.push(...fieldValidation.issues);

  if (!hasMeaningfulContent(content.body)) {
    issues.push(
      createIssue(
        "Văn bản chưa có nội dung chính.",
        undefined,
        "document-body"
      )
    );
  }

  const usedIds = new Set<string>();

  if (content.body?.length) {
    validateNodeTree(
      content.body,
      null,
      usedIds,
      issues,
      "Nội dung chính"
    );
  }

  const hasAttachmentContent = hasMeaningfulContent(
    content.attachmentBody
  );

  if (resolvedTemplate.attachment?.required && !hasAttachmentContent) {
    issues.push(
      createIssue(
        "Mẫu văn bản yêu cầu có nội dung phụ lục kèm theo.",
        undefined,
        "attachment"
      )
    );
  }

  if (!resolvedTemplate.attachment && hasAttachmentContent) {
    issues.push(
      createIssue(
        "Mẫu văn bản này không hỗ trợ nội dung phụ lục riêng.",
        undefined,
        "attachment"
      )
    );
  }

  if (content.attachmentBody?.length) {
    validateNodeTree(
      content.attachmentBody,
      null,
      usedIds,
      issues,
      "Nội dung phụ lục"
    );
  }

  return {
    valid: issues.every((issue) => issue.severity !== "error"),
    issues,
  };
}

/**
 * Kiểm tra và xây dựng dữ liệu văn bản hoàn chỉnh.
 * Không thực hiện thao tác ghi vào Word.
 */
export function buildDocumentContent(
  content: GeneratedDocumentContent
): DocumentContentBuildResult {
  const template = getDocumentTemplate(content.templateId);

  const validation = validateDocumentContent(content, template);

  if (!validation.valid || !template) {
    return {
      success: false,
      validation,
    };
  }

  const document: BuiltDocumentContent = {
    templateId: template.id,
    templateName: template.name,
    fieldValues: { ...(content.fieldValues ?? {}) },
    body: normalizeNodes(content.body ?? []),
    pageLayout: { ...template.pageLayout },
    ...(content.attachmentBody?.length
      ? {
          attachmentBody: normalizeNodes(
            content.attachmentBody
          ),
        }
      : {}),
  };

  return {
    success: true,
    document,
    validation,
  };
}
