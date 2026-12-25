
/* global Office, Word */

import type {
  BuiltDocumentBlock,
  BuiltDocumentContent,
} from "./document-content-builder";

import type {
  DocumentContentNode,
  TemplateComponent,
  TemplateComponentLayout,
} from "../models/document-template-model";

import { getDocumentTemplate } from "./template-registry";

export interface DocumentWriteResult {
  success: boolean;
  message: string;
}

export interface DocumentWriteOptions {
  /**
   * Mặc định false.
   * Chỉ cho phép chèn nối vào tài liệu đang có nội dung
   * khi người dùng chủ động truyền true.
   */
  allowAppend?: boolean;
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function linesToHtml(value?: string): string {
  if (!value?.trim()) {
    return "";
  }

  return value
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean)
    .map((line) => `<p>${escapeHtml(line)}</p>`)
    .join("");
}

function getFieldValue(
  fieldValues: Record<string, string>,
  fieldId?: string,
): string {
  if (!fieldId) {
    return "";
  }

  return fieldValues[fieldId]?.trim() ?? "";
}

function getLayoutStyle(
  layout?: TemplateComponentLayout,
): string {
  if (!layout) {
    return "";
  }

  const styles: string[] = [];

  if (layout.alignment) {
    styles.push(`text-align:${layout.alignment}`);
  }

  if (layout.bold) {
    styles.push("font-weight:bold");
  }

  if (layout.italic) {
    styles.push("font-style:italic");
  }

  if (layout.underline) {
    styles.push("text-decoration:underline");
  }

  if (layout.fontName) {
    styles.push(`font-family:'${escapeHtml(layout.fontName)}'`);
  }

  if (layout.fontSize) {
    styles.push(`font-size:${layout.fontSize}pt`);
  }

  if (layout.spaceBefore !== undefined) {
    styles.push(`margin-top:${layout.spaceBefore}pt`);
  }

  if (layout.spaceAfter !== undefined) {
    styles.push(`margin-bottom:${layout.spaceAfter}pt`);
  }

  if (layout.firstLineIndent !== undefined) {
    styles.push(`text-indent:${layout.firstLineIndent}pt`);
  }

  if (layout.leftIndent !== undefined) {
    styles.push(`margin-left:${layout.leftIndent}pt`);
  }

  if (layout.rightIndent !== undefined) {
    styles.push(`margin-right:${layout.rightIndent}pt`);
  }

  if (layout.lineSpacing !== undefined) {
    styles.push(`line-height:${layout.lineSpacing}pt`);
  }

  return styles.join(";");
}

function paragraph(
  content: string,
  layout?: TemplateComponentLayout,
  extraStyle = "",
): string {
  if (!content.trim()) {
    return "";
  }

  const styles = [
    "font-family:'Times New Roman'",
    "font-size:13pt",
    "margin-top:0",
    "margin-bottom:0",
    "line-height:normal",
    getLayoutStyle(layout),
    extraStyle,
  ]
    .filter(Boolean)
    .join(";");

  return `<p style="${styles}">${content}</p>`;
}


function renderHeader(
  components: TemplateComponent[],
  fields: Record<string, string>,
): string {
  // Chỉ lấy các cơ quan được khai báo trong cấu hình phần đầu trang.
  const organization = components
    .filter((component) => component.type === "organization-header")
    .map((component) => getFieldValue(fields, component.fieldId))
    .filter(Boolean)
    .map((value) => escapeHtml(value))
    .join("<br/>");

  const nationalHeader = components.find(
    (component) => component.type === "national-header",
  );

  const nationalText = escapeHtml(
    nationalHeader?.defaultText ?? "",
  ).replace(/\n/g, "<br/>");

  // Chỉ văn bản chính có các thành phần số văn bản và ngày ban hành.
  const hasDocumentMetadata = components.some(
    (component) =>
      component.type === "document-number" ||
      component.type === "document-location-date",
  );

  let metadataHtml = "";

  if (hasDocumentMetadata) {
    const number = getFieldValue(fields, "documentNumber");
    const symbol = getFieldValue(fields, "documentSymbol");
    const place = getFieldValue(fields, "place");
    const issueDate = getFieldValue(fields, "issueDate");

    const dateText = issueDate
      ? formatVietnameseDate(issueDate)
      : "";

    metadataHtml = `
      <tr>
        <td style="text-align:center;vertical-align:top">
          ${paragraph(
            [number, symbol]
              .filter(Boolean)
              .map(escapeHtml)
              .join(" - "),
          )}
        </td>
        <td style="text-align:center;vertical-align:top">
          ${paragraph(
            [place, dateText]
              .filter(Boolean)
              .map(escapeHtml)
              .join(", "),
            undefined,
            "font-style:italic",
          )}
        </td>
      </tr>
    `;
  }

  return `
    <table style="width:100%;border-collapse:collapse">
      <tr>
        <td style="width:45%;text-align:center;vertical-align:top">
          ${paragraph(organization, undefined, "font-weight:bold")}
        </td>
        <td style="width:55%;text-align:center;vertical-align:top">
          ${paragraph(nationalText, undefined, "font-weight:bold")}
        </td>
      </tr>
      ${metadataHtml}
    </table>
    <p>&nbsp;</p>
  `;
}

function formatVietnameseDate(value: string): string {
  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);

  if (!match) {
    return value;
  }

  const [, year, month, day] = match;

  return `ngày ${Number(day)} tháng ${Number(month)} năm ${year}`;
}

function buildAttachmentReference(
  fields: Record<string, string>,
  defaultText: string,
): string {
  // Nếu cấu hình đã có nội dung riêng, không tự ghi đè.
  if (!defaultText.includes("...")) {
    return defaultText;
  }

  const number = getFieldValue(fields, "documentNumber");
  const symbol = getFieldValue(fields, "documentSymbol");
  const issueDate = getFieldValue(fields, "issueDate");
  const issuingOrganization = getFieldValue(
    fields,
    "issuingOrganization",
  );

  // Tránh ghép ký hiệu hai lần nếu số văn bản đã chứa dấu "/".
  const fullDocumentNumber = number.includes("/")
    ? number
    : [number, symbol].filter(Boolean).join("/");

  const dateText = issueDate
    ? formatVietnameseDate(issueDate)
    : "";

  if (!fullDocumentNumber || !dateText || !issuingOrganization) {
    return defaultText;
  }

  return `(Kèm theo Quyết định số ${escapeHtml(
    fullDocumentNumber,
  )} ${escapeHtml(dateText)} của ${escapeHtml(
    issuingOrganization,
  )})`;
}

function renderContentNode(
  node: BuiltDocumentBlock | DocumentContentNode,
): string {
  const number = node.number?.trim() ?? "";
  const title = node.title?.trim() ?? "";
  const content = node.content?.trim() ?? "";

  const children = (node.children ?? [])
    .map((child) => renderContentNode(child))
    .join("");

  const bodyLayout: TemplateComponentLayout = {
    alignment: "justify",
    fontName: "Times New Roman",
    fontSize: 13,
    firstLineIndent: 28.35,
    spaceAfter: 6,
  };

  let heading = "";
  let headingLayout: TemplateComponentLayout | undefined;
  let headingBold = false;

  switch (node.type) {
    case "part":
      heading = `PHẦN ${number}${number ? ". " : ""}${escapeHtml(title)}`;
      headingLayout = {
        alignment: "center",
        bold: true,
        fontName: "Times New Roman",
        fontSize: 14,
        spaceBefore: 6,
        spaceAfter: 6,
      };
      break;

    case "chapter":
      heading = `CHƯƠNG ${number}${number ? ". " : ""}${escapeHtml(title)}`;
      headingLayout = {
        alignment: "center",
        bold: true,
        fontName: "Times New Roman",
        fontSize: 14,
        spaceBefore: 6,
        spaceAfter: 6,
      };
      break;

    case "section":
      heading = `MỤC ${number}${number ? ". " : ""}${escapeHtml(title)}`;
      headingLayout = {
        alignment: "center",
        bold: true,
        fontName: "Times New Roman",
        fontSize: 14,
        spaceBefore: 6,
        spaceAfter: 6,
      };
      break;

    case "article":
      heading = `Điều ${number}${number ? ". " : ""}${escapeHtml(title)}`;
      headingLayout = bodyLayout;
      headingBold = true;
      break;

    case "clause":
      heading = `${number ? `${escapeHtml(number)}. ` : ""}${escapeHtml(title)}`;
      headingLayout = bodyLayout;
      headingBold = Boolean(title);
      break;

    case "point":
      heading = `${number ? `${escapeHtml(number)}) ` : ""}${escapeHtml(title)}`;
      headingLayout = bodyLayout;
      break;

    case "paragraph":
      return content
        ? paragraph(escapeHtml(content), bodyLayout)
        : "";

    default:
      return "";
  }

  const headingHtml = heading
    ? paragraph(
        headingBold
          ? `<strong>${heading}</strong>`
          : heading,
        headingLayout,
      )
    : "";

  const contentHtml = content
    ? paragraph(escapeHtml(content), bodyLayout)
    : "";

  return headingHtml + contentHtml + children;
}

  const headingHtml = heading
    ? paragraph(
        `<strong>${heading}</strong>`,
        undefined,
        node.type === "part" ||
          node.type === "chapter" ||
          node.type === "section"
          ? "text-align:center"
          : "",
      )
    : "";

  const contentHtml = content
    ? paragraph(escapeHtml(content))
    : "";

  return headingHtml + contentHtml + children;
}

function renderLegalBasis(
  component: TemplateComponent,
  fields: Record<string, string>,
): string {
  const value = getFieldValue(fields, component.fieldId);

  const basisHtml = value
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean)
    .map((line) =>
      paragraph(
        escapeHtml(line),
        undefined,
        "font-style:italic",
      ),
    )
    .join("");

  const proposal = getFieldValue(fields, "proposal");

  const proposalHtml = proposal
    ? paragraph(
        `Theo đề nghị của ${escapeHtml(proposal)}.`,
        undefined,
        "font-style:italic",
      )
    : "";

  return basisHtml + proposalHtml;
}

function renderComponent(
  component: TemplateComponent,
  fields: Record<string, string>,
  body: BuiltDocumentBlock[],
): string {
  const value = getFieldValue(fields, component.fieldId);
  const defaultText = component.defaultText ?? "";
  const text = value || defaultText;

  switch (component.type) {
    case "organization-header":
    case "national-header":
    case "document-number":
    case "document-location-date":
      // Các thành phần này đã được xử lý chung trong renderHeader.
      return "";

    case "document-title":
      return paragraph(
        `<strong>${escapeHtml(text)}</strong>`,
        component.layout,
        "margin-top:12pt",
      );

    case "document-subtitle":
      return paragraph(
        escapeHtml(text),
        component.layout,
      );

    case "issuing-authority":
      return text
        ? paragraph(
            escapeHtml(text),
            undefined,
            "font-weight:bold",
          )
        : "";

    case "legal-basis":
      return renderLegalBasis(component, fields);

    case "decision-heading":
      return paragraph(
        `<strong>${escapeHtml(text)}</strong>`,
        component.layout,
      );

    case "document-body":
      return body.map(renderContentNode).join("");

    case "attachment-reference": {
        const reference = buildAttachmentReference(
            fields,
            component.defaultText ?? "",
        );

        const referenceHtml = paragraph(
            escapeHtml(reference),
            component.layout,
        );

        const separatorHtml = paragraph(
            "------------------",
            {
            alignment: "center",
            fontName: "Times New Roman",
            fontSize: 12,
            spaceBefore: 0,
            spaceAfter: 12,
            },
        );

        return `${referenceHtml}${separatorHtml}`;
        }
    case "recipient-list": {
      if (!value) {
        return "";
      }

      const recipients = value
        .split(/\r?\n/)
        .map((item) => item.trim())
        .filter(Boolean);

      return `
        <table style="width:100%;border-collapse:collapse">
          <tr>
            <td style="width:50%;vertical-align:top">
              ${paragraph("<strong>Nơi nhận:</strong>")}
              ${recipients
                .map((item) => paragraph(`- ${escapeHtml(item)}`))
                .join("")}
            </td>
            <td style="width:50%"></td>
          </tr>
        </table>
      `;
    }

    case "signer-block": {
      const signerTitle = getFieldValue(fields, "signerTitle");
      const signerName = getFieldValue(fields, "signerName");

      return `
        <table style="width:100%;border-collapse:collapse">
          <tr>
            <td style="width:50%"></td>
            <td style="width:50%;text-align:center;vertical-align:top">
              ${paragraph(
                `<strong>${escapeHtml(signerTitle)}</strong>`,
              )}
              ${paragraph("&nbsp;")}
              ${paragraph("&nbsp;")}
              ${paragraph("&nbsp;")}
              ${paragraph(`<strong>${escapeHtml(signerName)}</strong>`)}
            </td>
          </tr>
        </table>
      `;
    }

    case "custom-text":
      if (component.id === "drafting-information") {
        const draftingUnit = getFieldValue(fields, "draftingUnit");
        const drafterCode = getFieldValue(fields, "drafterCode");

        return paragraph(
          [draftingUnit, drafterCode]
            .filter(Boolean)
            .map(escapeHtml)
            .join(" - "),
          undefined,
          "font-size:11pt",
        );
      }

      return text ? linesToHtml(text) : "";

    default:
      return "";
  }
}

function renderComponents(
  components: TemplateComponent[],
  fields: Record<string, string>,
  body: BuiltDocumentBlock[],
): string {
  const orderedComponents = [...components].sort(
    (a, b) => a.order - b.order,
  );

  const headerComponents = orderedComponents.filter(
    (component) =>
      component.type === "organization-header" ||
      component.type === "national-header" ||
      component.type === "document-number" ||
      component.type === "document-location-date",
  );

  const otherComponents = orderedComponents.filter(
    (component) => !headerComponents.includes(component),
  );

  const headerHtml = headerComponents.length
    ? renderHeader(headerComponents, fields)
    : "";

  const contentHtml = otherComponents
    .map((component) =>
      renderComponent(component, fields, body),
    )
    .join("");

  return headerHtml + contentHtml;
}

function buildDocumentHtml(
  document: BuiltDocumentContent,
): string {
  const template = getDocumentTemplate(document.templateId);

  if (!template) {
    throw new Error("Không tìm thấy cấu hình mẫu văn bản.");
  }

  const mainHtml = renderComponents(
    template.components,
    document.fieldValues,
    document.body,
  );

  let attachmentHtml = "";

  if (template.attachment?.enabled) {
    const attachmentBody = document.attachmentBody ?? [];

    const attachmentComponents = template.attachment.components;

    attachmentHtml = `
      <div style="page-break-before:always">
        ${renderComponents(
          attachmentComponents,
          document.fieldValues,
          attachmentBody,
        )}
      </div>
    `;
  }

  return `
    <html>
      <head>
        <meta charset="utf-8"/>
      </head>
      <body>
        ${mainHtml}
        ${attachmentHtml}
      </body>
    </html>
  `;
}

/**
 * Chèn văn bản được tạo từ mẫu vào cuối tài liệu Word.
 *
 * Mặc định từ chối nếu tài liệu đang mở đã có nội dung,
 * nhằm tránh chèn nhầm vào văn bản hiện hữu.
 */
export async function writeGeneratedDocument(
  document: BuiltDocumentContent,
  options: DocumentWriteOptions = {},
): Promise<DocumentWriteResult> {
  try {
    const html = buildDocumentHtml(document);

    return await Word.run(async (context) => {
      const body = context.document.body;

      body.load("text");
      await context.sync();

      if (body.text.trim() && !options.allowAppend) {
        return {
          success: false,
          message:
            "Tài liệu Word hiện tại đã có nội dung. Hãy mở một tài liệu mới trước khi tạo văn bản.",
        };
      }

      body.insertHtml(html, Word.InsertLocation.end);

      await context.sync();

      return {
        success: true,
        message: "Đã chèn nội dung văn bản vào Word.",
      };
    });
  } catch (error) {
    return {
      success: false,
      message:
        error instanceof Error
          ? error.message
          : "Không thể ghi nội dung vào tài liệu Word.",
    };
  }
}
