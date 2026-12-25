
import type {
  BuiltDocumentBlock,
  BuiltDocumentContent,
} from "./document-content-builder";

import { getDocumentTemplate } from "./template-registry";

type ParagraphRole =
  | "normal"
  | "center"
  | "right"
  | "bold"
  | "title"
  | "heading"
  | "article"
  | "signature";

interface ParagraphItem {
  text: string;
  role: ParagraphRole;
}

export interface WriteDocumentOptions {
  /**
   * Nếu true, xóa nội dung hiện tại trước khi tạo văn bản.
   * Mặc định false để tránh xóa nhầm tài liệu đang mở.
   */
  replaceExistingContent?: boolean;
}

function getField(
  content: BuiltDocumentContent,
  fieldId?: string
): string {
  if (!fieldId) {
    return "";
  }

  return content.fieldValues[fieldId]?.trim() ?? "";
}

function splitLines(value: string): string[] {
  return value
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);
}

function addFieldParagraphs(
  output: ParagraphItem[],
  value: string,
  role: ParagraphRole = "normal"
): void {
  splitLines(value).forEach((line) => {
    output.push({ text: line, role });
  });
}

function formatDate(value: string): string {
  if (!value) {
    return "";
  }

  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);

  if (match) {
    return `ngày ${Number(match[3])} tháng ${Number(match[2])} năm ${match[1]}`;
  }

  return value;
}

function buildHeader(
  content: BuiltDocumentContent,
  output: ParagraphItem[]
): void {
  const managingOrganization = getField(
    content,
    "managingOrganization"
  );

  const issuingOrganization = getField(
    content,
    "issuingOrganization"
  );

  const organizationCode = getField(
    content,
    "organizationCode"
  );

  const nationalHeader = [
    "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
    "Độc lập - Tự do - Hạnh phúc",
  ];

  if (managingOrganization) {
    output.push({
      text: managingOrganization.toUpperCase(),
      role: "center",
    });
  }

  if (issuingOrganization) {
    output.push({
      text: issuingOrganization.toUpperCase(),
      role: "bold",
    });
  }

  if (organizationCode) {
    output.push({
      text: organizationCode,
      role: "center",
    });
  }

  output.push({ text: "", role: "normal" });

  nationalHeader.forEach((line, index) => {
    output.push({
      text: line,
      role: index === 0 ? "bold" : "center",
    });
  });

  output.push({ text: "", role: "normal" });
}

function buildDocumentInformation(
  content: BuiltDocumentContent,
  output: ParagraphItem[]
): void {
  const number = getField(content, "documentNumber");
  const symbol = getField(content, "documentSymbol");

  if (number || symbol) {
    output.push({
      text: [number, symbol].filter(Boolean).join("/"),
      role: "center",
    });
  }

  const place = getField(content, "place");
  const issueDate = formatDate(
    getField(content, "issueDate")
  );

  if (place || issueDate) {
    output.push({
      text: [place, issueDate].filter(Boolean).join(", "),
      role: "right",
    });
  }
}

function buildLegalBasis(
  content: BuiltDocumentContent,
  output: ParagraphItem[]
): void {
  const legalBasis = getField(content, "legalBasis");

  if (legalBasis) {
    splitLines(legalBasis).forEach((line) => {
      output.push({
        text: line,
        role: "normal",
      });
    });
  }

  const proposal = getField(content, "proposal");

  if (proposal) {
    output.push({
      text: `Theo đề nghị của ${proposal}`,
      role: "normal",
    });
  }
}

function renderBlock(
  node: BuiltDocumentBlock,
  output: ParagraphItem[]
): void {
  const number = node.number?.trim();
  const title = node.title?.trim();
  const content = node.content?.trim();

  switch (node.type) {
    case "part":
    case "chapter":
    case "section": {
      const heading = [number, title].filter(Boolean).join(" ");

      if (heading) {
        output.push({
          text: heading.toUpperCase(),
          role: "heading",
        });
      }

      if (content) {
        output.push({ text: content, role: "normal" });
      }

      break;
    }

    case "article": {
      const heading = [
        number ? `Điều ${number}.` : "Điều",
        title,
      ].filter(Boolean).join(" ");

      output.push({
        text: heading,
        role: "article",
      });

      if (content) {
        output.push({ text: content, role: "normal" });
      }

      break;
    }

    case "clause": {
      const heading = [
        number ? `${number}.` : "",
        title,
      ].filter(Boolean).join(" ");

      if (heading) {
        output.push({ text: heading, role: "normal" });
      }

      if (content) {
        output.push({ text: content, role: "normal" });
      }

      break;
    }

    case "point": {
      const heading = [
        number ? `${number})` : "",
        title,
      ].filter(Boolean).join(" ");

      if (heading) {
        output.push({ text: heading, role: "normal" });
      }

      if (content) {
        output.push({ text: content, role: "normal" });
      }

      break;
    }

    case "paragraph": {
      if (content) {
        output.push({ text: content, role: "normal" });
      }

      break;
    }
  }

  node.children.forEach((child) => {
    renderBlock(child, output);
  });
}

function buildStructuredBody(
  nodes: BuiltDocumentBlock[],
  output: ParagraphItem[]
): void {
  nodes.forEach((node) => renderBlock(node, output));
}

function buildDocumentParagraphs(
  content: BuiltDocumentContent
): ParagraphItem[] {
  const template = getDocumentTemplate(content.templateId);

  if (!template) {
    throw new Error("Không tìm thấy mẫu văn bản.");
  }

  const output: ParagraphItem[] = [];

  buildHeader(content, output);
  buildDocumentInformation(content, output);

  output.push({ text: "", role: "normal" });

  output.push({
    text: template.name.toUpperCase(),
    role: "title",
  });

  const summary = getField(content, "documentSummary");

  if (summary) {
    output.push({
      text: summary,
      role: "center",
    });
  }

  output.push({ text: "", role: "normal" });

  const authority = getField(content, "issuingAuthority");

  if (authority) {
    output.push({
      text: authority,
      role: "bold",
    });
  }

  buildLegalBasis(content, output);

  const isResolution = content.templateId === "NQ_CA_BIET";

  if (isResolution) {
    output.push({
      text: "QUYẾT NGHỊ:",
      role: "bold",
    });
  } else {
    output.push({
      text: "QUYẾT ĐỊNH:",
      role: "bold",
    });
  }

  buildStructuredBody(content.body, output);

  if (content.attachmentBody?.length) {
    output.push({ text: "", role: "normal" });
    output.push({
      text: "PHỤ LỤC",
      role: "title",
    });

    buildStructuredBody(content.attachmentBody, output);
  }

  const recipients = getField(content, "recipients");

  if (recipients) {
    output.push({ text: "", role: "normal" });
    output.push({ text: "Nơi nhận:", role: "bold" });

    splitLines(recipients).forEach((line) => {
      output.push({
        text: line,
        role: "normal",
      });
    });
  }

  const signerTitle = getField(content, "signerTitle");
  const signerName = getField(content, "signerName");

  if (signerTitle || signerName) {
    output.push({ text: "", role: "normal" });
    output.push({
      text: signerTitle.toUpperCase(),
      role: "signature",
    });

    output.push({ text: "", role: "normal" });
    output.push({
      text: signerName,
      role: "signature",
    });
  }

  return output;
}

function applyParagraphFormat(
  paragraph: Word.Paragraph,
  role: ParagraphRole
): void {
  paragraph.font.name = "Times New Roman";
  paragraph.font.size = 13;

  paragraph.format.spaceBefore = 0;
  paragraph.format.spaceAfter = 0;

  switch (role) {
    case "center":
      paragraph.format.alignment = Word.Alignment.center;
      break;

    case "right":
      paragraph.format.alignment = Word.Alignment.right;
      break;

    case "title":
      paragraph.format.alignment = Word.Alignment.center;
      paragraph.font.bold = true;
      paragraph.font.size = 14;
      break;

    case "heading":
    case "article":
    case "bold":
      paragraph.font.bold = true;
      break;

    case "signature":
      paragraph.format.alignment = Word.Alignment.center;
      paragraph.font.bold = true;
      break;

    default:
      paragraph.format.alignment = Word.Alignment.justified;
      break;
  }
}

/**
 * Ghi nội dung văn bản vào tài liệu Word đang mở.
 */
export async function writeGeneratedDocument(
  content: BuiltDocumentContent,
  options: WriteDocumentOptions = {}
): Promise<void> {
  const paragraphs = buildDocumentParagraphs(content);

  await Word.run(async (context) => {
    const body = context.document.body;

    if (options.replaceExistingContent) {
      body.clear();
    }

    paragraphs.forEach((item) => {
      const paragraph = body.insertParagraph(
        item.text,
        Word.InsertLocation.end
      );

      applyParagraphFormat(paragraph, item.role);
    });

    await context.sync();
  });
}
