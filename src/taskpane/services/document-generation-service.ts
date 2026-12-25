
/* global Word */
import { applyDocumentPageNumbering } from "./document-page-numbering";
import type { BuiltDocumentContent } from "./document-content-builder";
import { applyDocumentPageSetup } from "./document-page-setup";
import { writeGeneratedDocument } from "./document-writer";

export interface DocumentGenerationResult {
  success: boolean;
  stage: "precheck" | "page-setup" | "page-numbering" | "writing" | "completed";
  message: string;
}

export interface DocumentGenerationOptions {
  allowAppend?: boolean;
}

/**
 * Kiểm tra tài liệu Word hiện tại có trống hay không.
 * Không thay đổi nội dung hoặc định dạng tài liệu.
 */
async function isDocumentEmpty(): Promise<boolean> {
  return Word.run(async (context) => {
    const body = context.document.body;

    body.load("text");
    await context.sync();

    return body.text.trim().length === 0;
  });
}

/**
 * Điều phối quá trình tạo văn bản từ nội dung đã được xây dựng
 * và kiểm tra bởi document-content-builder.
 */
export async function generateDocument(
  document: BuiltDocumentContent,
  options: DocumentGenerationOptions = {},
): Promise<DocumentGenerationResult> {
  try {
    // Bước 1: Kiểm tra tài liệu Word trước khi thay đổi.
    if (!options.allowAppend) {
      const empty = await isDocumentEmpty();

      if (!empty) {
        return {
          success: false,
          stage: "precheck",
          message:
            "Tài liệu Word hiện tại đã có nội dung. Vui lòng mở tài liệu trống hoặc cho phép chèn nối tiếp.",
        };
      }
    }

    // Bước 2: Thiết lập khổ giấy và lề trang.
    const pageSetup = await applyDocumentPageSetup(
      document.pageLayout,
    );

    if (!pageSetup.success) {
      return {
        success: false,
        stage: "page-setup",
        message: pageSetup.message,
      };
    }

    const pageNumbering = await applyDocumentPageNumbering();

    if (!pageNumbering.success) {
    return {
        success: false,
        stage: "page-numbering",
        message: pageNumbering.message,
    };
    }
    // Bước 3: Ghi nội dung vào Word.
    const writeResult = await writeGeneratedDocument(document, {
    allowAppend: options.allowAppend ?? false,
    });

    // Không báo thành công nếu Word không ghi được nội dung.
    if (!writeResult.success) {
    return {
        success: false,
        stage: "writing",
        message: writeResult.message,
    };
    }

    return {
    success: true,
    stage: "completed",
    message: writeResult.message,
    };
  } catch (error) {
    return {
      success: false,
      stage: "writing",
      message:
        error instanceof Error
          ? error.message
          : "Đã xảy ra lỗi trong quá trình tạo văn bản.",
    };
  }
}
