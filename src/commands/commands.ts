
/* global Office */

import { readDocumentText } from "../taskpane/services/document-reader";
import { checkDocumentSpelling } from "../taskpane/services/spelling-orchestrator";
import { insertSpellingAnnotations } from "../taskpane/services/spelling-annotation";

/**
 * Kiểm tra chính tả trực tiếp trên tài liệu Word.
 */
async function checkSpellingCommand(
  event: Office.AddinCommands.Event
): Promise<void> {
  try {
    // 1. Đọc nội dung tài liệu Word.
    const paragraphs = await readDocumentText();

    // 2. Gửi nội dung đến AI để kiểm tra chính tả.
    const result = await checkDocumentSpelling(paragraphs);

    // 3. Đánh dấu các vị trí nghi vấn trong tài liệu.
    const annotationResult = await insertSpellingAnnotations(
      result.issues
    );

    // Ghi kết quả để phục vụ kiểm tra trong giai đoạn thử nghiệm.
    console.log(
      "[KT09] Số đoạn đã kiểm tra:",
      result.paragraphCount
    );

    console.log(
      "[KT09] Số lỗi nghi vấn:",
      result.issues.length
    );

    console.log(
      "[KT09] Kết quả tạo đề xuất:",
      annotationResult
    );
  } catch (error) {
    console.error("[KT09] Không thể kiểm tra chính tả:", error);
  } finally {
    // Báo cho Office biết lệnh đã hoàn tất.
    event.completed();
  }
}

Office.onReady(() => {
  Office.actions.associate(
    "checkSpellingCommand",
    checkSpellingCommand
  );
});
