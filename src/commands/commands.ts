
/* global Office */

import { readDocumentText } from "../taskpane/services/document-reader";
import { checkDocumentSpelling } from "../taskpane/services/spelling-orchestrator";
import { highlightSpellingIssues } from "../taskpane/services/spelling-annotation";

/**
 * KT09: Kiểm tra chính tả bằng AI và bôi màu từ sai trực tiếp trong Word.
 */
async function checkSpellingCommand(
  event: Office.AddinCommands.Event
): Promise<void> {
  try {
    // 1. Đọc nội dung tài liệu Word.
    const paragraphs = await readDocumentText();

    // 2. Kiểm tra chính tả bằng AI cục bộ.
    const result = await checkDocumentSpelling(paragraphs);

    // 3. Bôi màu những từ sai đã xác minh vị trí.
    const highlightResult = await highlightSpellingIssues(
      result.issues
    );

    console.log("[KT09] Số đoạn đã kiểm tra:", result.paragraphCount);
    console.log("[KT09] Số lỗi AI đề xuất:", result.issues.length);
    console.log("[KT09] Kết quả đánh dấu:", highlightResult);

  } catch (error) {
    console.error("[KT09] Không thể kiểm tra chính tả:", error);
  } finally {
    event.completed();
  }
}

Office.onReady(() => {
  Office.actions.associate(
    "checkSpellingCommand",
    checkSpellingCommand
  );
});
