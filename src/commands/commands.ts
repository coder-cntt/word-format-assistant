
/* global Office, Word */

import { readDocumentText } from "../taskpane/services/document-reader";
import { checkDocumentSpelling } from "../taskpane/services/spelling-orchestrator";
import { insertSpellingAnnotations } from "../taskpane/services/spelling-annotation";

let annotationPopupHandlerRegistered = false;

/**
 * Đăng ký sự kiện khi người dùng thao tác trên popup chính tả.
 */
async function registerAnnotationPopupHandler(): Promise<void> {
  if (annotationPopupHandlerRegistered) {
    return;
  }

  if (!Office.context.requirements.isSetSupported("WordApi", "1.8")) {
    console.warn(
      "[KT09] Word chưa hỗ trợ popup Annotation API 1.8. Sẽ dùng cơ chế dự phòng."
    );
    return;
  }

  await Word.run(async (context) => {
    context.document.onAnnotationPopupAction.add(async (args) => {
      if (args.action === "Accept") {
        console.log(
          "[KT09] Người dùng chấp nhận đề xuất:",
          args.critiqueSuggestion
        );
      } else if (args.action === "Reject") {
        console.log("[KT09] Người dùng bỏ qua đề xuất.");
      }
    });

    await context.sync();
  });

  annotationPopupHandlerRegistered = true;
}

/**
 * Kiểm tra chính tả trực tiếp trên tài liệu Word.
 */
async function checkSpellingCommand(
  event: Office.AddinCommands.Event
): Promise<void> {
  try {
    // 1. Đăng ký sự kiện popup.
    await registerAnnotationPopupHandler();

    // 2. Đọc nội dung tài liệu.
    const paragraphs = await readDocumentText();

    // 3. Gửi nội dung đến AI kiểm tra.
    const result = await checkDocumentSpelling(paragraphs);

    // 4. Tạo đề xuất trực tiếp trong Word.
    const annotationResult = await insertSpellingAnnotations(
      result.issues
    );

    console.log("[KT09] Số đoạn đã kiểm tra:", result.paragraphCount);
    console.log("[KT09] Số lỗi nghi vấn:", result.issues.length);
    console.log("[KT09] Kết quả Annotation:", annotationResult);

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
