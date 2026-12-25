
/* global Office, Word */

import type { TemplatePageLayout } from "../models/document-template-model";

export interface PageSetupResult {
  success: boolean;
  message: string;
}

const POINTS_PER_MM = 72 / 25.4;

function mmToPoints(value: number): number {
  return Number((value * POINTS_PER_MM).toFixed(2));
}

function validatePageLayout(
  layout: TemplatePageLayout,
): string | null {
  const margins = [
    layout.marginTop,
    layout.marginBottom,
    layout.marginLeft,
    layout.marginRight,
  ];

  if (margins.some((value) => !Number.isFinite(value) || value < 0)) {
    return "Thông số lề trang không hợp lệ.";
  }

  if (margins.some((value) => value > 100)) {
    return "Thông số lề trang vượt quá giới hạn cho phép.";
  }

  return null;
}

/**
 * Áp dụng khổ giấy, chiều giấy và lề trang
 * theo cấu hình của mẫu văn bản.
 *
 * Yêu cầu WordApi 1.3.
 */
export async function applyDocumentPageSetup(
  layout: TemplatePageLayout,
): Promise<PageSetupResult> {
  const validationError = validatePageLayout(layout);

  if (validationError) {
    return {
      success: false,
      message: validationError,
    };
  }

  if (
    !Office.context.requirements.isSetSupported(
      "WordApi",
      "1.3",
    )
  ) {
    return {
      success: false,
      message:
        "Phiên bản Word hiện tại chưa hỗ trợ WordApi 1.3. Không thể tự động thiết lập khổ giấy và lề trang bằng API này.",
    };
  }

  try {
    await Word.run(async (context) => {
      const pageSetup = context.document.pageSetup;

      pageSetup.set({
        paperSize: layout.paperSize,
        orientation:
          layout.orientation === "landscape"
            ? "Landscape"
            : "Portrait",
        topMargin: mmToPoints(layout.marginTop),
        bottomMargin: mmToPoints(layout.marginBottom),
        leftMargin: mmToPoints(layout.marginLeft),
        rightMargin: mmToPoints(layout.marginRight),
      });

      await context.sync();
    });

    return {
      success: true,
      message: "Đã thiết lập khổ giấy và lề trang theo mẫu.",
    };
  } catch (error) {
    return {
      success: false,
      message:
        error instanceof Error
          ? error.message
          : "Không thể thiết lập khổ giấy và lề trang.",
    };
  }
}
