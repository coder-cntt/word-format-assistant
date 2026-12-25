
/* global Office, Word */

export interface PageNumberingResult {
  success: boolean;
  message: string;
}

const PAGE_NUMBER_HEADER_OOXML = `
<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:pPr>
    <w:jc w:val="center"/>
    <w:spacing w:before="0" w:after="0"/>
  </w:pPr>
  <w:r>
    <w:rPr>
      <w:rFonts
        w:ascii="Times New Roman"
        w:hAnsi="Times New Roman"
        w:eastAsia="Times New Roman"/>
      <w:sz w:val="26"/>
      <w:szCs w:val="26"/>
    </w:rPr>
  </w:r>
  <w:fldSimple w:instr=" PAGE " w:dirty="true">
    <w:r>
      <w:rPr>
        <w:rFonts
          w:ascii="Times New Roman"
          w:hAnsi="Times New Roman"
          w:eastAsia="Times New Roman"/>
        <w:sz w:val="26"/>
        <w:szCs w:val="26"/>
      </w:rPr>
      <w:t>2</w:t>
    </w:r>
  </w:fldSimple>
</w:p>
`;

export async function applyDocumentPageNumbering(): Promise<PageNumberingResult> {
  if (
    !Office.context.requirements.isSetSupported(
      "WordApi",
      "1.3",
    )
  ) {
    return {
      success: false,
      message:
        "Word hiện tại chưa hỗ trợ API cần thiết để thiết lập đánh số trang tự động.",
    };
  }

  try {
    await Word.run(async (context) => {
      const section = context.document.sections.getFirst();

      // Không hiển thị số trang ở trang đầu tiên.
      section.pageSetup.differentFirstPageHeaderFooter = true;

      // Xóa nội dung Header chính cũ để tránh trùng số trang.
      const primaryHeader = section.getHeader(
        Word.HeaderFooterType.primary,
      );

      primaryHeader.clear();

      // Chèn trường PAGE để Word tự cập nhật số trang.
      primaryHeader.insertOoxml(
        PAGE_NUMBER_HEADER_OOXML,
        Word.InsertLocation.end,
      );

      await context.sync();
    });

    return {
      success: true,
      message:
        "Đã thiết lập đánh số trang tự động, căn giữa phía trên và ẩn số trang đầu tiên.",
    };
  } catch (error) {
    return {
      success: false,
      message:
        error instanceof Error
          ? error.message
          : "Không thể thiết lập đánh số trang tự động.",
    };
  }
}
