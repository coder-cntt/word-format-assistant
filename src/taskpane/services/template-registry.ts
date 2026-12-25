
import type {
  DocumentTemplate,
  DocumentTemplateId,
  TemplateComponent,
  TemplateField,
} from "../models/document-template-model";

/**
 * Danh mục mẫu văn bản hành chính.
 *
 * Căn cứ: Phụ lục III ban hành kèm Nghị định 30/2020/NĐ-CP.
 * Phạm vi hiện tại: Mẫu 1.1, 1.2 và 1.3.
 */

const commonFields: TemplateField[] = [
  {
    id: "managingOrganization",
    label: "Tên cơ quan, tổ chức chủ quản",
    type: "text",
    placeholder: "Nhập tên cơ quan chủ quản trực tiếp",
    description: "Có thể để trống nếu không có cơ quan chủ quản trực tiếp.",
  },
  {
    id: "issuingOrganization",
    label: "Tên cơ quan, tổ chức ban hành",
    type: "text",
    placeholder: "Nhập tên cơ quan hoặc chức danh nhà nước ban hành",
    validation: { required: true },
  },
  {
    id: "organizationCode",
    label: "Chữ viết tắt tên cơ quan",
    type: "text",
    placeholder: "Ví dụ: UBND, BCT, ...",
    validation: { required: true },
  },
  {
    id: "documentNumber",
    label: "Số văn bản",
    type: "text",
    placeholder: "Nhập số văn bản",
    validation: { required: true },
  },
  {
    id: "documentSymbol",
    label: "Ký hiệu văn bản",
    type: "text",
    placeholder: "Ví dụ: NQ-UBND hoặc QĐ-UBND",
    validation: { required: true },
  },
  {
    id: "place",
    label: "Địa danh ban hành",
    type: "text",
    placeholder: "Nhập địa danh",
    validation: { required: true },
  },
  {
    id: "issueDate",
    label: "Ngày ban hành",
    type: "date",
    validation: { required: true },
  },
  {
    id: "documentSummary",
    label: "Trích yếu nội dung",
    type: "multiline",
    placeholder: "Nhập trích yếu văn bản",
    validation: { required: true },
  },
  {
    id: "issuingAuthority",
    label: "Thẩm quyền ban hành",
    type: "text",
    placeholder: "Nhập chức vụ người đứng đầu hoặc tên tập thể/cơ quan có thẩm quyền",
    validation: { required: true },
  },
  {
    id: "legalBasis",
    label: "Các căn cứ ban hành",
    type: "multiline",
    placeholder: "Nhập từng căn cứ ban hành văn bản",
    description: "Có thể bổ sung nhiều căn cứ.",
    validation: { required: true },
  },
  {
    id: "proposal",
    label: "Cơ quan hoặc đơn vị đề nghị",
    type: "text",
    placeholder: "Nhập cơ quan, đơn vị đề nghị",
  },
  {
    id: "recipients",
    label: "Nơi nhận",
    type: "multiline",
    placeholder: "Mỗi nơi nhận nhập trên một dòng",
  },
  {
    id: "signerTitle",
    label: "Chức vụ hoặc quyền hạn người ký",
    type: "text",
    placeholder: "Nhập chức vụ hoặc quyền hạn người ký",
    validation: { required: true },
  },
  {
    id: "signerName",
    label: "Họ và tên người ký",
    type: "text",
    placeholder: "Nhập họ và tên",
    validation: { required: true },
  },
  {
    id: "draftingUnit",
    label: "Đơn vị soạn thảo",
    type: "text",
    placeholder: "Nhập chữ viết tắt đơn vị soạn thảo",
  },
  {
    id: "drafterCode",
    label: "Ký hiệu người soạn thảo",
    type: "text",
    placeholder: "Nhập ký hiệu người soạn thảo",
  },
];

const resolutionFields: TemplateField[] = [
  ...commonFields,
  {
    id: "resolutionContent",
    label: "Nội dung nghị quyết",
    type: "multiline",
    placeholder: "Nhập nội dung nghị quyết hoặc xây dựng theo từng điều, khoản, điểm",
    validation: { required: true },
  },
];

const directDecisionFields: TemplateField[] = [
  ...commonFields,
  {
    id: "decisionContent",
    label: "Nội dung quyết định",
    type: "multiline",
    placeholder: "Nhập nội dung quyết định hoặc xây dựng theo từng điều, khoản, điểm",
    validation: { required: true },
  },
];

const indirectDecisionFields: TemplateField[] = [
  ...commonFields,
  {
    id: "attachmentDocumentType",
    label: "Tên loại văn bản ban hành kèm theo",
    type: "text",
    placeholder: "Ví dụ: Quy chế, Quy định, Kế hoạch...",
    validation: { required: true },
  },
  {
    id: "attachmentDocumentTitle",
    label: "Tên văn bản ban hành kèm theo",
    type: "multiline",
    placeholder: "Nhập tên hoặc trích yếu văn bản kèm theo",
    validation: { required: true },
  },
  {
    id: "attachmentContent",
    label: "Nội dung văn bản kèm theo",
    type: "multiline",
    placeholder: "Nhập nội dung văn bản được ban hành hoặc phê duyệt kèm theo",
    validation: { required: true },
  },
];

const commonPageLayout = {
  paperSize: "A4" as const,
  orientation: "portrait" as const,
  marginTop: 20,
  marginBottom: 20,
  marginLeft: 30,
  marginRight: 15,
  unit: "mm" as const,
};

/** Các thành phần thể thức chung ở phần đầu văn bản. */
function createHeaderComponents(): TemplateComponent[] {
  return [
    {
      id: "managing-organization",
      type: "organization-header",
      label: "Tên cơ quan, tổ chức chủ quản",
      order: 1,
      fieldId: "managingOrganization",
      editable: true,
    },
    {
      id: "issuing-organization",
      type: "organization-header",
      label: "Tên cơ quan, tổ chức ban hành",
      order: 2,
      fieldId: "issuingOrganization",
      required: true,
      editable: true,
    },
    {
      id: "national-header",
      type: "national-header",
      label: "Quốc hiệu và tiêu ngữ",
      order: 3,
      defaultText: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc",
      required: true,
      editable: false,
      layout: { alignment: "center", bold: true },
    },
    {
      id: "document-number",
      type: "document-number",
      label: "Số và ký hiệu văn bản",
      order: 4,
      fieldId: "documentNumber",
      required: true,
      editable: true,
    },
    {
      id: "document-symbol",
      type: "document-number",
      label: "Ký hiệu văn bản",
      order: 5,
      fieldId: "documentSymbol",
      required: true,
      editable: true,
    },
    {
      id: "location-date",
      type: "document-location-date",
      label: "Địa danh và ngày tháng năm",
      order: 6,
      fieldId: "place",
      required: true,
      editable: true,
    },
  ];
}

/** Các thành phần thể thức chung ở phần cuối văn bản. */
function createFooterComponents(): TemplateComponent[] {
  return [
    {
      id: "recipient-list",
      type: "recipient-list",
      label: "Nơi nhận",
      order: 90,
      fieldId: "recipients",
      editable: true,
    },
    {
      id: "signer-block",
      type: "signer-block",
      label: "Khối chữ ký",
      order: 100,
      required: true,
      editable: true,
      children: [
        {
          id: "signer-title",
          type: "custom-text",
          label: "Quyền hạn, chức vụ người ký",
          order: 1,
          fieldId: "signerTitle",
          required: true,
          editable: true,
        },
        {
          id: "signer-name",
          type: "custom-text",
          label: "Họ và tên",
          order: 2,
          fieldId: "signerName",
          required: true,
          editable: true,
        },
      ],
    },
    {
      id: "drafting-information",
      type: "custom-text",
      label: "Thông tin đơn vị soạn thảo và người soạn thảo",
      order: 110,
      editable: true,
      children: [
        {
          id: "drafting-unit",
          type: "custom-text",
          label: "Đơn vị soạn thảo",
          order: 1,
          fieldId: "draftingUnit",
          editable: true,
        },
        {
          id: "drafter-code",
          type: "custom-text",
          label: "Ký hiệu người soạn thảo",
          order: 2,
          fieldId: "drafterCode",
          editable: true,
        },
      ],
    },
  ];
}

/** Cấu trúc nội dung nhiều cấp dùng cho nghị quyết và quyết định. */
function createStructuredBody(
  bodyId: string,
  bodyLabel: string,
): TemplateComponent {
  return {
    id: bodyId,
    type: "document-body",
    label: bodyLabel,
    order: 50,
    required: true,
    repeatable: true,
    editable: true,
    children: [
      {
        id: `${bodyId}-article`,
        type: "article",
        label: "Điều",
        order: 1,
        required: true,
        repeatable: true,
        editable: true,
        children: [
          {
            id: `${bodyId}-clause`,
            type: "clause",
            label: "Khoản",
            order: 1,
            repeatable: true,
            editable: true,
            children: [
              {
                id: `${bodyId}-point`,
                type: "point",
                label: "Điểm",
                order: 1,
                repeatable: true,
                editable: true,
              },
            ],
          },
        ],
      },
    ],
  };
}

function createLegalBasisComponent(): TemplateComponent {
  return {
    id: "legal-basis",
    type: "legal-basis",
    label: "Căn cứ ban hành",
    order: 30,
    fieldId: "legalBasis",
    required: true,
    repeatable: true,
    editable: true,
    children: [
      {
        id: "proposal",
        type: "custom-text",
        label: "Theo đề nghị của",
        order: 99,
        fieldId: "proposal",
        editable: true,
      },
    ],
  };
}

function createAuthorityComponent(): TemplateComponent {
  return {
    id: "issuing-authority",
    type: "issuing-authority",
    label: "Thẩm quyền ban hành",
    order: 20,
    fieldId: "issuingAuthority",
    required: true,
    editable: true,
  };
}

function createCommonComponents(): TemplateComponent[] {
  return [
    ...createHeaderComponents(),
    createAuthorityComponent(),
    createLegalBasisComponent(),
    ...createFooterComponents(),
  ];
}

/** Mẫu 1.1 - Nghị quyết (cá biệt). */
const resolutionTemplate: DocumentTemplate = {
  id: "NQ_CA_BIET",
  code: "NQ",
  name: "Nghị quyết (cá biệt)",
  shortName: "Nghị quyết",
  description: "Mẫu nghị quyết cá biệt theo Mẫu 1.1 Phụ lục III.",
  family: "administrative",
  documentType: "Nghị quyết (cá biệt)",
  legalBasis: "Nghị định 30/2020/NĐ-CP",
  appendix: "Phụ lục III",
  sampleNumber: "Mẫu 1.1",
  version: 1,
  fields: resolutionFields,
  components: [
    ...createCommonComponents(),
    {
      id: "document-title",
      type: "document-title",
      label: "Tên loại văn bản",
      order: 10,
      defaultText: "NGHỊ QUYẾT",
      required: true,
      editable: false,
      layout: { alignment: "center", bold: true },
    },
    {
      id: "document-summary",
      type: "document-subtitle",
      label: "Trích yếu nội dung nghị quyết",
      order: 11,
      fieldId: "documentSummary",
      required: true,
      editable: true,
      layout: { alignment: "center" },
    },
    {
      id: "resolution-heading",
      type: "decision-heading",
      label: "Tiêu đề phần nội dung",
      order: 40,
      defaultText: "QUYẾT NGHỊ:",
      required: true,
      editable: false,
      layout: { alignment: "center", bold: true },
    },
    createStructuredBody("resolution-body", "Nội dung nghị quyết"),
    {
      id: "resolution-content",
      type: "custom-text",
      label: "Nội dung nghị quyết nhập nhanh",
      order: 51,
      fieldId: "resolutionContent",
      editable: true,
    },
  ],
  pageLayout: { ...commonPageLayout },
  enabled: true,
};

/** Mẫu 1.2 - Quyết định (cá biệt) quy định trực tiếp. */
const directDecisionTemplate: DocumentTemplate = {
  id: "QD_QUY_DINH_TRUC_TIEP",
  code: "QD",
  name: "Quyết định (cá biệt) quy định trực tiếp",
  shortName: "Quyết định trực tiếp",
  description: "Mẫu quyết định có nội dung quy định trực tiếp trong quyết định.",
  family: "administrative",
  documentType: "Quyết định (cá biệt)",
  legalBasis: "Nghị định 30/2020/NĐ-CP",
  appendix: "Phụ lục III",
  sampleNumber: "Mẫu 1.2",
  version: 1,
  fields: directDecisionFields,
  components: [
    ...createCommonComponents(),
    {
      id: "document-title",
      type: "document-title",
      label: "Tên loại văn bản",
      order: 10,
      defaultText: "QUYẾT ĐỊNH",
      required: true,
      editable: false,
      layout: { alignment: "center", bold: true },
    },
    {
      id: "document-summary",
      type: "document-subtitle",
      label: "Trích yếu nội dung quyết định",
      order: 11,
      defaultText: "Về việc",
      fieldId: "documentSummary",
      required: true,
      editable: true,
      layout: { alignment: "center" },
    },
    {
      id: "decision-heading",
      type: "decision-heading",
      label: "Tiêu đề phần nội dung",
      order: 40,
      defaultText: "QUYẾT ĐỊNH:",
      required: true,
      editable: false,
      layout: { alignment: "center", bold: true },
    },
    createStructuredBody("decision-body", "Nội dung quyết định"),
    {
      id: "decision-content",
      type: "custom-text",
      label: "Nội dung quyết định nhập nhanh",
      order: 51,
      fieldId: "decisionContent",
      editable: true,
    },
  ],
  pageLayout: { ...commonPageLayout },
  enabled: true,
};

/** Mẫu 1.3 - Văn bản ban hành hoặc phê duyệt kèm theo quyết định. */
const indirectDecisionTemplate: DocumentTemplate = {
  id: "QD_QUY_DINH_GIAN_TIEP",
  code: "QD",
  name: "Quyết định (cá biệt) quy định gián tiếp",
  shortName: "Quyết định gián tiếp",
  description:
    "Mẫu quyết định ban hành hoặc phê duyệt một văn bản khác kèm theo.",
  family: "administrative",
  documentType: "Quyết định (cá biệt)",
  legalBasis: "Nghị định 30/2020/NĐ-CP",
  appendix: "Phụ lục III",
  sampleNumber: "Mẫu 1.3",
  version: 1,
  fields: indirectDecisionFields,
  components: [
    ...createCommonComponents(),
    {
      id: "document-title",
      type: "document-title",
      label: "Tên loại văn bản",
      order: 10,
      defaultText: "QUYẾT ĐỊNH",
      required: true,
      editable: false,
      layout: { alignment: "center", bold: true },
    },
    {
      id: "document-summary",
      type: "document-subtitle",
      label: "Trích yếu nội dung quyết định",
      order: 11,
      defaultText: "Ban hành (Phê duyệt)",
      fieldId: "documentSummary",
      required: true,
      editable: true,
      layout: { alignment: "center" },
    },
    {
      id: "decision-heading",
      type: "decision-heading",
      label: "Tiêu đề phần nội dung",
      order: 40,
      defaultText: "QUYẾT ĐỊNH:",
      required: true,
      editable: false,
      layout: { alignment: "center", bold: true },
    },
    {
      id: "decision-attachment-reference",
      type: "attachment-reference",
      label: "Điều khoản ban hành hoặc phê duyệt văn bản kèm theo",
      order: 50,
      defaultText:
        "Ban hành (Phê duyệt) kèm theo Quyết định này văn bản được nêu tại trích yếu.",
      required: true,
      editable: true,
    },
    createStructuredBody("decision-body", "Các điều khoản của quyết định"),
  ],
  pageLayout: { ...commonPageLayout },
  attachment: {
    enabled: true,
    required: true,
    title: "Văn bản ban hành hoặc phê duyệt kèm theo",
    description:
      "Nội dung văn bản được ban hành hoặc phê duyệt kèm theo Quyết định.",
    components: [
      {
        id: "attachment-organization-header",
        type: "organization-header",
        label: "Tên cơ quan, tổ chức",
        order: 1,
        fieldId: "issuingOrganization",
        editable: true,
      },
      {
        id: "attachment-national-header",
        type: "national-header",
        label: "Quốc hiệu và tiêu ngữ",
        order: 2,
        defaultText:
          "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc",
        editable: false,
        layout: { alignment: "center", bold: true },
      },
      {
        id: "attachment-title",
        type: "document-title",
        label: "Tên loại văn bản kèm theo",
        order: 3,
        fieldId: "attachmentDocumentType",
        required: true,
        editable: true,
      },
      {
        id: "attachment-summary",
        type: "document-subtitle",
        label: "Tên hoặc trích yếu văn bản kèm theo",
        order: 4,
        fieldId: "attachmentDocumentTitle",
        required: true,
        editable: true,
      },
      {
        id: "attachment-reference",
        type: "attachment-reference",
        label: "Thông tin quyết định ban hành kèm theo",
        order: 5,
        required: true,
        defaultText:
          "(Kèm theo Quyết định số ... ngày ... tháng ... năm ... của ...)",
        editable: true,
      },
      createStructuredBody(
        "attachment-body",
        "Nội dung văn bản ban hành kèm theo",
      ),
      {
        id: "attachment-content",
        type: "custom-text",
        label: "Nội dung văn bản kèm theo nhập nhanh",
        order: 51,
        fieldId: "attachmentContent",
        editable: true,
      },
    ],
  },
  enabled: true,
};

/** Danh mục mẫu đang được cung cấp cho chức năng tạo văn bản. */
export const documentTemplates: DocumentTemplate[] = [
  resolutionTemplate,
  directDecisionTemplate,
  indirectDecisionTemplate,
];

/** Lấy mẫu theo mã định danh. */
export function getDocumentTemplate(
  id: DocumentTemplateId,
): DocumentTemplate | undefined {
  return documentTemplates.find((template) => template.id === id);
}

/** Lấy các mẫu đang được kích hoạt. */
export function getEnabledDocumentTemplates(): DocumentTemplate[] {
  return documentTemplates.filter((template) => template.enabled);
}

/** Tìm mẫu theo mã mẫu Phụ lục III. */
export function getDocumentTemplateBySample(
  sampleNumber: string,
): DocumentTemplate | undefined {
  return documentTemplates.find(
    (template) => template.sampleNumber === sampleNumber,
  );
}

/** Kiểm tra mã định danh có thuộc danh mục mẫu hay không. */
export function isDocumentTemplateId(
  value: string,
): value is DocumentTemplateId {
  return documentTemplates.some((template) => template.id === value);
}
