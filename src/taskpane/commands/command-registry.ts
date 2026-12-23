export type CommandGroup =
  "Văn bản" | "Kiểm tra" | "Hiệu chỉnh" | "Trình bày" | "Cấu trúc" | "Thư viện";

export interface CommandDefinition {
  id: string;
  group: CommandGroup;
  label: string;
  description: string;
  implemented: boolean;
}

export const commandGroups: CommandGroup[] = [
  "Văn bản",
  "Kiểm tra",
  "Hiệu chỉnh",
  "Trình bày",
  "Cấu trúc",
  "Thư viện",
];

export const commands: CommandDefinition[] = [
  // Văn bản
  {
    id: "VB01",
    group: "Văn bản",
    label: "Tạo văn bản mới",
    description: "Tạo văn bản theo mẫu và bộ quy chuẩn.",
    implemented: false,
  },
  {
    id: "VB02",
    group: "Văn bản",
    label: "Chọn loại văn bản",
    description: "Chọn văn bản hành chính, Đảng hoặc quân đội.",
    implemented: false,
  },
  {
    id: "VB03",
    group: "Văn bản",
    label: "Chọn bộ quy chuẩn",
    description: "Chọn bộ quy tắc áp dụng cho văn bản.",
    implemented: false,
  },
  {
    id: "VB04",
    group: "Văn bản",
    label: "Thông tin cơ quan",
    description: "Thiết lập thông tin cơ quan ban hành.",
    implemented: false,
  },
  {
    id: "VB05",
    group: "Văn bản",
    label: "Thông tin người ký",
    description: "Thiết lập chức danh và thông tin người ký.",
    implemented: false,
  },
  {
    id: "VB06",
    group: "Văn bản",
    label: "Hồ sơ văn bản",
    description: "Quản lý thông tin hồ sơ văn bản.",
    implemented: false,
  },

  // Kiểm tra
  {
    id: "KT01",
    group: "Kiểm tra",
    label: "Kiểm tra toàn văn bản",
    description: "Kiểm tra toàn bộ nội dung và định dạng.",
    implemented: false,
  },
  {
    id: "KT02",
    group: "Kiểm tra",
    label: "Kiểm tra trang hiện tại",
    description: "Kiểm tra trang đang làm việc.",
    implemented: false,
  },
  {
    id: "KT03",
    group: "Kiểm tra",
    label: "Kiểm tra vùng chọn",
    description: "Kiểm tra phần nội dung được chọn.",
    implemented: false,
  },
  {
    id: "KT04",
    group: "Kiểm tra",
    label: "Kiểm tra thể thức",
    description: "Kiểm tra các thành phần thể thức văn bản.",
    implemented: false,
  },
  {
    id: "KT05",
    group: "Kiểm tra",
    label: "Kiểm tra định dạng",
    description: "Kiểm tra phông chữ, cỡ chữ, căn lề và đoạn.",
    implemented: false,
  },
  {
    id: "KT06",
    group: "Kiểm tra",
    label: "Kiểm tra cấu trúc",
    description: "Kiểm tra bố cục và cấu trúc văn bản.",
    implemented: false,
  },
  {
    id: "KT07",
    group: "Kiểm tra",
    label: "Kiểm tra viết hoa",
    description: "Kiểm tra quy tắc viết hoa.",
    implemented: false,
  },
  {
    id: "KT08",
    group: "Kiểm tra",
    label: "Báo cáo lỗi",
    description: "Tổng hợp các lỗi phát hiện được.",
    implemented: false,
  },
  {
    id: "KT09",
    group: "Kiểm tra",
    label: "Kiểm tra chính tả (AI)",
    description: "Phát hiện lỗi chính tả và đề xuất cách viết đúng bằng AI.",
    implemented: false,
  },
  // Hiệu chỉnh
  {
    id: "HC01",
    group: "Hiệu chỉnh",
    label: "Sửa lỗi đang chọn",
    description: "Đề xuất sửa lỗi tại vị trí đang chọn.",
    implemented: false,
  },
  {
    id: "HC02",
    group: "Hiệu chỉnh",
    label: "Sửa theo nhóm",
    description: "Đề xuất sửa các lỗi cùng nhóm.",
    implemented: false,
  },
  {
    id: "HC03",
    group: "Hiệu chỉnh",
    label: "Sửa toàn bộ lỗi đã duyệt",
    description: "Áp dụng các thay đổi đã được người dùng duyệt.",
    implemented: false,
  },
  {
    id: "HC04",
    group: "Hiệu chỉnh",
    label: "Xem trước thay đổi",
    description: "Xem nội dung trước khi áp dụng.",
    implemented: false,
  },
  {
    id: "HC05",
    group: "Hiệu chỉnh",
    label: "Hoàn tác",
    description: "Hoàn tác thay đổi đã thực hiện.",
    implemented: false,
  },
  {
    id: "HC06",
    group: "Hiệu chỉnh",
    label: "Lịch sử hiệu chỉnh",
    description: "Xem lịch sử các lần hiệu chỉnh.",
    implemented: false,
  },

  // Trình bày
  {
    id: "TB01",
    group: "Trình bày",
    label: "Khổ giấy",
    description: "Thiết lập khổ giấy.",
    implemented: false,
  },
  {
    id: "TB02",
    group: "Trình bày",
    label: "Căn lề trang",
    description: "Thiết lập lề trên, dưới, trái và phải.",
    implemented: false,
  },
  {
    id: "TB03",
    group: "Trình bày",
    label: "Phông chữ",
    description: "Thiết lập phông chữ.",
    implemented: false,
  },
  {
    id: "TB04",
    group: "Trình bày",
    label: "Cỡ chữ",
    description: "Thiết lập cỡ chữ.",
    implemented: false,
  },
  {
    id: "TB05",
    group: "Trình bày",
    label: "Định dạng đoạn",
    description: "Thiết lập căn đoạn, thụt đầu dòng và giãn cách.",
    implemented: false,
  },
  {
    id: "TB06",
    group: "Trình bày",
    label: "Header/Footer",
    description: "Thiết lập đầu trang và chân trang.",
    implemented: false,
  },
  {
    id: "TB07",
    group: "Trình bày",
    label: "Định dạng bảng",
    description: "Thiết lập định dạng bảng.",
    implemented: false,
  },

  // Cấu trúc
  {
    id: "CT01",
    group: "Cấu trúc",
    label: "Đánh số đa cấp",
    description: "Thiết lập hệ thống đánh số đa cấp.",
    implemented: false,
  },
  {
    id: "CT02",
    group: "Cấu trúc",
    label: "Đánh số phần/chương/mục",
    description: "Quản lý số thứ tự phần, chương và mục.",
    implemented: false,
  },
  {
    id: "CT03",
    group: "Cấu trúc",
    label: "Đánh số điều/khoản/điểm",
    description: "Quản lý số thứ tự điều, khoản và điểm.",
    implemented: false,
  },
  {
    id: "CT04",
    group: "Cấu trúc",
    label: "Tạo mục lục",
    description: "Tạo mục lục tự động.",
    implemented: false,
  },
  {
    id: "CT05",
    group: "Cấu trúc",
    label: "Quản lý phụ lục",
    description: "Quản lý các phụ lục văn bản.",
    implemented: false,
  },

  // Thư viện
  {
    id: "TV01",
    group: "Thư viện",
    label: "Thư viện mẫu",
    description: "Tra cứu và sử dụng mẫu văn bản.",
    implemented: false,
  },
  {
    id: "TV02",
    group: "Thư viện",
    label: "Thư viện thành phần",
    description: "Tra cứu các thành phần văn bản.",
    implemented: false,
  },
  {
    id: "TV03",
    group: "Thư viện",
    label: "Tra cứu quy định",
    description: "Tra cứu căn cứ và quy định áp dụng.",
    implemented: false,
  },
  {
    id: "TV04",
    group: "Thư viện",
    label: "Quản lý bộ quy tắc",
    description: "Quản lý các bộ quy tắc kiểm tra.",
    implemented: false,
  },
];

export function getCommand(id: string | null): CommandDefinition | undefined {
  if (!id) return undefined;
  return commands.find((command) => command.id === id);
}
