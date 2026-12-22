export type DictionaryEntryType = "common" | "administrative" | "abbreviation" | "exception";

export interface DictionaryEntry {
  /** Từ hoặc cụm từ viết đúng, giữ nguyên cách viết chuẩn. */
  word: string;

  /** Chuỗi chuẩn hóa để tra cứu, không phân biệt chữ hoa/chữ thường. */
  normalized: string;

  /** Phân loại mục từ. */
  type: DictionaryEntryType;

  /** Cho phép sử dụng mục từ khi kiểm tra. */
  enabled: boolean;

  /** Ghi chú hoặc nguồn tham khảo. */
  note?: string;
}

export type SpellingIssueType = "unknown_word" | "possible_typo" | "invalid_abbreviation";

export interface SpellingSuggestion {
  /** Từ đề xuất thay thế. */
  word: string;

  /** Điểm tương đồng, trong khoảng 0 đến 1. */
  score: number;
}

export interface SpellingIssue {
  id: string;

  /** Từ đang bị nghi ngờ sai. */
  originalWord: string;

  /** Vị trí bắt đầu trong đoạn văn, tính từ 0. */
  start: number;

  /** Độ dài chuỗi cần kiểm tra. */
  length: number;

  /** Loại vấn đề. */
  type: SpellingIssueType;

  /** Các từ thay thế được đề xuất. */
  suggestions: SpellingSuggestion[];

  /** Mô tả lý do phát hiện. */
  message: string;
}

export interface SpellCheckResult {
  totalWords: number;
  checkedWords: number;
  issues: SpellingIssue[];
}
