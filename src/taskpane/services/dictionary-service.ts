import type { DictionaryEntry } from "../models/spelling";

/**
 * Chuẩn hóa từ hoặc cụm từ để tra cứu.
 * Không loại bỏ dấu tiếng Việt vì dấu là thành phần quan trọng
 * để phân biệt cách viết đúng và sai.
 */
export function normalizeDictionaryKey(value: string): string {
  return value.normalize("NFC").toLocaleLowerCase("vi-VN").trim().replace(/\s+/g, " ");
}

/**
 * Tạo chỉ mục tra cứu từ danh sách từ điển.
 * Chỉ đưa các mục từ đang được bật vào chỉ mục.
 */
export function createDictionaryIndex(entries: DictionaryEntry[]): Map<string, DictionaryEntry> {
  const index = new Map<string, DictionaryEntry>();

  for (const entry of entries) {
    if (!entry.enabled) {
      continue;
    }

    const key = normalizeDictionaryKey(entry.normalized || entry.word);

    if (!key || index.has(key)) {
      continue;
    }

    index.set(key, entry);
  }

  return index;
}

/**
 * Kiểm tra một từ hoặc cụm từ có trong từ điển hay không.
 */
export function isKnownDictionaryEntry(
  value: string,
  index: Map<string, DictionaryEntry>
): boolean {
  const key = normalizeDictionaryKey(value);

  if (!key) {
    return false;
  }

  return index.has(key);
}

/**
 * Lấy thông tin mục từ trong từ điển.
 */
export function findDictionaryEntry(
  value: string,
  index: Map<string, DictionaryEntry>
): DictionaryEntry | undefined {
  const key = normalizeDictionaryKey(value);

  if (!key) {
    return undefined;
  }

  return index.get(key);
}
