import type { DictionaryEntry, SpellingIssue, SpellCheckResult } from "../models/spelling";
import { normalizeDictionaryKey } from "./dictionary-service";

interface WordToken {
  value: string;
  start: number;
  length: number;
  separatorBefore: string;
}

const WORD_PATTERN = /[\p{L}\p{M}]+/gu;

/**
 * Tách từ và lưu lại ký tự phân cách giữa các từ.
 */
function tokenize(text: string): WordToken[] {
  const tokens: WordToken[] = [];
  let previousEnd = 0;

  for (const match of text.matchAll(WORD_PATTERN)) {
    if (match.index === undefined) {
      continue;
    }

    tokens.push({
      value: match[0],
      start: match.index,
      length: match[0].length,
      separatorBefore: text.slice(previousEnd, match.index),
    });

    previousEnd = match.index + match[0].length;
  }

  return tokens;
}

/**
 * Chỉ cho phép ghép cụm từ qua khoảng trắng.
 */
function canJoinTokens(token: WordToken): boolean {
  return /^\s+$/u.test(token.separatorBefore);
}

/**
 * Bỏ qua chữ viết tắt hoặc từ viết hoa toàn bộ.
 */
function isProtectedToken(value: string): boolean {
  return value.length > 1 && value === value.toLocaleUpperCase("vi-VN");
}

/**
 * Tạo chỉ mục cụm từ theo số lượng từ.
 */
function createPhraseIndex(index: Map<string, DictionaryEntry>): Map<number, string[]> {
  const phrases = new Map<number, string[]>();

  for (const key of index.keys()) {
    const words = key.split(" ");

    if (words.length <= 1) {
      continue;
    }

    const current = phrases.get(words.length) ?? [];
    current.push(key);
    phrases.set(words.length, current);
  }

  return phrases;
}

/**
 * Kiểm tra chính tả sơ bộ.
 *
 * Từ chưa có trong từ điển chỉ được đánh dấu là chưa nhận diện.
 * Không tự động kết luận đó là lỗi chính tả.
 */
export function checkSpelling(
  text: string,
  dictionaryIndex: Map<string, DictionaryEntry>
): SpellCheckResult {
  const tokens = tokenize(text);
  const phraseIndex = createPhraseIndex(dictionaryIndex);

  const phraseLengths = Array.from(phraseIndex.keys()).sort((a, b) => b - a);

  const issues: SpellingIssue[] = [];
  let checkedWords = 0;
  let position = 0;

  while (position < tokens.length) {
    const token = tokens[position];

    if (isProtectedToken(token.value)) {
      position += 1;
      continue;
    }

    let matchedLength = 0;

    for (const phraseLength of phraseLengths) {
      if (position + phraseLength > tokens.length) {
        continue;
      }

      const phraseTokens = tokens.slice(position, position + phraseLength);

      const hasValidSeparators = phraseTokens.slice(1).every(canJoinTokens);

      if (!hasValidSeparators) {
        continue;
      }

      const phrase = normalizeDictionaryKey(phraseTokens.map((item) => item.value).join(" "));

      if (dictionaryIndex.has(phrase)) {
        matchedLength = phraseLength;
        break;
      }
    }

    if (matchedLength > 0) {
      checkedWords += matchedLength;
      position += matchedLength;
      continue;
    }

    checkedWords += 1;

    issues.push({
      id: `spelling-${token.start}-${token.length}`,
      originalWord: token.value,
      start: token.start,
      length: token.length,
      type: "unknown_word",
      suggestions: [],
      message: `Từ "${token.value}" chưa có trong từ điển.`,
    });

    position += 1;
  }

  return {
    totalWords: tokens.length,
    checkedWords,
    issues,
  };
}
