import type { DictionaryEntry, SpellingIssue, SpellCheckResult } from "../models/spelling";
import { normalizeDictionaryKey } from "./dictionary-service";

interface WordToken {
  value: string;
  start: number;
  length: number;
}

const WORD_PATTERN = /[\p{L}\p{M}]+/gu;

/**
 * Tách từ và giữ nguyên vị trí trong văn bản.
 */
function tokenize(text: string): WordToken[] {
  const tokens: WordToken[] = [];

  for (const match of text.matchAll(WORD_PATTERN)) {
    if (match.index === undefined) {
      continue;
    }

    tokens.push({
      value: match[0],
      start: match.index,
      length: match[0].length,
    });
  }

  return tokens;
}

/**
 * Nhận diện chữ viết tắt và từ viết hoa toàn bộ.
 */
function isProtectedToken(value: string): boolean {
  return value.length > 1 && value === value.toLocaleUpperCase("vi-VN");
}

/**
 * Tạo danh sách cụm từ từ chỉ mục từ điển.
 */
function createPhraseIndex(index: Map<string, DictionaryEntry>): Map<number, string[]> {
  const phrases = new Map<number, string[]>();

  for (const key of index.keys()) {
    const words = key.split(" ");

    if (words.length === 0) {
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
 * Lưu ý: Từ chưa có trong từ điển chỉ được đánh dấu
 * là chưa nhận diện, không khẳng định chắc chắn là sai.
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

    // const normalizedWord = normalizeDictionaryKey(token.value);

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
