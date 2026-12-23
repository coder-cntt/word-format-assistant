import type {
  DictionaryEntry,
  SpellingSuggestion,
} from "../models/spelling";

function normalizeWord(value: string): string {
  return value.normalize("NFC").toLocaleLowerCase("vi-VN").trim();
}

function getEditDistance(source: string, target: string): number {
  const rows = source.length + 1;
  const columns = target.length + 1;

  const matrix: number[][] = Array.from(
    { length: rows },
    () => Array<number>(columns).fill(0)
  );

  for (let i = 0; i < rows; i++) {
    matrix[i][0] = i;
  }

  for (let j = 0; j < columns; j++) {
    matrix[0][j] = j;
  }

  for (let i = 1; i < rows; i++) {
    for (let j = 1; j < columns; j++) {
      const cost = source[i - 1] === target[j - 1] ? 0 : 1;

      matrix[i][j] = Math.min(
        matrix[i - 1][j] + 1,
        matrix[i][j - 1] + 1,
        matrix[i - 1][j - 1] + cost
      );
    }
  }

  return matrix[source.length][target.length];
}

export function suggestSpellingCorrections(
  word: string,
  dictionary: DictionaryEntry[],
  limit = 3
): SpellingSuggestion[] {
  const normalizedWord = normalizeWord(word);

  if (!normalizedWord || normalizedWord.includes(" ")) {
    return [];
  }

  const maxDistance =
    normalizedWord.length <= 4 ? 1 : 2;

  return dictionary
    .filter(
      (entry) =>
        entry.enabled &&
        !entry.normalized.includes(" ") &&
        normalizeWord(entry.normalized) !== normalizedWord
    )
    .map((entry) => {
      const distance = getEditDistance(
        normalizedWord,
        normalizeWord(entry.normalized)
      );

      return {
        word: entry.word,
        score: Math.max(
          0,
          1 - distance / Math.max(normalizedWord.length, entry.normalized.length)
        ),
        distance,
      };
    })
    .filter((candidate) => candidate.distance <= maxDistance)
    .sort(
      (a, b) =>
        a.distance - b.distance ||
        b.score - a.score ||
        a.word.localeCompare(b.word, "vi")
    )
    .slice(0, limit)
    .map(({ word: suggestion, score }) => ({
      word: suggestion,
      score: Number(score.toFixed(3)),
    }));
}
