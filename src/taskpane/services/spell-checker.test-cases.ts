import { COMMON_DICTIONARY } from "../data/spelling/common-dictionary";
import { createDictionaryIndex } from "./dictionary-service";
import { checkSpelling } from "./spell-checker";

const dictionaryIndex = createDictionaryIndex(COMMON_DICTIONARY);

interface SpellCheckTestCase {
  name: string;
  input: string;
  expectedIssues: string[];
}

interface SpellCheckTestResult {
  name: string;
  passed: boolean;
  expected: string[];
  actual: string[];
}

const testCases: SpellCheckTestCase[] = [
  {
    name: "Nhận diện cụm từ có trong từ điển",
    input: "văn bản",
    expectedIssues: [],
  },
  {
    name: "Nhận diện nhiều cụm từ trong câu",
    input: "văn bản công việc",
    expectedIssues: [],
  },
  {
    name: "Không ghép cụm từ qua dấu phẩy",
    input: "văn,bản",
    expectedIssues: ["văn", "bản"],
  },
  {
    name: "Không ghép cụm từ qua dấu gạch ngang",
    input: "văn-bản",
    expectedIssues: ["văn", "bản"],
  },
  {
    name: "Nhận diện từ chưa có trong từ điển",
    input: "xin chào",
    expectedIssues: ["xin", "chào"],
  },
  {
    name: "Bỏ qua chữ viết tắt viết hoa",
    input: "UBND",
    expectedIssues: [],
  },
  {
    name: "Vẫn nhận diện cụm từ khi có dấu câu phía sau",
    input: "văn bản.",
    expectedIssues: [],
  },
];

export function runSpellCheckTests(): SpellCheckTestResult[] {
  return testCases.map((testCase) => {
    const result = checkSpelling(testCase.input, dictionaryIndex);
    const actual = result.issues.map((issue) => issue.originalWord);

    return {
      name: testCase.name,
      passed: JSON.stringify(actual) === JSON.stringify(testCase.expectedIssues),
      expected: testCase.expectedIssues,
      actual,
    };
  });
}

export function getSpellCheckTestSummary(): {
  total: number;
  passed: number;
  failed: number;
  results: SpellCheckTestResult[];
} {
  const results = runSpellCheckTests();
  const passed = results.filter((result) => result.passed).length;

  return {
    total: results.length,
    passed,
    failed: results.length - passed,
    results,
  };
}
