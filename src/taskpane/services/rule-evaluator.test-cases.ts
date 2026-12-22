import { evaluateRule } from "./rule-evaluator";

import type { RuleDefinition } from "../models/rule-definition";

const baseRule: RuleDefinition = {
  id: "TEST-FONT-01",
  name: "Kiểm tra cỡ chữ",
  description: "Kiểm tra cỡ chữ bằng giá trị mong đợi.",
  category: "font",
  severity: "error",
  applicableProfiles: ["administrative"],
  targetElements: ["paragraph"],
  property: "fontSizePt",
  operator: "equals",
  expectedValue: 13,
  source: {
    regulationName: "Quy tắc kiểm thử nội bộ",
  },
  enabled: true,
};

const cases = [
  {
    name: "Giá trị đúng",
    actual: 13,
    expected: "passed",
  },
  {
    name: "Giá trị sai",
    actual: 12,
    expected: "violated",
  },
  {
    name: "Thiếu dữ liệu",
    actual: null,
    expected: "not_evaluated",
  },
];

for (const testCase of cases) {
  const result = evaluateRule(testCase.actual, baseRule);
  const passed = result.status === testCase.expected;

  if (!passed) {
    throw new Error(
      `FAIL: ${testCase.name}. Expected ${testCase.expected}, received ${result.status}`
    );
  }
}
