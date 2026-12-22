import type { RuleDefinition } from "../models/rule-definition";

export type EvaluationStatus = "passed" | "violated" | "not_evaluated";

export interface RuleEvaluationResult {
  ruleId: string;
  status: EvaluationStatus;
  actualValue: unknown;
  expectedValue: unknown;
  message: string;
}

function isComparableNumber(value: unknown): value is number {
  return typeof value === "number" && Number.isFinite(value);
}

function evaluateOperator(actualValue: unknown, rule: RuleDefinition): boolean | null {
  const expected = rule.expectedValue;

  switch (rule.operator) {
    case "equals":
      return actualValue === expected;

    case "notEquals":
      return actualValue !== expected;

    case "greaterThan":
      if (!isComparableNumber(actualValue) || !isComparableNumber(expected)) {
        return null;
      }
      return actualValue > expected;

    case "lessThan":
      if (!isComparableNumber(actualValue) || !isComparableNumber(expected)) {
        return null;
      }
      return actualValue < expected;

    case "between": {
      if (
        !isComparableNumber(actualValue) ||
        !Array.isArray(expected) ||
        expected.length !== 2 ||
        !isComparableNumber(expected[0]) ||
        !isComparableNumber(expected[1])
      ) {
        return null;
      }

      const [min, max] = expected;

      if (min > max) {
        return null;
      }

      return actualValue >= min && actualValue <= max;
    }

    case "contains":
      if (typeof actualValue === "string" && typeof expected === "string") {
        return actualValue.includes(expected);
      }

      if (Array.isArray(actualValue)) {
        return actualValue.includes(expected);
      }

      return null;

    case "matches":
      if (typeof actualValue !== "string" || typeof expected !== "string") {
        return null;
      }

      try {
        return new RegExp(expected).test(actualValue);
      } catch {
        return null;
      }

    default:
      return null;
  }
}

export function evaluateRule(actualValue: unknown, rule: RuleDefinition): RuleEvaluationResult {
  if (!rule.enabled) {
    return {
      ruleId: rule.id,
      status: "not_evaluated",
      actualValue,
      expectedValue: rule.expectedValue,
      message: "Quy tắc đang bị vô hiệu hóa.",
    };
  }

  if (actualValue === null || actualValue === undefined) {
    return {
      ruleId: rule.id,
      status: "not_evaluated",
      actualValue,
      expectedValue: rule.expectedValue,
      message: "Không có dữ liệu để đối chiếu.",
    };
  }

  const result = evaluateOperator(actualValue, rule);

  if (result === null) {
    return {
      ruleId: rule.id,
      status: "not_evaluated",
      actualValue,
      expectedValue: rule.expectedValue,
      message: "Không đủ dữ liệu hoặc kiểu dữ liệu không được hỗ trợ.",
    };
  }

  return {
    ruleId: rule.id,
    status: result ? "passed" : "violated",
    actualValue,
    expectedValue: rule.expectedValue,
    message: result ? "Giá trị phù hợp với quy tắc." : "Giá trị không phù hợp với quy tắc.",
  };
}
