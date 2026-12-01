import { describe, expect, it } from "vitest";
import {
  MAX_EXACT_EXCEL_NUMBER,
  createFactorialEngine,
  formatFactorialForExcel,
} from "./factorial";
import { shapeSpillMatrix } from "./spill";
import {
  InvalidFactorialInputError,
  MAX_FACTORIAL_N,
  MIN_FACTORIAL_N,
  validateFactorialN,
} from "./validation";

describe("validateFactorialN", () => {
  it("accepts boundary integers and normalizes -0 to +0", () => {
    expect(validateFactorialN(MIN_FACTORIAL_N)).toBe(0);
    expect(validateFactorialN(MAX_FACTORIAL_N)).toBe(500);
    expect(validateFactorialN(17)).toBe(17);

    const normalizedZero = validateFactorialN(-0);
    expect(Object.is(normalizedZero, 0)).toBe(true);
    expect(Object.is(normalizedZero, -0)).toBe(false);
  });

  it.each([
    -1,
    -500,
    1.5,
    -0.1,
    499.9999999999999,
    Number.NaN,
    Number.POSITIVE_INFINITY,
    Number.NEGATIVE_INFINITY,
    501,
    Number.MAX_SAFE_INTEGER,
    Number.MIN_SAFE_INTEGER,
  ])("rejects invalid numeric input %s with InvalidFactorialInputError", (invalid) => {
    expect(() => validateFactorialN(invalid)).toThrow(InvalidFactorialInputError);
  });

  it.each<unknown>([
    "5",
    "",
    null,
    undefined,
    true,
    false,
    10n,
    {},
    [5],
    Symbol("invalid"),
    Object.create(null),
  ])("rejects non-number runtime input (%o) with InvalidFactorialInputError", (invalid) => {
    try {
      validateFactorialN(invalid);
      expect.unreachable("Expected InvalidFactorialInputError to be thrown");
    } catch (error) {
      expect(error).toBeInstanceOf(InvalidFactorialInputError);
      if (error instanceof InvalidFactorialInputError) {
        expect(error.name).toBe("InvalidFactorialInputError");
        expect(Object.is(error.input, invalid)).toBe(true);
      }
    }
  });
});

describe("formatFactorialForExcel", () => {
  it("cuts over from number to string strictly above 10^15 - 1", () => {
    expect(MAX_EXACT_EXCEL_NUMBER).toBe(10n ** 15n - 1n);

    const maxNumber = formatFactorialForExcel(999_999_999_999_999n);
    expect(typeof maxNumber).toBe("number");
    expect(maxNumber).toBe(999_999_999_999_999);

    const minString = formatFactorialForExcel(1_000_000_000_000_000n);
    expect(typeof minString).toBe("string");
    expect(minString).toBe("1000000000000000");
  });
});

describe("createFactorialEngine", () => {
  it("produces exact sequences for N = 0, -0, 1, and 5", () => {
    const getFactorials = createFactorialEngine();

    expect(getFactorials(0)).toEqual([1]);

    const minusZeroResult = getFactorials(-0);
    expect(minusZeroResult).toEqual([1]);
    expect(Object.is(minusZeroResult[0], 1)).toBe(true);

    expect(getFactorials(1)).toEqual([1, 1]);
    expect(getFactorials(5)).toEqual([1, 1, 2, 6, 24, 120]);
  });

  it("enforces exact values and number/string types across N = 17..21", () => {
    const getFactorials = createFactorialEngine();

    const r17 = getFactorials(17);
    expect(r17).toHaveLength(18);
    expect(typeof r17[17]).toBe("number");
    expect(r17[17]).toBe(355687428096000);

    const r18 = getFactorials(18);
    expect(r18).toHaveLength(19);
    expect(typeof r18[17]).toBe("number");
    expect(r18[17]).toBe(355687428096000);
    expect(typeof r18[18]).toBe("string");
    expect(r18[18]).toBe("6402373705728000");

    const r19 = getFactorials(19);
    expect(r19).toHaveLength(20);
    expect(r19[19]).toBe("121645100408832000");

    const r20 = getFactorials(20);
    expect(r20).toHaveLength(21);
    expect(r20[20]).toBe("2432902008176640000");

    const r21 = getFactorials(21);
    expect(r21).toHaveLength(22);
    expect(r21[21]).toBe("51090942171709440000");
  });

  it("computes 500! accurately with exact types, length, prefix, and 124 trailing zeros", () => {
    const getFactorials = createFactorialEngine();
    const r500 = getFactorials(500);

    expect(r500).toHaveLength(501);

    for (let k = 0; k <= 17; k += 1) {
      expect(typeof r500[k]).toBe("number");
    }
    for (let k = 18; k <= 500; k += 1) {
      expect(typeof r500[k]).toBe("string");
    }

    const f500 = r500[500];
    expect(typeof f500).toBe("string");
    if (typeof f500 !== "string") {
      throw new Error("Expected 500! to be formatted as string");
    }

    expect(f500).toHaveLength(1135);
    expect(f500.startsWith("12201368259911100687")).toBe(true);
    expect(f500.endsWith("0".repeat(124))).toBe(true);
    expect(f500.endsWith("0".repeat(125))).toBe(false);
  });

  it("performs an exact total of 15 multiplications across N = 10, 6, then 15", () => {
    const multipliedSteps: number[] = [];
    const getFactorials = createFactorialEngine((step) => {
      multipliedSteps.push(step);
    });

    expect(getFactorials(0)).toEqual([1]);
    expect(multipliedSteps).toEqual([]);

    const r10 = getFactorials(10);
    expect(r10[10]).toBe(3628800);
    expect(multipliedSteps).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);

    const r6 = getFactorials(6);
    expect(r6).toEqual([1, 1, 2, 6, 24, 120, 720]);
    expect(multipliedSteps).toHaveLength(10);

    const r15 = getFactorials(15);
    expect(r15[15]).toBe(1307674368000);
    expect(multipliedSteps).toHaveLength(15);
    expect(multipliedSteps).toEqual([
      1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15,
    ]);
  });

  it("leaves cache and multiplication count untouched when invalid inputs are rejected", () => {
    let multiplications = 0;
    const getFactorials = createFactorialEngine(() => {
      multiplications += 1;
    });

    getFactorials(4);
    expect(multiplications).toBe(4);

    expect(() => getFactorials(-1)).toThrow(InvalidFactorialInputError);
    expect(() => getFactorials(501)).toThrow(InvalidFactorialInputError);
    expect(() => getFactorials(1.5)).toThrow(InvalidFactorialInputError);
    expect(multiplications).toBe(4);

    expect(getFactorials(5)).toEqual([1, 1, 2, 6, 24, 120]);
    expect(multiplications).toBe(5);
  });

  it("returns defensive copies so caller mutation cannot corrupt internal cache", () => {
    const getFactorials = createFactorialEngine();
    const first = getFactorials(5);

    first[0] = -999;
    first.push("mutated");
    first.length = 0;

    expect(getFactorials(5)).toEqual([1, 1, 2, 6, 24, 120]);
    expect(getFactorials(6)).toEqual([1, 1, 2, 6, 24, 120, 720]);
  });
});

describe("shapeSpillMatrix", () => {
  it("shapes N = 0 into a 1 x 1 matrix for both orientations", () => {
    expect(shapeSpillMatrix([1], "row")).toEqual([[1]]);
    expect(shapeSpillMatrix([1], "column")).toEqual([[1]]);
  });

  it("shapes N + 1 values into 1 x (N + 1) for row and (N + 1) x 1 for column", () => {
    const getFactorials = createFactorialEngine();
    const values = getFactorials(5);

    const rowMatrix = shapeSpillMatrix(values, "row");
    expect(rowMatrix).toHaveLength(1);
    expect(rowMatrix[0]).toHaveLength(6);
    expect(rowMatrix).toEqual([[1, 1, 2, 6, 24, 120]]);

    const colMatrix = shapeSpillMatrix(values, "column");
    expect(colMatrix).toHaveLength(6);
    for (const row of colMatrix) {
      expect(row).toHaveLength(1);
    }
    expect(colMatrix).toEqual([[1], [1], [2], [6], [24], [120]]);
  });

  it("does not alias the source slice in either orientation", () => {
    const source = [1, 1, 2, 6];

    const rowMatrix = shapeSpillMatrix(source, "row");
    if (rowMatrix[0]) {
      rowMatrix[0][0] = 999;
      rowMatrix[0].push(42);
    }

    const colMatrix = shapeSpillMatrix(source, "column");
    if (colMatrix[0]) {
      colMatrix[0][0] = -1;
    }
    colMatrix.push([100]);

    expect(source).toEqual([1, 1, 2, 6]);
  });
});
