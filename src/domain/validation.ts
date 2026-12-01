export const MIN_FACTORIAL_N = 0;
export const MAX_FACTORIAL_N = 500;

function describeInput(input: unknown): string {
  if (typeof input === "string") {
    return JSON.stringify(input);
  }
  if (typeof input === "bigint") {
    return `${input.toString()}n`;
  }
  if (typeof input === "object" && input !== null) {
    return "object";
  }
  return Object.is(input, -0) ? "-0" : String(input);
}

export class InvalidFactorialInputError extends Error {
  public readonly input: unknown;

  public constructor(input: unknown) {
    super(
      `Expected an integer N in [${MIN_FACTORIAL_N}, ${MAX_FACTORIAL_N}], received ${describeInput(input)}.`,
    );
    this.name = "InvalidFactorialInputError";
    this.input = input;
    Object.setPrototypeOf(this, new.target.prototype);
  }
}

export function validateFactorialN(n: unknown): number {
  if (
    typeof n !== "number" ||
    !Number.isInteger(n) ||
    n < MIN_FACTORIAL_N ||
    n > MAX_FACTORIAL_N
  ) {
    throw new InvalidFactorialInputError(n);
  }

  // Normalize IEEE-754 negative zero (-0) to canonical +0.
  return n === 0 ? 0 : n;
}
