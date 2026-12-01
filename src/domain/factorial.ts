import { validateFactorialN } from "./validation";

export type FactorialValue = number | string;

/**
 * Upper bound (`10^15 - 1`) for returning factorials as JS/Excel `number` values (`0!`..`17!`).
 *
 * Why cut over after `17!` (`355,687,428,096,000`, 15 digits):
 * - Excel stores numbers as IEEE-754 doubles capped at 15 significant digits.
 * - Because `18!`..`20!` end in 3–4 trailing zeros, they have <= 15 significant digits and
 *   would technically store in Excel without digit loss (displaying in scientific notation),
 *   while `19!` exceeds `Number.MAX_SAFE_INTEGER` (`9,007,199,254,740,991`) and `21!`
 *   (`51,090,942,171,709,440,000`, 16 significant digits) is the first factorial whose value
 *   actually truncates in Excel (`4 -> 0` at the 16th significant digit).
 * - Returning exact decimal strings starting at `10^15` (`18!`..`500!`) keeps every returned
 *   `number` inside `Number.MAX_SAFE_INTEGER` and avoids both precision loss and scientific notation.
 */
export const MAX_EXACT_EXCEL_NUMBER = 999_999_999_999_999n;

export function formatFactorialForExcel(value: bigint): FactorialValue {
  return value <= MAX_EXACT_EXCEL_NUMBER ? Number(value) : value.toString();
}

/**
 * Creates an isolated factorial engine backed by a monotonic prefix cache (`0!..max!`).
 * Each `k!` (`k >= 1`) is multiplied and formatted at most once across the engine's lifetime.
 */
export function createFactorialEngine(
  onMultiply?: (step: number) => void,
): (n: unknown) => FactorialValue[] {
  const formattedCache: FactorialValue[] = [1];
  let lastFactorial = 1n;

  return (n: unknown): FactorialValue[] => {
    const target = validateFactorialN(n);

    for (let k = formattedCache.length; k <= target; k += 1) {
      lastFactorial *= BigInt(k);
      onMultiply?.(k);
      formattedCache.push(formatFactorialForExcel(lastFactorial));
    }

    return formattedCache.slice(0, target + 1);
  };
}
