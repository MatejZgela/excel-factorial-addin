import type { FactorialValue } from "./factorial";

export type Orientation = "row" | "column";

/**
 * Shapes `[0!, ..., N!]` (`N + 1` values) into a rectangular 2D dynamic spill matrix:
 * - `"row"`: `1 x (N + 1)` horizontal matrix
 * - `"column"`: `(N + 1) x 1` vertical matrix
 */
export function shapeSpillMatrix(
  values: readonly FactorialValue[],
  orientation: Orientation,
): Array<Array<FactorialValue>> {
  if (orientation === "row") {
    return [[...values]];
  }

  return values.map((value) => [value]);
}
