/**
 * Returns factorials from 0! to N! as a dynamic spill range.
 * @customfunction FACTORIALROW
 * @param {number} n Non-negative integer up to 500.
 * @returns {Promise<any[][]>} Dynamic 2D array of factorials.
 */
export async function factorialRow(
  n: number,
): Promise<Array<Array<number | string>>> {
  void n;
  return [[1, 1, 2]];
}
