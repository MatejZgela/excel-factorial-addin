import { shapeSpillMatrix, type Orientation } from "../domain/spill";
import {
  InvalidFactorialInputError,
  validateFactorialN,
} from "../domain/validation";
import { runtimeReady } from "../runtime/bootstrap";
import { orientationStore } from "../state/orientationStore";
import {
  computeFactorials,
  type FactorialClient,
} from "../worker/factorialClient";

export interface FactorialRowDeps {
  readonly ready?: Promise<void>;
  readonly compute?: FactorialClient;
  readonly getOrientation?: () => Orientation;
}

function isCustomFunctionsErrorInstance(error: unknown): boolean {
  return (
    typeof CustomFunctions !== "undefined" &&
    error instanceof CustomFunctions.Error
  );
}

function throwAsCustomFunctionError(error: unknown): never {
  if (isCustomFunctionsErrorInstance(error)) {
    throw error;
  }

  if (error instanceof InvalidFactorialInputError) {
    if (typeof CustomFunctions !== "undefined") {
      throw new CustomFunctions.Error(
        CustomFunctions.ErrorCode.invalidNumber,
        error.message,
      );
    }
    throw error;
  }

  const message =
    error instanceof Error && error.message.length > 0
      ? error.message
      : "Unexpected factorial calculation error.";

  if (typeof CustomFunctions !== "undefined") {
    throw new CustomFunctions.Error(
      CustomFunctions.ErrorCode.notAvailable,
      message,
    );
  }

  throw error instanceof Error ? error : new Error(message);
}

export function createFactorialRow(
  deps: FactorialRowDeps = {},
): (n: unknown) => Promise<Array<Array<number | string>>> {
  const ready = deps.ready ?? runtimeReady;
  const compute = deps.compute ?? computeFactorials;
  const getOrientation =
    deps.getOrientation ?? (() => orientationStore.getState().orientation);

  return async (n: unknown): Promise<Array<Array<number | string>>> => {
    try {
      await ready;
      const validN = validateFactorialN(n);
      const values = await compute(validN);
      const orientation = getOrientation();
      return shapeSpillMatrix(values, orientation);
    } catch (error: unknown) {
      return throwAsCustomFunctionError(error);
    }
  };
}

const executeFactorialRow = createFactorialRow();

/**
 * Returns factorials from 0! to N! as a dynamic spill range.
 * @customfunction FACTORIALROW
 * @param {number} n Non-negative integer up to 500.
 * @returns {Promise<any[][]>} Dynamic 2D array of factorials.
 */
export async function factorialRow(
  n: number,
): Promise<Array<Array<number | string>>> {
  return executeFactorialRow(n);
}
