import type { Orientation } from "../domain/spill";
import {
  orientationStore,
  type OrientationStore,
} from "../state/orientationStore";
import { persistOrientation } from "./orientationStorage";

export type WorkbookCalculationType = Excel.CalculationType | "FullRebuild";

export interface ExcelApplicationLike {
  calculate(calculationType: WorkbookCalculationType): void;
}

export interface ExcelRequestContextLike {
  readonly workbook: {
    readonly application: ExcelApplicationLike;
  };
  sync(): Promise<unknown>;
}

export interface ExcelRunOptionsLike {
  readonly delayForCellEdit?: boolean;
}

export interface ExcelHostLike {
  readonly CalculationType?: {
    readonly fullRebuild: WorkbookCalculationType;
  };
  run<T>(
    options: ExcelRunOptionsLike,
    batch: (context: ExcelRequestContextLike) => Promise<T>,
  ): Promise<T>;
}

export interface OrientationControllerDeps {
  readonly store?: OrientationStore;
  readonly persist?: (orientation: Orientation) => Promise<void>;
  readonly recalculate?: () => Promise<void>;
}

export interface OrientationController {
  readonly selectOrientation: (nextOrientation: Orientation) => Promise<void>;
  readonly retry: () => Promise<void>;
}

function defaultGetExcelHost(): ExcelHostLike | undefined {
  if (typeof Excel === "undefined" || typeof Excel.run !== "function") {
    return undefined;
  }

  return {
    CalculationType: {
      fullRebuild: Excel.CalculationType?.fullRebuild ?? "FullRebuild",
    },
    run<T>(
      options: ExcelRunOptionsLike,
      batch: (context: ExcelRequestContextLike) => Promise<T>,
    ): Promise<T> {
      const runOptions: Excel.RunOptions =
        options.delayForCellEdit !== undefined
          ? { delayForCellEdit: options.delayForCellEdit }
          : {};

      return Excel.run(runOptions, (context) =>
        batch({
          workbook: {
            application: {
              calculate(calculationType: WorkbookCalculationType): void {
                if (
                  typeof Excel.CalculationType !== "undefined" &&
                  calculationType === Excel.CalculationType.fullRebuild
                ) {
                  context.workbook.application.calculate(
                    Excel.CalculationType.fullRebuild,
                  );
                  return;
                }
                if (calculationType === "FullRebuild") {
                  context.workbook.application.calculate("FullRebuild");
                  return;
                }
                context.workbook.application.calculate(calculationType);
              },
            },
          },
          sync: () => context.sync(),
        }),
      );
    },
  };
}

function invokeAsync(fn: () => Promise<void>): Promise<void> {
  try {
    return Promise.resolve(fn());
  } catch (error: unknown) {
    return Promise.reject(error);
  }
}

function formatErrorMessage(reason: unknown): string {
  if (reason instanceof Error && reason.message.length > 0) {
    return reason.message;
  }
  if (typeof reason === "string" && reason.length > 0) {
    return reason;
  }
  return "Unknown error.";
}

/**
 * Forces Excel to recalculate non-volatile custom functions across the workbook.
 *
 * Why `fullRebuild` + `delayForCellEdit: true`:
 * `CalculationType.full` skips clean non-volatile custom functions, so `fullRebuild`
 * is required to re-evaluate existing `=TESTVELIXO.FACTORIALROW(N)` cells on orientation
 * change. `delayForCellEdit: true` queues recalculation cleanly instead of failing with
 * `InvalidOperationInCellEditMode` when the user clicks the Task Pane mid-cell edit.
 */
export async function recalculateWorkbook(
  getExcelHost: () => ExcelHostLike | null | undefined = defaultGetExcelHost,
): Promise<void> {
  let excelHost: ExcelHostLike | null | undefined;
  try {
    excelHost = getExcelHost();
  } catch (error: unknown) {
    throw new Error(
      `Excel workbook runtime is unavailable: ${formatErrorMessage(error)}`,
    );
  }

  if (!excelHost) {
    throw new Error("Excel workbook runtime is unavailable.");
  }

  const fullRebuild = excelHost.CalculationType?.fullRebuild ?? "FullRebuild";

  await excelHost.run({ delayForCellEdit: true }, async (context) => {
    context.workbook.application.calculate(fullRebuild);
    await context.sync();
  });
}

export function createOrientationController(
  deps: OrientationControllerDeps = {},
): OrientationController {
  const store = deps.store ?? orientationStore;
  const persist = deps.persist ?? persistOrientation;
  const recalculate = deps.recalculate ?? (() => recalculateWorkbook());

  let activeOperationId = 0;

  async function runSync(targetOrientation: Orientation): Promise<void> {
    activeOperationId += 1;
    const operationId = activeOperationId;

    store.getState().beginOrientationSync(targetOrientation);

    const [persistResult, recalculateResult] = await Promise.allSettled([
      invokeAsync(() => persist(targetOrientation)),
      invokeAsync(() => recalculate()),
    ]);

    if (operationId !== activeOperationId) {
      return;
    }

    const errors: string[] = [];
    if (persistResult.status === "rejected") {
      errors.push(
        `Failed to save orientation: ${formatErrorMessage(persistResult.reason)}`,
      );
    }
    if (recalculateResult.status === "rejected") {
      errors.push(
        `Failed to recalculate workbook: ${formatErrorMessage(recalculateResult.reason)}`,
      );
    }

    store
      .getState()
      .finishOrientationSync(errors.length > 0 ? errors.join(" ") : null);
  }

  return {
    async selectOrientation(nextOrientation: Orientation): Promise<void> {
      const current = store.getState();
      if (nextOrientation === current.orientation && current.error === null) {
        return;
      }
      await runSync(nextOrientation);
    },

    async retry(): Promise<void> {
      await runSync(store.getState().orientation);
    },
  };
}

export const orientationController: OrientationController =
  createOrientationController();
