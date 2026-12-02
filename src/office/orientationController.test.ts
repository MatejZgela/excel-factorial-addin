import { afterEach, describe, expect, it } from "vitest";
import type { Orientation } from "../domain/spill";
import { createOrientationStore } from "../state/orientationStore";
import {
  type ExcelHostLike,
  type ExcelRequestContextLike,
  type ExcelRunOptionsLike,
  createOrientationController,
  recalculateWorkbook,
} from "./orientationController";

function createDeferred(): {
  readonly promise: Promise<void>;
  readonly resolve: () => void;
  readonly reject: (reason: unknown) => void;
} {
  let resolveFn = (): void => { };
  let rejectFn = (_reason: unknown): void => { };
  const promise = new Promise<void>((resolve, reject) => {
    resolveFn = resolve;
    rejectFn = reject;
  });
  return { promise, resolve: resolveFn, reject: rejectFn };
}

describe("orientationController & recalculateWorkbook", () => {
  afterEach(() => {
    Reflect.deleteProperty(globalThis, "Excel");
  });

  it("updates Zustand optimistically, persists orientation, and triggers recalculation", async () => {
    const store = createOrientationStore("row");
    const persisted: Orientation[] = [];
    const persistDeferred = createDeferred();
    const recalcDeferred = createDeferred();
    let recalcCalls = 0;

    const controller = createOrientationController({
      store,
      persist: async (orientation) => {
        persisted.push(orientation);
        await persistDeferred.promise;
      },
      recalculate: async () => {
        recalcCalls += 1;
        await recalcDeferred.promise;
      },
    });

    const selectPromise = controller.selectOrientation("column");

    expect(store.getState().orientation).toBe("column");
    expect(store.getState().isRecalculating).toBe(true);
    expect(store.getState().error).toBeNull();
    expect(persisted).toEqual(["column"]);
    expect(recalcCalls).toBe(1);

    persistDeferred.resolve();
    await Promise.resolve();
    expect(store.getState().isRecalculating).toBe(true);

    recalcDeferred.resolve();
    await selectPromise;

    expect(store.getState().orientation).toBe("column");
    expect(store.getState().isRecalculating).toBe(false);
    expect(store.getState().error).toBeNull();
  });

  it("no-ops when selecting the already active orientation with no prior error", async () => {
    const store = createOrientationStore("row");
    let persistCalls = 0;
    let recalcCalls = 0;

    const controller = createOrientationController({
      store,
      persist: async () => {
        persistCalls += 1;
      },
      recalculate: async () => {
        recalcCalls += 1;
      },
    });

    await controller.selectOrientation("row");

    expect(persistCalls).toBe(0);
    expect(recalcCalls).toBe(0);
    expect(store.getState().isRecalculating).toBe(false);
    expect(store.getState().error).toBeNull();
  });

  it("invokes Excel.run({ delayForCellEdit: true }) with Excel.CalculationType.fullRebuild before context.sync()", async () => {
    const events: string[] = [];
    let capturedOptions: ExcelRunOptionsLike | undefined;

    const fakeExcelGlobal = {
      CalculationType: {
        recalculate: "Recalculate",
        full: "Full",
        fullRebuild: "FullRebuild",
      },
      run: async <T>(
        options: ExcelRunOptionsLike,
        batch: (context: ExcelRequestContextLike) => Promise<T>,
      ): Promise<T> => {
        capturedOptions = options;
        return batch({
          workbook: {
            application: {
              calculate(calculationType): void {
                events.push(`calculate:${String(calculationType)}`);
              },
            },
          },
          sync: async () => {
            events.push("sync");
          },
        });
      },
    };

    Reflect.set(globalThis, "Excel", fakeExcelGlobal);

    await recalculateWorkbook();

    expect(capturedOptions).toEqual({ delayForCellEdit: true });
    expect(events).toEqual(["calculate:FullRebuild", "sync"]);

    const hostEvents: string[] = [];
    const customHost: ExcelHostLike = {
      CalculationType: { fullRebuild: "FullRebuild" },
      async run(options, batch) {
        hostEvents.push(`delay:${String(options.delayForCellEdit)}`);
        return batch({
          workbook: {
            application: {
              calculate(calculationType): void {
                hostEvents.push(`calculate:${String(calculationType)}`);
              },
            },
          },
          sync: async () => {
            hostEvents.push("sync");
          },
        });
      },
    };

    await recalculateWorkbook(() => customHost);
    expect(hostEvents).toEqual([
      "delay:true",
      "calculate:FullRebuild",
      "sync",
    ]);
  });

  it("throws explicitly when the Excel workbook runtime is unavailable", async () => {
    await expect(recalculateWorkbook(() => undefined)).rejects.toThrow(
      "Excel workbook runtime is unavailable.",
    );
  });

  it("still recalculates and surfaces persistence errors when persist rejects", async () => {
    const store = createOrientationStore("row");
    let recalcCalls = 0;

    const controller = createOrientationController({
      store,
      persist: async () => {
        throw new Error("Workbook is read-only.");
      },
      recalculate: async () => {
        recalcCalls += 1;
      },
    });

    await controller.selectOrientation("column");

    expect(recalcCalls).toBe(1);
    expect(store.getState().orientation).toBe("column");
    expect(store.getState().isRecalculating).toBe(false);
    expect(store.getState().error).toBe(
      "Failed to save orientation: Workbook is read-only.",
    );
  });

  it("still persists and surfaces recalculation errors when Excel.run rejects", async () => {
    const store = createOrientationStore("row");
    const persisted: Orientation[] = [];

    const controller = createOrientationController({
      store,
      persist: async (orientation) => {
        persisted.push(orientation);
      },
      recalculate: async () => {
        throw new Error("Excel host error.");
      },
    });

    await controller.selectOrientation("column");

    expect(persisted).toEqual(["column"]);
    expect(store.getState().orientation).toBe("column");
    expect(store.getState().isRecalculating).toBe(false);
    expect(store.getState().error).toBe(
      "Failed to recalculate workbook: Excel host error.",
    );
  });

  it("surfaces both errors cleanly when both persist and recalculate fail synchronously or asynchronously", async () => {
    const store = createOrientationStore("row");

    const controller = createOrientationController({
      store,
      persist: () => {
        throw new Error("Settings locked.");
      },
      recalculate: async () => {
        throw new Error("Sheet protected.");
      },
    });

    await controller.selectOrientation("column");

    expect(store.getState().isRecalculating).toBe(false);
    expect(store.getState().error).toBe(
      "Failed to save orientation: Settings locked. Failed to recalculate workbook: Sheet protected.",
    );
  });

  it("retries the current orientation and clears the error once persistence and recalculation succeed", async () => {
    const store = createOrientationStore("row");
    const persisted: Orientation[] = [];
    let shouldFail = true;

    const controller = createOrientationController({
      store,
      persist: async (orientation) => {
        persisted.push(orientation);
      },
      recalculate: async () => {
        if (shouldFail) {
          throw new Error("Temporary cell edit conflict.");
        }
      },
    });

    await controller.selectOrientation("column");
    expect(store.getState().error).toBe(
      "Failed to recalculate workbook: Temporary cell edit conflict.",
    );

    shouldFail = false;
    await controller.retry();

    expect(persisted).toEqual(["column", "column"]);
    expect(store.getState().orientation).toBe("column");
    expect(store.getState().isRecalculating).toBe(false);
    expect(store.getState().error).toBeNull();
  });

  it("ignores stale completions when the user toggles rapidly", async () => {
    const store = createOrientationStore("row");
    const slowColumnPersist = createDeferred();
    const slowColumnRecalc = createDeferred();
    const fastRowPersist = createDeferred();
    const fastRowRecalc = createDeferred();

    const controller = createOrientationController({
      store,
      persist: async (orientation) => {
        if (orientation === "column") {
          await slowColumnPersist.promise;
        } else {
          await fastRowPersist.promise;
        }
      },
      recalculate: async () => {
        if (store.getState().orientation === "column") {
          await slowColumnRecalc.promise;
        } else {
          await fastRowRecalc.promise;
        }
      },
    });

    const firstToggle = controller.selectOrientation("column");
    expect(store.getState().orientation).toBe("column");
    expect(store.getState().isRecalculating).toBe(true);

    const secondToggle = controller.selectOrientation("row");
    expect(store.getState().orientation).toBe("row");
    expect(store.getState().isRecalculating).toBe(true);

    fastRowPersist.resolve();
    fastRowRecalc.resolve();
    await secondToggle;

    expect(store.getState().orientation).toBe("row");
    expect(store.getState().isRecalculating).toBe(false);
    expect(store.getState().error).toBeNull();

    slowColumnPersist.reject(new Error("Stale network timeout."));
    slowColumnRecalc.reject(new Error("Stale host error."));
    await firstToggle;

    expect(store.getState().orientation).toBe("row");
    expect(store.getState().isRecalculating).toBe(false);
    expect(store.getState().error).toBeNull();
  });
});
