import { afterEach, beforeEach, describe, expect, it } from "vitest";
import type { Orientation } from "../domain/spill";
import { InvalidFactorialInputError } from "../domain/validation";
import { bootstrapRuntime } from "../runtime/bootstrap";
import { createOrientationStore } from "../state/orientationStore";
import { attachFactorialWorker } from "../worker/factorial.worker";
import { createFactorialClient } from "../worker/factorialClient";
import type {
  FactorialWorkerHost,
  FactorialWorkerRequest,
  FactorialWorkerResponse,
  WorkerLike,
} from "../worker/protocol";
import { createFactorialRow, factorialRow } from "./functions";

class FakeCustomFunctionsError {
  public readonly code: string;
  public readonly message?: string;

  public constructor(code: string, message?: string) {
    this.code = code;
    if (message !== undefined) {
      this.message = message;
    }
  }
}

const fakeCustomFunctions = {
  ErrorCode: {
    divisionByZero: "#DIV/0!",
    invalidName: "#NAME?",
    invalidNumber: "#NUM!",
    invalidReference: "#REF!",
    invalidValue: "#VALUE!",
    notAvailable: "#N/A",
    nullReference: "#NULL!",
  },
  Error: FakeCustomFunctionsError,
  associate: (): void => { },
};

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

function createInMemoryWorkerClient(onMultiply?: (step: number) => void) {
  return createFactorialClient((): WorkerLike => {
    const workerClient: WorkerLike & {
      onmessage: ((event: MessageEvent) => void) | null;
      onmessageerror: ((event: MessageEvent) => void) | null;
      onerror: ((event: ErrorEvent) => void) | null;
    } = {
      onmessage: null,
      onmessageerror: null,
      onerror: null,
      postMessage(request: FactorialWorkerRequest): void {
        const cloned = structuredClone(request);
        queueMicrotask(() => {
          host.onmessage?.(new MessageEvent("message", { data: cloned }));
        });
      },
      terminate(): void {
        workerClient.onmessage = null;
        host.onmessage = null;
      },
    };

    const host: FactorialWorkerHost & {
      onmessage: ((event: MessageEvent) => void) | null;
    } = {
      onmessage: null,
      postMessage(response: FactorialWorkerResponse): void {
        const cloned = structuredClone(response);
        queueMicrotask(() => {
          workerClient.onmessage?.(
            new MessageEvent("message", { data: cloned }),
          );
        });
      },
    };

    attachFactorialWorker(host, onMultiply);
    return workerClient;
  });
}

describe("factorialRow & Shared Runtime bootstrap", () => {
  beforeEach(() => {
    Reflect.set(globalThis, "CustomFunctions", fakeCustomFunctions);
  });

  afterEach(() => {
    Reflect.deleteProperty(globalThis, "CustomFunctions");
  });

  it("waits for runtimeReady and orientation hydration before reading orientation", async () => {
    const store = createOrientationStore("row");
    const deferredOnReady = createDeferred();

    const ready = bootstrapRuntime({
      store,
      readOrientation: () => "column",
      onReady: () => deferredOnReady.promise,
      hydrationTimeoutMs: 5000,
    });

    const factorialRow = createFactorialRow({
      ready,
      compute: createInMemoryWorkerClient(),
      getOrientation: () => store.getState().orientation,
    });

    let settled = false;
    const callPromise = factorialRow(4).then((matrix) => {
      settled = true;
      return matrix;
    });

    await Promise.resolve();
    await Promise.resolve();
    expect(store.getState().orientation).toBe("row");
    expect(settled).toBe(false);

    deferredOnReady.resolve();

    await expect(callPromise).resolves.toEqual([[1], [1], [2], [6], [24]]);
    expect(store.getState().orientation).toBe("column");
  });

  it("shapes 1x(N+1) row and (N+1)x1 column matrices and preserves 17!/18! precision without recomputing", async () => {
    const multiplied: number[] = [];
    const store = createOrientationStore("row");
    const factorialRow = createFactorialRow({
      ready: Promise.resolve(),
      compute: createInMemoryWorkerClient((step) => {
        multiplied.push(step);
      }),
      getOrientation: () => store.getState().orientation,
    });

    await expect(factorialRow(0)).resolves.toEqual([[1]]);
    await expect(factorialRow(5)).resolves.toEqual([[1, 1, 2, 6, 24, 120]]);
    expect(multiplied).toHaveLength(5);

    store.getState().setOrientation("column");
    await expect(factorialRow(0)).resolves.toEqual([[1]]);
    await expect(factorialRow(5)).resolves.toEqual([
      [1],
      [1],
      [2],
      [6],
      [24],
      [120],
    ]);
    expect(multiplied).toHaveLength(5);

    const col18 = await factorialRow(18);
    expect(col18).toHaveLength(19);
    expect(col18[17]).toEqual([355687428096000]);
    expect(col18[18]).toEqual(["6402373705728000"]);
    expect(multiplied).toHaveLength(18);
  });

  it("maps domain invalid-input errors to CustomFunctions.ErrorCode.invalidNumber (#NUM!)", async () => {
    let computeCalls = 0;
    const factorialRow = createFactorialRow({
      ready: Promise.resolve(),
      compute: async () => {
        computeCalls += 1;
        return [1];
      },
      getOrientation: () => "row",
    });

    for (const invalidInput of [-1, 2.5, 501, Number.NaN, "5", null]) {
      let caught: unknown;
      try {
        await factorialRow(invalidInput);
      } catch (error: unknown) {
        caught = error;
      }

      expect(caught).toBeInstanceOf(FakeCustomFunctionsError);
      if (caught instanceof FakeCustomFunctionsError) {
        expect(caught.code).toBe(fakeCustomFunctions.ErrorCode.invalidNumber);
        expect(caught.message).toContain("Expected an integer N in [0, 500]");
      }
    }

    expect(computeCalls).toBe(0);

    const workerRejectedFn = createFactorialRow({
      ready: Promise.resolve(),
      compute: async (n) => {
        throw new InvalidFactorialInputError(n);
      },
      getOrientation: () => "row",
    });

    await expect(workerRejectedFn(999)).rejects.toMatchObject({
      code: "#NUM!",
    });
  });

  it("surfaces unexpected worker/runtime errors as CustomFunctions.ErrorCode.notAvailable (#N/A)", async () => {
    const crashingFn = createFactorialRow({
      ready: Promise.resolve(),
      compute: async () => {
        throw new Error("Factorial worker crashed: Out of memory");
      },
      getOrientation: () => "row",
    });

    let caught: unknown;
    try {
      await crashingFn(10);
    } catch (error: unknown) {
      caught = error;
    }

    expect(caught).toBeInstanceOf(FakeCustomFunctionsError);
    if (caught instanceof FakeCustomFunctionsError) {
      expect(caught.code).toBe(fakeCustomFunctions.ErrorCode.notAvailable);
      expect(caught.message).toBe("Factorial worker crashed: Out of memory");
    }
  });

  it("falls back after hydrationTimeoutMs when Office.onReady() stalls, reconciles on late arrival, and recalculates only when orientation changes", async () => {
    const store = createOrientationStore("row");
    const delayedOnReady = createDeferred();
    let officeSettingsAvailable = false;
    let recalcCalls = 0;

    const readOrientation = (): Orientation =>
      officeSettingsAvailable ? "column" : "row";

    await bootstrapRuntime({
      store,
      readOrientation,
      onReady: () => delayedOnReady.promise,
      recalculate: async () => {
        recalcCalls += 1;
      },
      hydrationTimeoutMs: 15,
    });

    expect(store.getState().orientation).toBe("row");
    expect(recalcCalls).toBe(0);

    officeSettingsAvailable = true;
    delayedOnReady.resolve();
    await delayedOnReady.promise;
    await Promise.resolve();
    await Promise.resolve();

    expect(store.getState().orientation).toBe("column");
    expect(store.getState().isRecalculating).toBe(false);
    expect(store.getState().error).toBeNull();
    expect(recalcCalls).toBe(1);

    // Late Office.onReady() resolving to the same orientation must not recalculate.
    const unchangedStore = createOrientationStore("row");
    const unchangedOnReady = createDeferred();
    let unchangedRecalcCalls = 0;

    await bootstrapRuntime({
      store: unchangedStore,
      readOrientation: () => "column",
      onReady: () => unchangedOnReady.promise,
      recalculate: async () => {
        unchangedRecalcCalls += 1;
      },
      hydrationTimeoutMs: 15,
    });

    expect(unchangedStore.getState().orientation).toBe("column");
    unchangedOnReady.resolve();
    await unchangedOnReady.promise;
    await Promise.resolve();

    expect(unchangedStore.getState().orientation).toBe("column");
    expect(unchangedRecalcCalls).toBe(0);
  });

  it("surfaces late-hydration recalculation errors cleanly in the store without unhandled rejections", async () => {
    const store = createOrientationStore("row");
    const delayedOnReady = createDeferred();
    let officeSettingsAvailable = false;

    await bootstrapRuntime({
      store,
      readOrientation: () => (officeSettingsAvailable ? "column" : "row"),
      onReady: () => delayedOnReady.promise,
      recalculate: async () => {
        throw new Error("Excel recalculation locked.");
      },
      hydrationTimeoutMs: 15,
    });

    officeSettingsAvailable = true;
    delayedOnReady.resolve();
    await delayedOnReady.promise;
    await Promise.resolve();
    await Promise.resolve();

    expect(store.getState().orientation).toBe("column");
    expect(store.getState().isRecalculating).toBe(false);
    expect(store.getState().error).toBe(
      "Failed to recalculate workbook: Excel recalculation locked.",
    );
  });

  it("does not overwrite an explicit manual user toggle or recalculate when a delayed Office.onReady() resolves late", async () => {
    const store = createOrientationStore("row");
    const delayedOnReady = createDeferred();
    let recalcCalls = 0;

    await bootstrapRuntime({
      store,
      readOrientation: () => "row",
      onReady: () => delayedOnReady.promise,
      recalculate: async () => {
        recalcCalls += 1;
      },
      hydrationTimeoutMs: 15,
    });

    store.getState().setOrientation("column");

    delayedOnReady.resolve();
    await delayedOnReady.promise;
    await Promise.resolve();

    expect(store.getState().orientation).toBe("column");
    expect(recalcCalls).toBe(0);
  });

  it("hydrates fallback orientation and resolves cleanly when Office.onReady() rejects or throws", async () => {
    const rejectStore = createOrientationStore("row");
    await expect(
      bootstrapRuntime({
        store: rejectStore,
        readOrientation: () => "column",
        onReady: () => Promise.reject(new Error("Office host rejected")),
        hydrationTimeoutMs: 5000,
      }),
    ).resolves.toBeUndefined();
    expect(rejectStore.getState().orientation).toBe("column");

    const throwStore = createOrientationStore("row");
    await expect(
      bootstrapRuntime({
        store: throwStore,
        readOrientation: () => "column",
        onReady: () => {
          throw new Error("Office host threw synchronously");
        },
        hydrationTimeoutMs: 5000,
      }),
    ).resolves.toBeUndefined();
    expect(throwStore.getState().orientation).toBe("column");
  });

  it("evaluates exported factorialRow() for invalid and valid inputs and cleans up singleton Worker", async () => {
    let invalidCaught: unknown;
    try {
      await factorialRow(-1);
    } catch (error: unknown) {
      invalidCaught = error;
    }
    expect(invalidCaught).toBeInstanceOf(FakeCustomFunctionsError);
    if (invalidCaught instanceof FakeCustomFunctionsError) {
      expect(invalidCaught.code).toBe(fakeCustomFunctions.ErrorCode.invalidNumber);
    }

    const originalWorkerDescriptor = Object.getOwnPropertyDescriptor(
      globalThis,
      "Worker",
    );
    const createdWorkers: FakeGlobalWorker[] = [];

    class FakeGlobalWorker {
      public onmessage: ((event: MessageEvent) => void) | null = null;
      public onmessageerror: ((event: MessageEvent) => void) | null = null;
      public onerror: ((event: ErrorEvent) => void) | null = null;
      private workerOnMessage: ((event: MessageEvent) => void) | null = null;

      public constructor(_url: URL) {
        const host: FactorialWorkerHost & {
          onmessage: ((event: MessageEvent) => void) | null;
        } = {
          onmessage: null,
          postMessage: (response: FactorialWorkerResponse): void => {
            const cloned = structuredClone(response);
            queueMicrotask(() => {
              this.onmessage?.(new MessageEvent("message", { data: cloned }));
            });
          },
        };
        attachFactorialWorker(host);
        this.workerOnMessage = host.onmessage;
        createdWorkers.push(this);
      }

      public postMessage(request: FactorialWorkerRequest): void {
        const cloned = structuredClone(request);
        queueMicrotask(() => {
          this.workerOnMessage?.(new MessageEvent("message", { data: cloned }));
        });
      }

      public terminate(): void {
        this.onmessage = null;
        this.onmessageerror = null;
        this.onerror = null;
        this.workerOnMessage = null;
      }
    }

    Reflect.set(globalThis, "Worker", FakeGlobalWorker);
    try {
      await expect(factorialRow(3)).resolves.toEqual([[1, 1, 2, 6]]);
      expect(createdWorkers).toHaveLength(1);
    } finally {
      // Reset the shared singleton client via onerror so no fake Worker instance leaks across tests.
      createdWorkers[0]?.onerror?.(
        Object.assign(new Event("error"), {
          message: "Test teardown",
          filename: "",
          lineno: 0,
          colno: 0,
          error: undefined,
        }),
      );
      if (originalWorkerDescriptor) {
        Object.defineProperty(globalThis, "Worker", originalWorkerDescriptor);
      } else {
        Reflect.deleteProperty(globalThis, "Worker");
      }
    }
  });
});
