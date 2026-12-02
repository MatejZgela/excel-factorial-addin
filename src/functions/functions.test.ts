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
  WorkerErrorHandler,
  WorkerLike,
  WorkerMessageEventLike,
  WorkerMessageHandler,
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
    let clientOnMessage: ((event: WorkerMessageEventLike) => void) | null =
      null;
    let workerOnMessage: ((event: WorkerMessageEventLike) => void) | null =
      null;

    const host: FactorialWorkerHost = {
      set onmessage(
        handler: ((event: WorkerMessageEventLike) => void) | null,
      ) {
        workerOnMessage = handler;
      },
      postMessage(response: FactorialWorkerResponse): void {
        const cloned = structuredClone(response);
        queueMicrotask(() => {
          clientOnMessage?.({ data: cloned });
        });
      },
    };

    attachFactorialWorker(host, onMultiply);

    return {
      set onmessage(
        handler: ((event: WorkerMessageEventLike) => void) | null,
      ) {
        clientOnMessage = handler;
      },
      set onmessageerror(_handler: WorkerMessageHandler) { },
      set onerror(_handler: WorkerErrorHandler) { },
      postMessage(request: FactorialWorkerRequest): void {
        const cloned = structuredClone(request);
        queueMicrotask(() => {
          workerOnMessage?.({ data: cloned });
        });
      },
      terminate(): void {
        clientOnMessage = null;
        workerOnMessage = null;
      },
    };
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

  it("falls back after hydrationTimeoutMs when Office.onReady() stalls and reconciles on late arrival", async () => {
    const store = createOrientationStore("row");
    const delayedOnReady = createDeferred();
    let officeSettingsAvailable = false;

    const readOrientation = (): Orientation =>
      officeSettingsAvailable ? "row" : "column";

    await bootstrapRuntime({
      store,
      readOrientation,
      onReady: () => delayedOnReady.promise,
      hydrationTimeoutMs: 15,
    });

    expect(store.getState().orientation).toBe("column");

    officeSettingsAvailable = true;
    delayedOnReady.resolve();
    await delayedOnReady.promise;
    await Promise.resolve();

    expect(store.getState().orientation).toBe("row");
  });

  it("does not overwrite an explicit manual user toggle when a delayed Office.onReady() resolves late", async () => {
    const store = createOrientationStore("row");
    const delayedOnReady = createDeferred();

    await bootstrapRuntime({
      store,
      readOrientation: () => "row",
      onReady: () => delayedOnReady.promise,
      hydrationTimeoutMs: 15,
    });

    store.getState().setOrientation("column");

    delayedOnReady.resolve();
    await delayedOnReady.promise;
    await Promise.resolve();

    expect(store.getState().orientation).toBe("column");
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
      public onmessage: WorkerMessageHandler = null;
      public onmessageerror: WorkerMessageHandler = null;
      public onerror: WorkerErrorHandler = null;
      private workerOnMessage: WorkerMessageHandler = null;

      public constructor(_url: URL) {
        const host: FactorialWorkerHost = {
          set onmessage(handler: WorkerMessageHandler) {
            thisHostOnMessage(handler);
          },
          postMessage: (response: FactorialWorkerResponse): void => {
            const cloned = structuredClone(response);
            queueMicrotask(() => {
              this.onmessage?.({ data: cloned });
            });
          },
        };
        const thisHostOnMessage = (handler: WorkerMessageHandler): void => {
          this.workerOnMessage = handler;
        };
        attachFactorialWorker(host);
        createdWorkers.push(this);
      }

      public postMessage(request: FactorialWorkerRequest): void {
        const cloned = structuredClone(request);
        queueMicrotask(() => {
          this.workerOnMessage?.({ data: cloned });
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
      createdWorkers[0]?.onerror?.({ message: "Test teardown" });
      if (originalWorkerDescriptor) {
        Object.defineProperty(globalThis, "Worker", originalWorkerDescriptor);
      } else {
        Reflect.deleteProperty(globalThis, "Worker");
      }
    }
  });
});
