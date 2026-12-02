import { describe, expect, it } from "vitest";
import { InvalidFactorialInputError } from "../domain/validation";
import { attachFactorialWorker } from "./factorial.worker";
import { createFactorialClient } from "./factorialClient";
import {
  type FactorialWorkerHost,
  type FactorialWorkerRequest,
  type FactorialWorkerResponse,
  type WorkerLike,
  isFactorialWorkerRequest,
  isFactorialWorkerResponse,
} from "./protocol";

function createErrorEvent(init: {
  readonly message?: string;
  readonly error?: unknown;
}): ErrorEvent {
  return Object.assign(new Event("error"), {
    message: init.message ?? "",
    filename: "",
    lineno: 0,
    colno: 0,
    error: init.error,
  });
}

class FakeWorker implements WorkerLike {
  public onmessage: ((event: MessageEvent) => void) | null = null;
  public onmessageerror: ((event: MessageEvent) => void) | null = null;
  public onerror: ((event: ErrorEvent) => void) | null = null;
  public readonly requests: FactorialWorkerRequest[] = [];
  public terminateCount = 0;

  public postMessage(message: FactorialWorkerRequest): void {
    this.requests.push(message);
  }

  public terminate(): void {
    this.terminateCount += 1;
  }

  public emitMessage(data: unknown): void {
    this.onmessage?.(new MessageEvent("message", { data }));
  }

  public emitMessageError(data: unknown = null): void {
    this.onmessageerror?.(new MessageEvent("messageerror", { data }));
  }

  public emitError(init: {
    readonly message?: string;
    readonly error?: unknown;
  }): void {
    this.onerror?.(createErrorEvent(init));
  }
}

function createInMemoryWorkerBridge(onMultiply?: (step: number) => void): {
  readonly createWorker: () => WorkerLike;
  readonly getSpawnCount: () => number;
} {
  let spawnCount = 0;

  return {
    getSpawnCount: () => spawnCount,
    createWorker: (): WorkerLike => {
      spawnCount += 1;
      let terminated = false;

      const workerClient: WorkerLike & {
        onmessage: ((event: MessageEvent) => void) | null;
        onmessageerror: ((event: MessageEvent) => void) | null;
        onerror: ((event: ErrorEvent) => void) | null;
      } = {
        onmessage: null,
        onmessageerror: null,
        onerror: null,
        postMessage(request: FactorialWorkerRequest): void {
          if (terminated) {
            return;
          }
          // Exercise real Structured Clone semantics (rejects Symbol/functions with DataCloneError).
          const cloned = structuredClone(request);
          queueMicrotask(() => {
            if (!terminated) {
              host.onmessage?.(new MessageEvent("message", { data: cloned }));
            }
          });
        },
        terminate(): void {
          terminated = true;
          workerClient.onmessage = null;
          host.onmessage = null;
        },
      };

      const host: FactorialWorkerHost & {
        onmessage: ((event: MessageEvent) => void) | null;
      } = {
        onmessage: null,
        postMessage(response: FactorialWorkerResponse): void {
          if (terminated) {
            return;
          }
          const cloned = structuredClone(response);
          queueMicrotask(() => {
            if (!terminated) {
              workerClient.onmessage?.(
                new MessageEvent("message", { data: cloned }),
              );
            }
          });
        },
      };

      attachFactorialWorker(host, onMultiply);

      return workerClient;
    },
  };
}

describe("worker protocol runtime guards", () => {
  it("validates request envelopes accurately", () => {
    expect(
      isFactorialWorkerRequest({ type: "compute", requestId: 1, n: 5 }),
    ).toBe(true);
    expect(
      isFactorialWorkerRequest({
        type: "compute",
        requestId: 42,
        n: undefined,
      }),
    ).toBe(true);

    expect(isFactorialWorkerRequest(null)).toBe(false);
    expect(isFactorialWorkerRequest("compute")).toBe(false);
    expect(
      isFactorialWorkerRequest({ type: "compute", requestId: 0, n: 5 }),
    ).toBe(false);
    expect(
      isFactorialWorkerRequest({ type: "compute", requestId: 1.5, n: 5 }),
    ).toBe(false);
    expect(isFactorialWorkerRequest({ type: "compute", requestId: 1 })).toBe(
      false,
    );
    expect(
      isFactorialWorkerRequest({ type: "other", requestId: 1, n: 5 }),
    ).toBe(false);
  });

  it("validates success and error response envelopes accurately", () => {
    expect(
      isFactorialWorkerResponse({
        type: "result",
        requestId: 1,
        ok: true,
        values: [1, 1, "6402373705728000"],
      }),
    ).toBe(true);

    expect(
      isFactorialWorkerResponse({
        type: "result",
        requestId: 2,
        ok: false,
        error: { code: "INVALID_INPUT", message: "bad input" },
      }),
    ).toBe(true);

    expect(
      isFactorialWorkerResponse({
        type: "result",
        requestId: 3,
        ok: true,
        values: [1, {}],
      }),
    ).toBe(false);

    expect(
      isFactorialWorkerResponse({
        type: "result",
        requestId: 4,
        ok: false,
        error: { code: "UNKNOWN_CODE", message: "oops" },
      }),
    ).toBe(false);
  });
});

describe("createFactorialClient", () => {
  it("instantiates the singleton worker lazily and assigns monotonic requestIds", async () => {
    const workers: FakeWorker[] = [];
    const client = createFactorialClient(() => {
      const worker = new FakeWorker();
      workers.push(worker);
      return worker;
    });

    expect(workers).toHaveLength(0);

    const p1 = client(0);
    const p2 = client(3);
    expect(workers).toHaveLength(1);

    const worker = workers[0];
    if (!worker) {
      throw new Error("Expected singleton FakeWorker to be created");
    }

    expect(worker.requests).toEqual([
      { type: "compute", requestId: 1, n: 0 },
      { type: "compute", requestId: 2, n: 3 },
    ]);

    worker.emitMessage({ type: "result", requestId: 1, ok: true, values: [1] });
    worker.emitMessage({
      type: "result",
      requestId: 2,
      ok: true,
      values: [1, 1, 2, 6],
    });

    await expect(Promise.all([p1, p2])).resolves.toEqual([[1], [1, 1, 2, 6]]);
    expect(workers).toHaveLength(1);
  });

  it("correlates concurrent Promise.all requests cleanly when responses arrive out of order", async () => {
    const worker = new FakeWorker();
    const client = createFactorialClient(() => worker);

    const promiseBatch = Promise.all([
      client(4),
      client(0),
      client(2),
      client(5),
    ]);

    expect(worker.requests.map((r) => r.requestId)).toEqual([1, 2, 3, 4]);

    // Ignore unrelated traffic and unknown requestIds without throwing or misrouting.
    worker.emitMessage({ unrelated: true });
    worker.emitMessage({
      type: "result",
      requestId: 999,
      ok: true,
      values: [999],
    });

    // Emit out of order: 3 -> 1 -> 4 -> 2, plus a duplicate response for 3.
    worker.emitMessage({
      type: "result",
      requestId: 3,
      ok: true,
      values: [1, 1, 2],
    });
    worker.emitMessage({
      type: "result",
      requestId: 3,
      ok: true,
      values: [999],
    });
    worker.emitMessage({
      type: "result",
      requestId: 1,
      ok: true,
      values: [1, 1, 2, 6, 24],
    });
    worker.emitMessage({
      type: "result",
      requestId: 4,
      ok: true,
      values: [1, 1, 2, 6, 24, 120],
    });
    worker.emitMessage({
      type: "result",
      requestId: 2,
      ok: true,
      values: [1],
    });

    await expect(promiseBatch).resolves.toEqual([
      [1, 1, 2, 6, 24],
      [1],
      [1, 1, 2],
      [1, 1, 2, 6, 24, 120],
    ]);
  });

  it("handles mixed valid and invalid N requests in parallel without breaking sibling calls", async () => {
    const bridge = createInMemoryWorkerBridge();
    const client = createFactorialClient(bridge.createWorker);

    const results = await Promise.allSettled([
      client(5),
      client(-1),
      client(18),
      client(1.5),
      client(501),
      client(Number.NaN),
      client(Symbol("uncloneable")),
    ]);

    const [r5, rNeg, r18, rFrac, r501, rNaN, rSymbol] = results;

    expect(r5).toEqual({
      status: "fulfilled",
      value: [1, 1, 2, 6, 24, 120],
    });

    expect(r18.status).toBe("fulfilled");
    if (r18.status === "fulfilled") {
      expect(r18.value).toHaveLength(19);
      expect(r18.value[17]).toBe(355687428096000);
      expect(r18.value[18]).toBe("6402373705728000");
    }

    for (const [settled, expectedInput] of [
      [rNeg, -1],
      [rFrac, 1.5],
      [r501, 501],
      [rNaN, Number.NaN],
    ] as const) {
      expect(settled.status).toBe("rejected");
      if (settled.status === "rejected") {
        expect(settled.reason).toBeInstanceOf(InvalidFactorialInputError);
        if (settled.reason instanceof InvalidFactorialInputError) {
          expect(Object.is(settled.reason.input, expectedInput)).toBe(true);
        }
      }
    }

    expect(rSymbol.status).toBe("rejected");
    if (rSymbol.status === "rejected") {
      expect(rSymbol.reason).toBeInstanceOf(InvalidFactorialInputError);
    }

    expect(bridge.getSpawnCount()).toBe(1);
  });

  it("surfaces WORKER_INTERNAL_ERROR as a standard Error rather than InvalidFactorialInputError", async () => {
    const worker = new FakeWorker();
    const client = createFactorialClient(() => worker);

    const internalFailure = client(4);
    const validSibling = client(2);

    worker.emitMessage({
      type: "result",
      requestId: 1,
      ok: false,
      error: {
        code: "WORKER_INTERNAL_ERROR",
        message: "Simulated internal defect",
      },
    });
    worker.emitMessage({
      type: "result",
      requestId: 2,
      ok: true,
      values: [1, 1, 2],
    });

    await expect(validSibling).resolves.toEqual([1, 1, 2]);
    await expect(internalFailure).rejects.toThrow("Simulated internal defect");
    await expect(internalFailure).rejects.not.toBeInstanceOf(
      InvalidFactorialInputError,
    );
  });

  it("rejects all in-flight promises on worker.onerror, cleans up state, and recovers on next call", async () => {
    const workers: FakeWorker[] = [];
    const client = createFactorialClient(() => {
      const worker = new FakeWorker();
      workers.push(worker);
      return worker;
    });

    const p1 = client(5);
    const p2 = client(10);
    const p3 = client(20);

    const firstWorker = workers[0];
    if (!firstWorker) {
      throw new Error("Expected first worker instance");
    }

    // Settle p2 before the crash to confirm settled entries were removed from `pending`.
    firstWorker.emitMessage({
      type: "result",
      requestId: 2,
      ok: true,
      values: [1, 1, 2],
    });
    await expect(p2).resolves.toEqual([1, 1, 2]);

    const detachedErrorRef = firstWorker.onerror;
    firstWorker.emitError({ message: "Out of memory in worker" });

    await expect(p1).rejects.toThrow(
      "Factorial worker crashed: Out of memory in worker",
    );
    await expect(p3).rejects.toThrow(
      "Factorial worker crashed: Out of memory in worker",
    );

    expect(firstWorker.terminateCount).toBe(1);
    expect(firstWorker.onmessage).toBeNull();
    expect(firstWorker.onerror).toBeNull();
    expect(firstWorker.onmessageerror).toBeNull();

    // Next call spawns a fresh worker and continues monotonic requestIds cleanly.
    const recoveryPromise = client(3);
    expect(workers).toHaveLength(2);

    const secondWorker = workers[1];
    if (!secondWorker) {
      throw new Error("Expected replacement worker instance");
    }

    // Even if a stale callback reference from the dead worker fires late, the new worker is unaffected.
    detachedErrorRef?.(
      createErrorEvent({ message: "Stale error from dead worker" }),
    );
    expect(secondWorker.terminateCount).toBe(0);
    expect(secondWorker.requests).toEqual([
      { type: "compute", requestId: 4, n: 3 },
    ]);

    secondWorker.emitMessage({
      type: "result",
      requestId: 4,
      ok: true,
      values: [1, 1, 2, 6],
    });

    await expect(recoveryPromise).resolves.toEqual([1, 1, 2, 6]);
  });

  it("rejects in-flight promises on worker.onmessageerror and recovers cleanly", async () => {
    const workers: FakeWorker[] = [];
    const client = createFactorialClient(() => {
      const worker = new FakeWorker();
      workers.push(worker);
      return worker;
    });

    const inFlight = client(5);
    const firstWorker = workers[0];
    if (!firstWorker) {
      throw new Error("Expected first worker instance");
    }

    firstWorker.emitMessageError();
    await expect(inFlight).rejects.toThrow(
      "Factorial worker message deserialization failed.",
    );
    expect(firstWorker.terminateCount).toBe(1);

    const nextCall = client(1);
    const secondWorker = workers[1];
    if (!secondWorker) {
      throw new Error("Expected replacement worker instance");
    }

    secondWorker.emitMessage({
      type: "result",
      requestId: 2,
      ok: true,
      values: [1, 1],
    });
    await expect(nextCall).resolves.toEqual([1, 1]);
  });

  it("rejects cleanly if createWorker() throws synchronously and recovers on the next call", async () => {
    let shouldThrow = true;
    const worker = new FakeWorker();

    const client = createFactorialClient(() => {
      if (shouldThrow) {
        throw new Error("SecurityError: Worker blocked by CSP.");
      }
      return worker;
    });

    await expect(client(4)).rejects.toThrow(
      "SecurityError: Worker blocked by CSP.",
    );

    shouldThrow = false;
    const recovered = client(2);
    expect(worker.requests).toEqual([{ type: "compute", requestId: 1, n: 2 }]);

    worker.emitMessage({
      type: "result",
      requestId: 1,
      ok: true,
      values: [1, 1, 2],
    });
    await expect(recovered).resolves.toEqual([1, 1, 2]);
  });

  it("shares one monotonic prefix cache across concurrent requests in attachFactorialWorker", async () => {
    const multipliedSteps: number[] = [];
    const bridge = createInMemoryWorkerBridge((step) => {
      multipliedSteps.push(step);
    });
    const client = createFactorialClient(bridge.createWorker);

    const [r10, r6, r500, r15] = await Promise.all([
      client(10),
      client(6),
      client(500),
      client(15),
    ]);

    expect(r6).toEqual([1, 1, 2, 6, 24, 120, 720]);
    expect(r10[10]).toBe(3628800);
    expect(r15[15]).toBe(1307674368000);
    expect(r500).toHaveLength(501);
    expect(typeof r500[17]).toBe("number");
    expect(typeof r500[18]).toBe("string");
    expect(String(r500[500])).toHaveLength(1135);

    // Every k! in 1..500 was multiplied exactly once across the concurrent batch.
    expect(multipliedSteps).toHaveLength(500);
    expect(multipliedSteps[0]).toBe(1);
    expect(multipliedSteps[499]).toBe(500);

    // Subsequent cache hit performs zero new BigInt multiplications.
    const r300 = await client(300);
    expect(r300).toHaveLength(301);
    expect(multipliedSteps).toHaveLength(500);
  });
});
