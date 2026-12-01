import type { FactorialValue } from "../domain/factorial";
import {
  InvalidFactorialInputError,
  validateFactorialN,
} from "../domain/validation";
import {
  type FactorialWorkerRequest,
  type WorkerErrorEventLike,
  type WorkerErrorHandler,
  type WorkerLike,
  type WorkerMessageHandler,
  isFactorialWorkerResponse,
} from "./protocol";

export type FactorialClient = (n: unknown) => Promise<FactorialValue[]>;
export type WorkerFactory = () => WorkerLike;

interface PendingRequest {
  readonly input: unknown;
  readonly resolve: (values: FactorialValue[]) => void;
  readonly reject: (reason: Error) => void;
}

function createDefaultWorker(): WorkerLike {
  const worker = new Worker(
    new URL(
      /* webpackChunkName: "factorial.worker" */ "./factorial.worker.ts",
      import.meta.url,
    ),
  );

  return {
    set onmessage(handler: WorkerMessageHandler) {
      worker.onmessage = handler;
    },
    set onmessageerror(handler: WorkerMessageHandler) {
      worker.onmessageerror = handler;
    },
    set onerror(handler: WorkerErrorHandler) {
      worker.onerror = handler;
    },
    postMessage(message: FactorialWorkerRequest) {
      worker.postMessage(message);
    },
    terminate() {
      worker.terminate();
    },
  };
}

function toWorkerCrashError(event: WorkerErrorEventLike): Error {
  const detail =
    typeof event.message === "string" && event.message.trim().length > 0
      ? event.message
      : event.error instanceof Error && event.error.message.length > 0
        ? event.error.message
        : "Unhandled Web Worker error.";

  return new Error(`Factorial worker crashed: ${detail}`, {
    cause: event.error,
  });
}

/**
 * Creates a concurrency-safe factorial client backed by a lazily instantiated singleton Worker.
 * Correlates responses by `requestId`, removes settled entries immediately, and tears down + resets
 * dead worker instances on `onerror` / `onmessageerror` so subsequent calls recover cleanly.
 */
export function createFactorialClient(
  createWorker: WorkerFactory = createDefaultWorker,
): FactorialClient {
  const pending = new Map<number, PendingRequest>();
  let activeWorker: WorkerLike | null = null;
  let nextRequestId = 0;

  function resetDeadWorker(worker: WorkerLike, reason: Error): void {
    if (activeWorker !== worker) {
      return;
    }

    activeWorker = null;
    worker.onmessage = null;
    worker.onmessageerror = null;
    worker.onerror = null;

    try {
      worker.terminate();
    } catch {
      // Ignore errors thrown while terminating an already-dead worker instance.
    }

    const inFlight = Array.from(pending.values());
    pending.clear();

    for (const entry of inFlight) {
      entry.reject(reason);
    }
  }

  function getOrCreateWorker(): WorkerLike {
    if (activeWorker !== null) {
      return activeWorker;
    }

    const worker = createWorker();

    worker.onmessage = (event): void => {
      if (activeWorker !== worker || !isFactorialWorkerResponse(event.data)) {
        return;
      }

      const response = event.data;
      const entry = pending.get(response.requestId);
      if (!entry) {
        return;
      }

      pending.delete(response.requestId);

      if (response.ok) {
        entry.resolve(response.values);
        return;
      }

      if (response.error.code === "INVALID_INPUT") {
        entry.reject(new InvalidFactorialInputError(entry.input));
        return;
      }

      entry.reject(new Error(response.error.message));
    };

    worker.onmessageerror = (): void => {
      resetDeadWorker(
        worker,
        new Error("Factorial worker message deserialization failed."),
      );
    };

    worker.onerror = (event): void => {
      resetDeadWorker(worker, toWorkerCrashError(event));
    };

    activeWorker = worker;
    return worker;
  }

  return (n: unknown): Promise<FactorialValue[]> =>
    new Promise<FactorialValue[]>((resolve, reject) => {
      let worker: WorkerLike;
      try {
        worker = getOrCreateWorker();
      } catch (error: unknown) {
        reject(
          error instanceof Error
            ? error
            : new Error("Failed to initialize factorial Web Worker."),
        );
        return;
      }

      nextRequestId += 1;
      const requestId = nextRequestId;
      pending.set(requestId, { input: n, resolve, reject });

      const request: FactorialWorkerRequest = {
        type: "compute",
        requestId,
        n,
      };

      try {
        worker.postMessage(request);
      } catch (postError: unknown) {
        pending.delete(requestId);

        // Non-cloneable runtime inputs (e.g. Symbol or functions) cannot be valid integers
        // in [0, 500]; surface the domain validation error rather than raw DataCloneError.
        try {
          validateFactorialN(n);
        } catch (validationError: unknown) {
          if (validationError instanceof InvalidFactorialInputError) {
            reject(validationError);
            return;
          }
        }

        reject(
          postError instanceof Error
            ? postError
            : new Error("Failed to post message to factorial Web Worker."),
        );
      }
    });
}

/**
 * Shared lazy singleton client for the add-in runtime.
 */
export const computeFactorials: FactorialClient = createFactorialClient();
