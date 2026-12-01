import { createFactorialEngine } from "../domain/factorial";
import { InvalidFactorialInputError } from "../domain/validation";
import {
  type FactorialWorkerHost,
  type FactorialWorkerResponse,
  type WorkerMessageHandler,
  isFactorialWorkerRequest,
} from "./protocol";

function toWorkerErrorMessage(error: unknown): string {
  if (error instanceof Error && error.message.length > 0) {
    return error.message;
  }
  return "Unexpected factorial worker failure.";
}

/**
 * Binds a single `FactorialEngine` instance to a worker host so concurrent workbook
 * requests execute sequentially against one shared, race-free prefix cache.
 */
export function attachFactorialWorker(
  host: FactorialWorkerHost,
  onMultiply?: (step: number) => void,
): void {
  const getFactorials = createFactorialEngine(onMultiply);

  host.onmessage = (event): void => {
    if (!isFactorialWorkerRequest(event.data)) {
      return;
    }

    const { requestId, n } = event.data;
    let response: FactorialWorkerResponse;

    try {
      const values = getFactorials(n);
      response = {
        type: "result",
        requestId,
        ok: true,
        values,
      };
    } catch (error: unknown) {
      if (error instanceof InvalidFactorialInputError) {
        response = {
          type: "result",
          requestId,
          ok: false,
          error: {
            code: "INVALID_INPUT",
            message: error.message,
          },
        };
      } else {
        response = {
          type: "result",
          requestId,
          ok: false,
          error: {
            code: "WORKER_INTERNAL_ERROR",
            message: toWorkerErrorMessage(error),
          },
        };
      }
    }

    host.postMessage(response);
  };
}

// Auto-attach only inside a real Dedicated Worker global scope (`self` exists, `document` does not),
// keeping Node/Vitest imports side-effect-free.
if (typeof self !== "undefined" && typeof document === "undefined") {
  attachFactorialWorker({
    set onmessage(handler: WorkerMessageHandler) {
      self.onmessage = handler;
    },
    postMessage(response: FactorialWorkerResponse) {
      self.postMessage(response);
    },
  });
}
