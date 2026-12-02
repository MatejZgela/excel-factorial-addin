import type { FactorialValue } from "../domain/factorial";

export interface FactorialWorkerRequest {
  readonly type: "compute";
  readonly requestId: number;
  readonly n: unknown;
}

type FactorialWorkerErrorCode = "INVALID_INPUT" | "WORKER_INTERNAL_ERROR";

interface FactorialWorkerErrorPayload {
  readonly code: FactorialWorkerErrorCode;
  readonly message: string;
}

export type FactorialWorkerResponse =
  | {
      readonly type: "result";
      readonly requestId: number;
      readonly ok: true;
      readonly values: FactorialValue[];
    }
  | {
      readonly type: "result";
      readonly requestId: number;
      readonly ok: false;
      readonly error: FactorialWorkerErrorPayload;
    };

/**
 * Minimal worker port matching DOM `Worker` directly via contravariant handler `this: never`
 * so `new Worker(...)` and Node test doubles satisfy one contract without wrapper adapters or casts.
 */
export interface WorkerLike {
  onmessage: ((this: never, event: MessageEvent) => unknown) | null;
  onmessageerror: ((this: never, event: MessageEvent) => unknown) | null;
  onerror: ((this: never, event: ErrorEvent) => unknown) | null;
  postMessage(message: FactorialWorkerRequest): void;
  terminate(): void;
}

/**
 * Minimal host port matching `DedicatedWorkerGlobalScope` (`self`) directly
 * so Dedicated Worker bootstrap and in-memory test hosts share one cast-free contract.
 */
export interface FactorialWorkerHost {
  onmessage: ((this: never, event: MessageEvent) => unknown) | null;
  postMessage(message: FactorialWorkerResponse): void;
}

function isObjectRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function isPositiveRequestId(value: unknown): value is number {
  return typeof value === "number" && Number.isSafeInteger(value) && value >= 1;
}

export function isFactorialWorkerRequest(value: unknown): value is FactorialWorkerRequest {
  return (
    isObjectRecord(value) &&
    value.type === "compute" &&
    isPositiveRequestId(value.requestId) &&
    "n" in value
  );
}

export function isFactorialWorkerResponse(value: unknown): value is FactorialWorkerResponse {
  if (
    !isObjectRecord(value) ||
    value.type !== "result" ||
    !isPositiveRequestId(value.requestId) ||
    typeof value.ok !== "boolean"
  ) {
    return false;
  }

  if (value.ok) {
    return (
      Array.isArray(value.values) &&
      value.values.every((v): v is FactorialValue => typeof v === "number" || typeof v === "string")
    );
  }

  return (
    isObjectRecord(value.error) &&
    (value.error.code === "INVALID_INPUT" || value.error.code === "WORKER_INTERNAL_ERROR") &&
    typeof value.error.message === "string"
  );
}
