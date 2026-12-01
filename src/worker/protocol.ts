import type { FactorialValue } from "../domain/factorial";

export interface FactorialWorkerRequest {
  readonly type: "compute";
  readonly requestId: number;
  readonly n: unknown;
}

export type FactorialWorkerErrorCode = "INVALID_INPUT" | "WORKER_INTERNAL_ERROR";

export interface FactorialWorkerErrorPayload {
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

export interface WorkerMessageEventLike {
  readonly data: unknown;
}

export interface WorkerErrorEventLike {
  readonly message?: string;
  readonly error?: unknown;
}

export type WorkerMessageHandler = ((event: WorkerMessageEventLike) => void) | null;
export type WorkerErrorHandler = ((event: WorkerErrorEventLike) => void) | null;

/**
 * Minimal worker port decoupling `factorialClient` from DOM `Worker` / `ErrorEvent` globals
 * so browser `Worker` adapters and plain Node test doubles typecheck without `as` casts.
 */
export interface WorkerLike {
  set onmessage(handler: WorkerMessageHandler);
  set onmessageerror(handler: WorkerMessageHandler);
  set onerror(handler: WorkerErrorHandler);
  postMessage(message: FactorialWorkerRequest): void;
  terminate(): void;
}

/**
 * Minimal host port decoupling `attachFactorialWorker` from `DedicatedWorkerGlobalScope`
 * so Dedicated Worker bootstrap and in-memory test hosts share one cast-free contract.
 */
export interface FactorialWorkerHost {
  set onmessage(handler: WorkerMessageHandler);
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
