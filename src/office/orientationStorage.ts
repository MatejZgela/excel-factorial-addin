import type { Orientation } from "../domain/spill";
import { DEFAULT_ORIENTATION } from "../state/orientationStore";

export const ORIENTATION_STORAGE_KEY = "velixo.factorialRow.orientation";

export interface DocumentSettingsResultLike {
  readonly status: Office.AsyncResultStatus | "succeeded" | "failed";
  readonly error?: {
    readonly message?: string;
  };
}

export interface DocumentSettingsLike {
  get(name: string): unknown;
  set(name: string, value: string): void;
  saveAsync(callback: (result: DocumentSettingsResultLike) => void): void;
}

export interface LocalStorageLike {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
}

export interface OrientationStorageDeps {
  readonly getDocumentSettings?: () => DocumentSettingsLike | null | undefined;
  readonly getLocalStorage?: () => LocalStorageLike | null | undefined;
}

export function isOrientation(value: unknown): value is Orientation {
  return value === "row" || value === "column";
}

function defaultGetDocumentSettings(): DocumentSettingsLike | undefined {
  if (typeof Office === "undefined") {
    return undefined;
  }
  return Office.context?.document?.settings;
}

function defaultGetLocalStorage(): LocalStorageLike | undefined {
  if (typeof globalThis === "undefined" || !("localStorage" in globalThis)) {
    return undefined;
  }
  return globalThis.localStorage;
}

/**
 * Reads persisted orientation with strict workbook-first precedence:
 * 1. `Office.context.document.settings` when initialized and set (`!== null && !== undefined`).
 *    Corrupt workbook values default directly to `'row'` rather than leaking `localStorage`
 *    across unrelated workbooks.
 * 2. `localStorage` fallback (evaluated inside `try/catch` because sandboxed cross-origin
 *    iframes can throw `SecurityError` on property access) when workbook settings are unset
 *    or unavailable.
 * 3. Safe default `'row'`.
 */
export function readPersistedOrientation(
  deps: OrientationStorageDeps = {},
): Orientation {
  const getDocumentSettings =
    deps.getDocumentSettings ?? defaultGetDocumentSettings;
  const getLocalStorage = deps.getLocalStorage ?? defaultGetLocalStorage;

  try {
    const settings = getDocumentSettings();
    if (settings) {
      const rawFromDocument: unknown = settings.get(ORIENTATION_STORAGE_KEY);
      if (rawFromDocument !== null && rawFromDocument !== undefined) {
        return isOrientation(rawFromDocument)
          ? rawFromDocument
          : DEFAULT_ORIENTATION;
      }
    }
  } catch {
    // Fall back to localStorage if Office.context.document.settings is unavailable.
  }

  try {
    const storage = getLocalStorage();
    if (storage) {
      const rawFromStorage = storage.getItem(ORIENTATION_STORAGE_KEY);
      if (isOrientation(rawFromStorage)) {
        return rawFromStorage;
      }
    }
  } catch {
    // Ignore SecurityError when third-party iframe storage is blocked by browser policy.
  }

  return DEFAULT_ORIENTATION;
}

/**
 * Persists orientation to `Office.context.document.settings` (`set` + promisified `saveAsync`)
 * and mirrors to `localStorage` inside `try/catch` for reload fallback resilience.
 */
export async function persistOrientation(
  orientation: Orientation,
  deps: OrientationStorageDeps = {},
): Promise<void> {
  const getDocumentSettings =
    deps.getDocumentSettings ?? defaultGetDocumentSettings;
  const getLocalStorage = deps.getLocalStorage ?? defaultGetLocalStorage;

  try {
    const storage = getLocalStorage();
    storage?.setItem(ORIENTATION_STORAGE_KEY, orientation);
  } catch {
    // Ignore SecurityError / QuotaExceededError in restricted iframe storage contexts.
  }

  let settings: DocumentSettingsLike | null | undefined;
  try {
    settings = getDocumentSettings();
  } catch {
    settings = undefined;
  }

  if (!settings) {
    return;
  }

  const activeSettings = settings;
  activeSettings.set(ORIENTATION_STORAGE_KEY, orientation);

  await new Promise<void>((resolve, reject) => {
    activeSettings.saveAsync((result) => {
      const isFailed =
        result.status === "failed" ||
        (typeof Office !== "undefined" &&
          result.status === Office.AsyncResultStatus.Failed);

      if (isFailed) {
        reject(
          new Error(
            result.error?.message ??
              "Failed to save orientation in Office.context.document.settings.",
          ),
        );
        return;
      }

      resolve();
    });
  });
}
