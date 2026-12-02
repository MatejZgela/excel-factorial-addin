import type { Orientation } from "../domain/spill";
import { recalculateWorkbook } from "../office/orientationController";
import { readPersistedOrientation } from "../office/orientationStorage";
import {
  orientationStore,
  type OrientationStore,
} from "../state/orientationStore";

const DEFAULT_HYDRATION_TIMEOUT_MS = 1500;

export interface BootstrapRuntimeOptions {
  readonly store?: OrientationStore;
  readonly readOrientation?: () => Orientation;
  readonly onReady?: (() => PromiseLike<unknown>) | undefined;
  readonly recalculate?: () => Promise<void>;
  readonly hydrationTimeoutMs?: number;
}

function defaultOnReady(): (() => PromiseLike<unknown>) | undefined {
  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    return () => Office.onReady();
  }
  return undefined;
}

function defaultRecalculate(): Promise<void> {
  if (typeof Excel !== "undefined" && typeof Excel.run === "function") {
    return recalculateWorkbook();
  }
  return Promise.resolve();
}

function formatRecalculateError(reason: unknown): string {
  if (reason instanceof Error && reason.message.length > 0) {
    return reason.message;
  }
  if (typeof reason === "string" && reason.length > 0) {
    return reason;
  }
  return "Unknown error.";
}

/**
 * Hydrates persisted orientation into the Zustand store once `Office.onReady()` completes.
 *
 * Why bound `Office.onReady()` with a fallback timeout:
 * In Excel on the Web, evaluating custom functions while the Task Pane is closed can leave
 * `Office.onReady()` pending until the pane is opened. Falling back to `readPersistedOrientation()`
 * (mirrored `localStorage` -> `'row'`) after `hydrationTimeoutMs` prevents an indefinite `#BUSY!`
 * deadlock while still reconciling `Office.context.document.settings` (and triggering a workbook
 * recalculation if orientation changed) when `Office.onReady()` resolves later before a user toggle.
 */
export function bootstrapRuntime(
  options: BootstrapRuntimeOptions = {},
): Promise<void> {
  const store = options.store ?? orientationStore;
  const readOrientation = options.readOrientation ?? readPersistedOrientation;
  const onReady = "onReady" in options ? options.onReady : defaultOnReady();
  const recalculate = options.recalculate ?? defaultRecalculate;
  const hydrationTimeoutMs =
    options.hydrationTimeoutMs ?? DEFAULT_HYDRATION_TIMEOUT_MS;

  let hydrating = false;
  let externallyMutated = false;

  const applyHydratedOrientation = (): void => {
    if (externallyMutated) {
      return;
    }
    const hydrated = readOrientation();
    hydrating = true;
    try {
      store.getState().setOrientation(hydrated);
    } finally {
      hydrating = false;
    }
  };

  if (!onReady) {
    applyHydratedOrientation();
    return Promise.resolve();
  }

  return new Promise<void>((resolve) => {
    let settled = false;
    const unsubscribe = store.subscribe(() => {
      if (!hydrating) {
        externallyMutated = true;
      }
    });

    const finishBootstrap = (): void => {
      if (settled) {
        return;
      }
      settled = true;
      applyHydratedOrientation();
      resolve();
    };

    const timeoutId = setTimeout(() => {
      finishBootstrap();
    }, hydrationTimeoutMs);

    try {
      Promise.resolve(onReady()).then(
        () => {
          clearTimeout(timeoutId);
          if (!settled) {
            unsubscribe();
            finishBootstrap();
            return;
          }

          const previous = store.getState().orientation;
          applyHydratedOrientation();

          if (!externallyMutated && store.getState().orientation !== previous) {
            hydrating = true;
            try {
              store
                .getState()
                .beginOrientationSync(store.getState().orientation);
            } finally {
              hydrating = false;
            }

            let recalcPromise: Promise<void>;
            try {
              recalcPromise = Promise.resolve(recalculate());
            } catch (error: unknown) {
              recalcPromise = Promise.reject(error);
            }

            recalcPromise.then(
              () => {
                unsubscribe();
                if (!externallyMutated) {
                  store.getState().finishOrientationSync(null);
                }
              },
              (reason: unknown) => {
                unsubscribe();
                if (!externallyMutated) {
                  store
                    .getState()
                    .finishOrientationSync(
                      `Failed to recalculate workbook: ${formatRecalculateError(reason)}`,
                    );
                }
              },
            );
            return;
          }

          unsubscribe();
        },
        () => {
          clearTimeout(timeoutId);
          unsubscribe();
          finishBootstrap();
        },
      );
    } catch {
      clearTimeout(timeoutId);
      unsubscribe();
      finishBootstrap();
    }
  });
}

export const runtimeReady: Promise<void> = bootstrapRuntime();
