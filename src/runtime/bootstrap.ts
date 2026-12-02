import type { Orientation } from "../domain/spill";
import { readPersistedOrientation } from "../office/orientationStorage";
import {
  orientationStore,
  type OrientationStore,
} from "../state/orientationStore";

export const DEFAULT_HYDRATION_TIMEOUT_MS = 1500;

export interface BootstrapRuntimeOptions {
  readonly store?: OrientationStore;
  readonly readOrientation?: () => Orientation;
  readonly onReady?: (() => PromiseLike<unknown>) | undefined;
  readonly hydrationTimeoutMs?: number;
}

function defaultOnReady(): (() => PromiseLike<unknown>) | undefined {
  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    return () => Office.onReady();
  }
  return undefined;
}

/**
 * Hydrates persisted orientation into the Zustand store once `Office.onReady()` completes.
 *
 * Why bound `Office.onReady()` with a fallback timeout:
 * In Excel on the Web, evaluating custom functions while the Task Pane is closed can leave
 * `Office.onReady()` pending until the pane is opened. Falling back to `readPersistedOrientation()`
 * (mirrored `localStorage` -> `'row'`) after `hydrationTimeoutMs` prevents an indefinite `#BUSY!`
 * deadlock while still reconciling `Office.context.document.settings` if `Office.onReady()`
 * resolves later before any manual user toggle.
 */
export function bootstrapRuntime(
  options: BootstrapRuntimeOptions = {},
): Promise<void> {
  const store = options.store ?? orientationStore;
  const readOrientation = options.readOrientation ?? readPersistedOrientation;
  const onReady = "onReady" in options ? options.onReady : defaultOnReady();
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
          unsubscribe();
          applyHydratedOrientation();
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
