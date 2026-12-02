import { createStore, type StoreApi } from "zustand/vanilla";
import type { Orientation } from "../domain/spill";

export const DEFAULT_ORIENTATION: Orientation = "row";

export interface OrientationState {
  readonly orientation: Orientation;
  readonly isRecalculating: boolean;
  readonly error: string | null;
  readonly setOrientation: (orientation: Orientation) => void;
  readonly beginOrientationSync: (orientation: Orientation) => void;
  readonly finishOrientationSync: (error?: string | null) => void;
}

export type OrientationStore = StoreApi<OrientationState>;

/**
 * Creates an isolated orientation store using `zustand/vanilla` so non-UI modules
 * (`functions.ts`, `bootstrap.ts`, and Node unit tests) stay free of React imports.
 * React Task Pane components consume `orientationStore` via `useStore(orientationStore, ...)`.
 */
export function createOrientationStore(
  initialOrientation: Orientation = DEFAULT_ORIENTATION,
): OrientationStore {
  return createStore<OrientationState>((set) => ({
    orientation: initialOrientation,
    isRecalculating: false,
    error: null,
    setOrientation: (orientation: Orientation) => {
      set({ orientation });
    },
    beginOrientationSync: (orientation: Orientation) => {
      set({ orientation, isRecalculating: true, error: null });
    },
    finishOrientationSync: (error: string | null = null) => {
      set({ isRecalculating: false, error });
    },
  }));
}

export const orientationStore: OrientationStore = createOrientationStore();
