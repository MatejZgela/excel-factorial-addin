import { createStore, type StoreApi } from "zustand/vanilla";
import type { Orientation } from "../domain/spill";

export const DEFAULT_ORIENTATION: Orientation = "row";

export interface OrientationState {
  readonly orientation: Orientation;
  readonly setOrientation: (orientation: Orientation) => void;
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
    setOrientation: (orientation: Orientation) => {
      set({ orientation });
    },
  }));
}

export const orientationStore: OrientationStore = createOrientationStore();
