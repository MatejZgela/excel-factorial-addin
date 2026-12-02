import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import {
  createOrientationStore,
  type OrientationStore,
} from "../state/orientationStore";
import { App } from "./App";

const noopController = {
  selectOrientation: async (): Promise<void> => { },
  retry: async (): Promise<void> => { },
};

function withLiveServerSnapshot(store: OrientationStore): OrientationStore {
  return {
    ...store,
    getInitialState: store.getState,
  };
}

describe("Task Pane App", () => {
  it("renders title, TESTVELIXO.FACTORIALROW(N) description, and active Row radio by default", () => {
    const store = createOrientationStore("row");
    const html = renderToStaticMarkup(
      <App store={withLiveServerSnapshot(store)} controller={noopController} />,
    );

    expect(html).toContain("Factorial Row");
    expect(html).toContain("=TESTVELIXO.FACTORIALROW(N)");
    expect(html).toMatch(
      /<input[^>]*checked=""[^>]*value="row"[^>]*\/>/,
    );
    expect(html).toMatch(
      /<input[^>]*name="spill-orientation"[^>]*value="column"[^>]*\/>/,
    );
    expect(html).not.toMatch(/<input[^>]*checked=""[^>]*value="column"/);
    expect(html).toContain("Active spill: Row (horizontal)");
    expect(html).not.toContain('role="alert"');
  });

  it("renders Column radio checked and polite recalculating feedback during sync", () => {
    const store = createOrientationStore("row");
    store.getState().beginOrientationSync("column");

    const html = renderToStaticMarkup(
      <App store={withLiveServerSnapshot(store)} controller={noopController} />,
    );

    expect(html).toContain('aria-busy="true"');
    expect(html).toContain("Recalculating workbook formulas…");
    expect(html).toMatch(
      /<input[^>]*checked=""[^>]*value="column"[^>]*\/>/,
    );
    expect(html).not.toMatch(/<input[^>]*checked=""[^>]*value="row"/);
    expect(html).not.toContain('role="alert"');
  });

  it("renders an inline role=alert error banner with Retry button when sync fails", () => {
    const store = createOrientationStore("row");
    store.getState().beginOrientationSync("column");
    store
      .getState()
      .finishOrientationSync("Failed to recalculate workbook: Network lost.");

    const html = renderToStaticMarkup(
      <App store={withLiveServerSnapshot(store)} controller={noopController} />,
    );

    expect(html).toContain('role="alert"');
    expect(html).toContain("Failed to recalculate workbook: Network lost.");
    expect(html).toContain(">Retry</button>");
    expect(html).toContain("Active spill: Column (vertical)");
  });
});
