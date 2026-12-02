// @vitest-environment happy-dom
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { createOrientationController } from "../office/orientationController";
import { createOrientationStore } from "../state/orientationStore";
import { App } from "./App";

function createDeferred(): {
  readonly promise: Promise<void>;
  readonly resolve: () => void;
  readonly reject: (reason: unknown) => void;
} {
  let resolveFn = (): void => { };
  let rejectFn = (_reason: unknown): void => { };
  const promise = new Promise<void>((resolve, reject) => {
    resolveFn = resolve;
    rejectFn = reject;
  });
  return { promise, resolve: resolveFn, reject: rejectFn };
}

function getRadioInput(
  container: HTMLElement,
  value: "row" | "column",
): HTMLInputElement {
  const input = container.querySelector(
    `input[name="spill-orientation"][value="${value}"]`,
  );
  if (!(input instanceof HTMLInputElement)) {
    throw new Error(`Expected radio input for orientation "${value}"`);
  }
  return input;
}

function getRetryButton(container: HTMLElement): HTMLButtonElement {
  const button = container.querySelector("button.taskpane__retry");
  if (!(button instanceof HTMLButtonElement)) {
    throw new Error("Expected Retry button to be rendered");
  }
  return button;
}

describe("Task Pane App", () => {
  let container: HTMLDivElement | null = null;
  let root: Root | null = null;

  beforeEach(() => {
    Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
    container = document.createElement("div");
    document.body.appendChild(container);
    root = createRoot(container);
  });

  afterEach(async () => {
    if (root) {
      const mountedRoot = root;
      await act(async () => {
        mountedRoot.unmount();
      });
    }
    root = null;
    container?.remove();
    container = null;
    Reflect.deleteProperty(globalThis, "IS_REACT_ACT_ENVIRONMENT");
  });

  it("renders title, TESTVELIXO.FACTORIALROW(N) description, and active Row radio by default", async () => {
    const store = createOrientationStore("row");
    const controller = createOrientationController({
      store,
      persist: async () => { },
      recalculate: async () => { },
    });

    if (!root || !container) {
      throw new Error("Expected mounted test root");
    }
    const mountedRoot = root;

    await act(async () => {
      mountedRoot.render(<App store={store} controller={controller} />);
    });

    expect(container.textContent).toContain("Factorial Row");
    expect(container.textContent).toContain("=TESTVELIXO.FACTORIALROW(N)");
    expect(getRadioInput(container, "row").checked).toBe(true);
    expect(getRadioInput(container, "column").checked).toBe(false);
    expect(container.textContent).toContain("Active spill: Row (horizontal)");
    expect(container.querySelector('[role="alert"]')).toBeNull();
  });

  it("handles interactive Column/Row radio clicks and reflects live Zustand recalculating transitions", async () => {
    const store = createOrientationStore("row");
    const recalcDeferred = createDeferred();
    const persisted: string[] = [];
    let recalcCalls = 0;

    const controller = createOrientationController({
      store,
      persist: async (orientation) => {
        persisted.push(orientation);
      },
      recalculate: async () => {
        recalcCalls += 1;
        await recalcDeferred.promise;
      },
    });

    if (!root || !container) {
      throw new Error("Expected mounted test root");
    }
    const mountedRoot = root;
    const mountedContainer = container;

    await act(async () => {
      mountedRoot.render(<App store={store} controller={controller} />);
    });

    const columnRadio = getRadioInput(mountedContainer, "column");
    await act(async () => {
      columnRadio.click();
    });

    const fieldset = mountedContainer.querySelector("fieldset");
    expect(fieldset?.getAttribute("aria-busy")).toBe("true");
    expect(mountedContainer.textContent).toContain("Recalculating workbook formulas…");
    expect(getRadioInput(mountedContainer, "column").checked).toBe(true);
    expect(getRadioInput(mountedContainer, "row").checked).toBe(false);
    expect(persisted).toEqual(["column"]);
    expect(recalcCalls).toBe(1);

    await act(async () => {
      recalcDeferred.resolve();
      await recalcDeferred.promise;
    });

    expect(fieldset?.getAttribute("aria-busy")).toBe("false");
    expect(mountedContainer.textContent).toContain("Active spill: Column (vertical)");
    expect(mountedContainer.querySelector('[role="alert"]')).toBeNull();

    await act(async () => {
      getRadioInput(mountedContainer, "row").click();
    });

    expect(persisted).toEqual(["column", "row"]);
    expect(recalcCalls).toBe(2);
    expect(getRadioInput(mountedContainer, "row").checked).toBe(true);
    expect(mountedContainer.textContent).toContain("Active spill: Row (horizontal)");
  });

  it("renders an inline role=alert banner on sync failure and recovers when clicking Retry", async () => {
    const store = createOrientationStore("row");
    let shouldFail = true;
    let retryableCalls = 0;

    const controller = createOrientationController({
      store,
      persist: async () => { },
      recalculate: async () => {
        retryableCalls += 1;
        if (shouldFail) {
          throw new Error("Network lost.");
        }
      },
    });

    if (!root || !container) {
      throw new Error("Expected mounted test root");
    }
    const mountedRoot = root;
    const mountedContainer = container;

    await act(async () => {
      mountedRoot.render(<App store={store} controller={controller} />);
    });

    await act(async () => {
      getRadioInput(mountedContainer, "column").click();
    });

    const alert = mountedContainer.querySelector('[role="alert"]');
    expect(alert).not.toBeNull();
    expect(alert?.textContent).toContain(
      "Failed to recalculate workbook: Network lost.",
    );
    expect(getRadioInput(mountedContainer, "column").checked).toBe(true);
    expect(mountedContainer.textContent).toContain("Active spill: Column (vertical)");

    shouldFail = false;
    await act(async () => {
      getRetryButton(mountedContainer).click();
    });

    expect(retryableCalls).toBe(2);
    expect(mountedContainer.querySelector('[role="alert"]')).toBeNull();
    expect(mountedContainer.textContent).toContain("Active spill: Column (vertical)");
  });
});
