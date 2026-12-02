// @vitest-environment happy-dom
import { act } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

describe("src/index.tsx entrypoint", () => {
  beforeEach(() => {
    vi.resetModules();
    Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
    document.body.innerHTML = '<div id="root"></div>';
  });

  afterEach(() => {
    Reflect.deleteProperty(globalThis, "CustomFunctions");
    Reflect.deleteProperty(globalThis, "Office");
    Reflect.deleteProperty(globalThis, "IS_REACT_ACT_ENVIRONMENT");
    document.body.innerHTML = "";
  });

  it("loads and renders the Task Pane cleanly in a standalone browser when CustomFunctions and Office are undefined", async () => {
    Reflect.deleteProperty(globalThis, "CustomFunctions");
    Reflect.deleteProperty(globalThis, "Office");

    await act(async () => {
      await import("./index");
      const { runtimeReady } = await import("./runtime/bootstrap");
      await runtimeReady;
    });

    const rootEl = document.getElementById("root");
    expect(rootEl?.textContent).toContain("Factorial Row");
    expect(rootEl?.textContent).toContain("=TESTVELIXO.FACTORIALROW(N)");
    expect(rootEl?.textContent).toContain("Active spill: Row (horizontal)");
  });

  it("registers FACTORIALROW synchronously once when CustomFunctions is defined", async () => {
    const associate = vi.fn();
    Reflect.set(globalThis, "CustomFunctions", { associate });
    Reflect.deleteProperty(globalThis, "Office");

    await act(async () => {
      await import("./index");
      const { runtimeReady } = await import("./runtime/bootstrap");
      await runtimeReady;
    });

    const { factorialRow } = await import("./functions/functions");
    expect(associate).toHaveBeenCalledTimes(1);
    expect(associate).toHaveBeenCalledWith("FACTORIALROW", factorialRow);
  });
});
