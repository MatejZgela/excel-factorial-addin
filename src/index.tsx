import { factorialRow } from "./functions/functions";

// Register custom functions synchronously at module evaluation so Excel Online
// can invoke formulas immediately even when the Task Pane UI is closed.
if (typeof CustomFunctions !== "undefined") {
  CustomFunctions.associate("FACTORIALROW", factorialRow);
}

if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
  void Office.onReady(() => {
    const rootElement = document.getElementById("root");
    if (rootElement) {
      rootElement.textContent = "Velixo Factorial Row — Shared Runtime active.";
    }
  });
}
