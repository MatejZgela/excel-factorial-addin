import { createRoot } from "react-dom/client";
import { factorialRow } from "./functions/functions";
import { runtimeReady } from "./runtime/bootstrap";

// Register custom functions synchronously at module evaluation so Excel Online
// can invoke formulas immediately even before `Office.onReady()` resolves or the Task Pane opens.
if (typeof CustomFunctions !== "undefined") {
  CustomFunctions.associate("FACTORIALROW", factorialRow);
}

void runtimeReady.then(() => {
  if (typeof document === "undefined") {
    return;
  }

  const rootElement = document.getElementById("root");
  if (rootElement) {
    createRoot(rootElement).render(
      <p>Velixo Factorial Row — Shared Runtime active.</p>,
    );
  }
});
