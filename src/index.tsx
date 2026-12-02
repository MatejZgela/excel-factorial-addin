import { createRoot } from "react-dom/client";
import { factorialRow } from "./functions/functions";
import { runtimeReady } from "./runtime/bootstrap";
import { App } from "./taskpane/App";
import "./taskpane/taskpane.css";

if (typeof CustomFunctions !== "undefined") {
  CustomFunctions.associate("FACTORIALROW", factorialRow);
}

function mountTaskPane(): void {
  if (typeof document === "undefined") {
    return;
  }

  const rootElement = document.getElementById("root");
  if (rootElement) {
    createRoot(rootElement).render(<App />);
  }
}

if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
  void Office.onReady().then(async () => {
    await runtimeReady;
    mountTaskPane();
  });
} else {
  void runtimeReady.then(() => {
    mountTaskPane();
  });
}
