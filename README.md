# Excel Factorial Row — `BIGMATH.FACTORIALROW`

An Office.js Shared Runtime (`SharedRuntime 1.1`) Excel Add-in that adds `=BIGMATH.FACTORIALROW(N)`—a dynamic-array custom function that computes exact factorials from `0!` through `N!` up to `N = 500`, backed by a Dedicated Web Worker `BigInt` prefix cache and a React 19 Task Pane for live Row/Column spill orientation control.

Excel's built-in `FACT(N)` overflows to `#NUM!` above `170!`, loses precision past 15 significant digits (`21!` already truncates), and returns a single value instead of a spilled sequence. This add-in solves all three constraints while keeping computation off the UI thread.

---

## Features

- **Dynamic array custom function (`=BIGMATH.FACTORIALROW(N)`):** Validates integer `0 <= N <= 500` (normalizing `-0` to `0`) and returns `[0!, 1!, ..., N!]` (`N + 1` values) as a 2D dynamic spill range (`1 × (N + 1)` horizontal row by default). Negative, fractional, non-numeric, or `N > 500` inputs return `#NUM!` (`CustomFunctions.ErrorCode.invalidNumber`).
- **Exact precision up to `N = 500`:** Iterative native `BigInt` arithmetic returns `number` for `0!`–`17!` and exact base-10 decimal `string` values for `18!`–`500!` (`500!` has 1,135 digits), preventing Excel's 15-significant-digit truncation.
- **Single-calculation `BigInt` prefix cache in a Dedicated Web Worker:** A lazily instantiated singleton Web Worker (`src/worker/factorial.worker.ts`) owns a monotonic prefix cache (`createFactorialEngine`) so each `k!` (`1 <= k <= 500`) is multiplied and formatted at most once per session without blocking the UI thread.
- **Task Pane orientation toggle & live recalculation:** Accessible React 19 + `zustand/vanilla` Task Pane (**Home → BigMath → Factorial Options**) with `Row` / `Column` radio controls, polite recalculation status, inline error banner with **Retry**, and live worksheet re-spill via `Excel.CalculationType.fullRebuild`.
- **Per-workbook reload persistence:** Saves orientation in workbook-scoped `Office.context.document.settings` with a document-URL-scoped `localStorage` fallback so orientation survives Excel on the Web reloads even when the Task Pane stays closed.
- **Strict TypeScript:** Built with `strict: true` and `noUncheckedIndexedAccess: true` and zero `any`, `@ts-ignore`, or `as` casts across `src/`.

---

## Prerequisites, Scripts & Side-Loading in Excel on the Web

### Prerequisites
- **Node.js 22+** and **npm**
- **Microsoft Edge** or **Google Chrome**
- **Microsoft account** with access to Microsoft Excel on the Web

### Scripts
| Command | Purpose |
| :--- | :--- |
| `npm ci` | Install locked dependencies cleanly. |
| `npm run typecheck` | Run `tsc --noEmit` strict type checking. |
| `npm test` | Run all 74 Vitest unit and `happy-dom` UI tests across 7 suites (`vitest run`). |
| `npm run build` | Emit production bundle to `dist/` (`taskpane.html`, `taskpane.js`, `factorial.worker.<hash>.js`, `functions.json`, icons) offline without touching OS certificates. |
| `npm start` / `npm run dev-server` | Start the local HTTPS Webpack dev server at `https://localhost:3000`. |
| `npm run validate` | Validate `manifest.xml` via `office-addin-manifest validate manifest.xml` (contacts Microsoft's online validation service; requires internet access). |

### Side-Loading `manifest.xml` in Excel on the Web
1. Install dependencies and trust the local Office development CA certificate once:
   ```bash
   npm ci
   npx office-addin-dev-certs install
   ```
2. Start the HTTPS dev server on `https://localhost:3000`:
   ```bash
   npm start
   ```
3. Open `https://localhost:3000/taskpane.html` once directly in Chrome or Edge to verify (or accept) the local `office-addin-dev-certs` HTTPS certificate and confirm the Task Pane renders without TLS warnings. If the browser does not trust `https://localhost:3000`, Excel on the Web will silently block `/functions.json` and `/taskpane.js` and evaluate formulas to `#NAME?` or `#BUSY!`.
4. Open a blank workbook in Excel on the Web, navigate to **Home → Add-ins → More Add-ins → MY ADD-INS → Upload My Add-in** (or **Insert → Add-ins → Upload My Add-in**), select `manifest.xml`, and click **Upload**.
5. Enter `=BIGMATH.FACTORIALROW(20)` or `=BIGMATH.FACTORIALROW(500)` in any worksheet cell. Open the Task Pane via **Home → BigMath → Factorial Options** to toggle between `Row` and `Column` spilling.

> **Why Chromium Private Network Access (PNA) is configured:** Excel on the Web runs on a public origin (`*.officeapps.live.com`) while requesting `/functions.json` and `/taskpane.js` from loopback (`https://localhost:3000`). Chromium sends CORS + PNA `OPTIONS` preflight requests (`Access-Control-Request-Private-Network: true`). `webpack.config.cjs` attaches `Access-Control-Allow-Private-Network: true` alongside CORS headers and registers a dedicated middleware returning `204 No Content` on `OPTIONS` (because `webpack-dev-middleware` only handles `GET`/`HEAD` and otherwise falls through to `404`).

---

## Architecture & Design Notes

```text
src/
├── domain/       # Pure host-agnostic validation, BigInt factorial engine & 2D spill shaping
├── worker/       # Typed message protocol, Dedicated Worker entry & concurrency-safe client
├── state/        # React-free zustand/vanilla orientation store
├── office/       # Document settings + URL-scoped localStorage adapter & fullRebuild controller
├── runtime/      # Bounded Shared Runtime hydration bootstrap & late Office.onReady() sync
├── functions/    # FACTORIALROW custom function boundary & CustomFunctions.Error mapping
├── taskpane/     # Accessible React 19 Task Pane UI & styles
└── index.tsx     # Synchronous CustomFunctions.associate registration & Task Pane mount
```

### Layered Separation Without Overengineering
`src/domain/` (`validation.ts`, `factorial.ts`, `spill.ts`) has zero imports or globals from `Office`, `Excel`, `CustomFunctions`, `Worker`, `window`, `localStorage`, `react`, or `zustand`, so domain logic runs directly in Node/Vitest in milliseconds. Surrounding adapters stay thin: `orientationStore.ts` uses `zustand/vanilla` (`createStore`) so non-UI modules stay React-free; `protocol.ts` types `WorkerLike` and `FactorialWorkerHost` with contravariant event handlers (`this: never`) so native DOM `Worker` and `DedicatedWorkerGlobalScope` (`self`) satisfy the same contract as Node test doubles without wrapper adapters; and `orientationController.ts` calls `Excel.run` directly without proxy layers or type casts.

### Inclusive `0!..N!` Spill Shape (`N + 1` Cells)
Because the sequence starts at `0! = 1` and includes `N!`, `=BIGMATH.FACTORIALROW(N)` returns `N + 1` values (`[[1]]` when `N = 0`, 6 cells when `N = 5`, and 501 cells when `N = 500`). `shapeSpillMatrix` always produces a rectangular 2D matrix: `1 × (N + 1)` for `"row"` and `(N + 1) × 1` for `"column"`.

### Excel 15-Digit Precision Boundary (`17!` vs `18!..500!`)
Excel stores numeric values as IEEE-754 doubles capped at 15 significant digits. `formatFactorialForExcel` returns `number` for `0!`–`17!` (`<= 999_999_999_999_999n`, i.e., `10^15 - 1`, where `17! = 355,687,428,096,000` is 15 digits) and exact base-10 `string` values for `18!`–`500!`:
- `18!`–`20!` end in 3–4 trailing zeros and have `<= 15` significant digits (`18! = 6,402,373,705,728,000` has 13 significant digits), so Excel would store them as numbers without losing non-zero digits while formatting them in scientific notation.
- `19!` (`121,645,100,408,832,000`) exceeds JavaScript's `Number.MAX_SAFE_INTEGER` (`9,007,199,254,740,991`).
- `21!` (`51,090,942,171,709,440,000`, 16 significant digits) is the first factorial where Excel genuinely truncates digits (`4 -> 0` at the 16th significant digit).

Cutting over to `string` at `10^15` (`18!`) keeps every returned `number` inside `Number.MAX_SAFE_INTEGER`, displays full integers without scientific notation, and stays safely ahead of the `21!` truncation boundary.

### Single-Owner Worker Prefix Cache
`factorialClient.ts` lazily spawns one Dedicated Worker (`factorial.worker.ts`) on first call so module evaluation stays synchronous and Node tests never invoke `new Worker(...)`. Inside the Worker, one `createFactorialEngine` closure owns the monotonic prefix array (`formattedCache`) and running `lastFactorial: bigint`. Because a Dedicated Worker processes messages sequentially, concurrent worksheet evaluations share one prefix cache without locks, multiplying and base-10-formatting each `k!` at most once. The Worker returns a 1D slice (`0!..N!`) and the main thread shapes it into a 2D `row` or `column` matrix via `shapeSpillMatrix`, so orientation toggles reuse cached factorials with zero recomputation or `BigInt.toString()` passes. In-flight calls correlate by `requestId`, and `onerror` / `onmessageerror` detach handlers, call `worker.terminate()`, reject pending promises, and reset `activeWorker` so later calls spawn a fresh Worker cleanly.

### Shared Runtime Lifecycle, Persistence & Recalculation
- **Guarded registration & bounded hydration:** `src/index.tsx` calls `CustomFunctions.associate("FACTORIALROW", factorialRow)` synchronously at module load (guarded by `typeof CustomFunctions !== "undefined"`), while `factorialRow` awaits `runtimeReady` before reading orientation. Because Excel on the Web can leave `Office.onReady()` pending when evaluating formulas on reload while the Task Pane is closed, `bootstrapRuntime` bounds hydration with a `1500ms` timeout (`readPersistedOrientation()`) to avoid `#BUSY!` deadlocks. If a delayed `Office.onReady()` later hydrates a different orientation from `document.settings` (before any user toggle), `bootstrapRuntime` reconciles Zustand and calls `recalculateWorkbook()` automatically so spilled cells match the stored setting.
- **Persistence precedence & workbook isolation:** `readPersistedOrientation` checks `Office.context.document.settings` first (defaulting corrupt workbook values directly to `'row'`), falls back to `localStorage` scoped by `Office.context.document.url` (`bigmath.factorialRow.orientation:<url>`, wrapped in `try/catch` for sandboxed iframe `SecurityError`) when `document.settings` is unset or unavailable, and defaults to `'row'`.
- **Non-volatile recalculation:** Orientation toggles execute `persistOrientation` and `recalculateWorkbook` concurrently via `Promise.allSettled` (guarded by a monotonic `operationId` for rapid clicks) and run `context.workbook.application.calculate(Excel.CalculationType.fullRebuild)` inside `Excel.run({ delayForCellEdit: true }, ...)`. `fullRebuild` re-evaluates existing `FACTORIALROW` cells without marking the function `@volatile` (which would recalculate on unrelated edits) and unlike `CalculationType.full` (which skips clean non-volatile custom functions), while `delayForCellEdit: true` avoids `InvalidOperationInCellEditMode` during active cell edits.
