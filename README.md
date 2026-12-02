# Velixo Excel Add-in — `TESTVELIXO.FACTORIALROW`

Excel Custom Function and Task Pane add-in implementing `=TESTVELIXO.FACTORIALROW(N)` inside an Office.js Shared Runtime (`SharedRuntime 1.1`), built with strict TypeScript, Webpack 5, React 19, and `zustand/vanilla`.

---

## 1. Overview & Implemented Scope

### Core Deliverable
- **`=TESTVELIXO.FACTORIALROW(N)` (`TESTVELIXO` namespace):** Validates integer `0 <= N <= 500` (normalizing `-0` to `0`) and returns `[0!, 1!, ..., N!]` as a 2D dynamic spill array (`1 × (N + 1)` horizontal row by default). Negative, fractional, non-numeric, or `N > 500` inputs return `#NUM!` (`CustomFunctions.ErrorCode.invalidNumber`).
- **Strict TypeScript:** Enforced via `strict: true` and `noUncheckedIndexedAccess: true` with zero `any`, `@ts-ignore`, or `as` casts across `src/`.

### Implemented Optional Features (All 5)
1. **Task Pane Orientation Toggle & Live Recalculation:** Accessible React 19 + `zustand/vanilla` Task Pane (**Home → Velixo → Factorial Options**) with `Row` / `Column` radio controls, polite recalculation status, inline error alert with **Retry**, and live workbook re-spill via `Excel.CalculationType.fullRebuild`.
2. **Persistence Across Reloads:** Saves the selected orientation to workbook-scoped `Office.context.document.settings` with a document-URL-scoped `localStorage` fallback, preserving orientation across Excel on the Web reloads even when the Task Pane stays closed.
3. **Single-Calculation `BigInt` Prefix Cache:** Monotonic prefix cache (`createFactorialEngine`) multiplies and formats each `k!` (`1 <= k <= 500`) at most once per runtime session, serving subsequent smaller or larger `N` calls from cached prefixes.
4. **Exact Precision up to `N = 500`:** Iterative native `BigInt` calculation returns `number` for `0!`–`17!` and exact base-10 decimal `string` values for `18!`–`500!` (`500!` has 1,135 digits), avoiding Excel's 15-significant-digit truncation.
5. **Dedicated Web Worker Offload:** Lazily instantiated singleton Web Worker (`src/worker/factorial.worker.ts`) isolates `BigInt` arithmetic and cache ownership off the Shared Runtime UI thread.

---

## 2. Prerequisites, Scripts & Excel on the Web Side-Loading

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
5. Enter `=TESTVELIXO.FACTORIALROW(20)` or `=TESTVELIXO.FACTORIALROW(500)` in any worksheet cell. Open the Task Pane via **Home → Velixo → Factorial Options** to toggle between `Row` and `Column` spilling.

> **Why Chromium Private Network Access (PNA) is configured:** Excel on the Web runs on a public origin (`*.officeapps.live.com`) while requesting `/functions.json` and `/taskpane.js` from loopback (`https://localhost:3000`). Chromium sends CORS + PNA `OPTIONS` preflight requests (`Access-Control-Request-Private-Network: true`). `webpack.config.cjs` attaches `Access-Control-Allow-Private-Network: true` alongside CORS headers and registers a dedicated middleware returning `204 No Content` on `OPTIONS` (because `webpack-dev-middleware` only handles `GET`/`HEAD` and otherwise falls through to `404`).

---

## 3. Architecture & Key Engineering Decisions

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

### `N + 1` Spill Cells (`[0!, 1!, ..., N!]`)
The specification lists the sequence `[0!, 1!, 2!, 3!, ..., N!]` immediately before referring to "a spill range of N cells" (contrasting dynamic multi-cell spilling against returning a single comma-delimited string). Because `0!` through `N!` is inclusive of `0! = 1`, the sequence contains `N + 1` values (`[[1]]` when `N = 0`, 6 cells when `N = 5`, and 501 cells when `N = 500`). `shapeSpillMatrix` always returns a rectangular 2D matrix: `1 × (N + 1)` for `"row"` and `(N + 1) × 1` for `"column"`.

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
- **Persistence precedence & workbook isolation:** `readPersistedOrientation` checks `Office.context.document.settings` first (defaulting corrupt workbook values directly to `'row'`), falls back to `localStorage` scoped by `Office.context.document.url` (`velixo.factorialRow.orientation:<url>`, wrapped in `try/catch` for sandboxed iframe `SecurityError`) when `document.settings` is unset or unavailable, and defaults to `'row'`.
- **Non-volatile recalculation:** Orientation toggles execute `persistOrientation` and `recalculateWorkbook` concurrently via `Promise.allSettled` (guarded by a monotonic `operationId` for rapid clicks) and run `context.workbook.application.calculate(Excel.CalculationType.fullRebuild)` inside `Excel.run({ delayForCellEdit: true }, ...)`. `fullRebuild` re-evaluates existing `FACTORIALROW` cells without marking the function `@volatile` (which would recalculate on unrelated edits) and unlike `CalculationType.full` (which skips clean non-volatile custom functions), while `delayForCellEdit: true` avoids `InvalidOperationInCellEditMode` during active cell edits.

---

## 4. AI Usage Disclosure

I defined the architecture, domain invariants (`17!` precision cutover, single-owner Worker `BigInt` prefix cache, Shared Runtime hydration lifecycle, and `fullRebuild` recalculation strategy), and test boundaries up front. I used AI coding assistance as an implementation accelerator for project scaffolding, Webpack/manifest configuration, and unit test expansion, reviewing generated diffs and emitted `dist/` bundles manually and verifying behavior live in Excel on the Web.

Concrete AI-generated deficiencies I identified and corrected during review and iteration:
- **Wrapper over-abstraction:** Stripped AI-generated proxy boilerplate (`ExcelHostLike` interfaces and pass-through `Worker`/`self` setter adapters) down to direct `Excel.run` calls and contravariant DOM `Worker` port types (`this: never`).
- **Loader-injected `CustomFunctions.associate` crash:** Inspecting `dist/taskpane.js` showed `custom-functions-metadata-plugin`'s loader appended an unguarded `CustomFunctions.associate` call that threw `ReferenceError` when opening `taskpane.html` in a standalone browser for HTTPS certificate trust and double-registered inside Excel. I replaced it with a small `generateCustomFunctionsMetadata` asset plugin.
- **Late-hydration workbook desync:** When `Office.onReady()` resolved after the `1500ms` timeout on cold reload and hydrated a non-default orientation, the initial bootstrap updated Zustand without calling `recalculateWorkbook()`, leaving spilled cells out of sync with the Task Pane.
- **Cross-workbook `localStorage` leakage:** Scoped the `localStorage` fallback key by `Office.context.document.url` so multiple open workbooks on the same origin cannot leak orientation state across files.
- **SSR-only UI tests:** Replaced static `renderToStaticMarkup` HTML string checks in `App.test.tsx` with interactive `happy-dom` (`createRoot` + `act`) tests covering radio clicks, async recalculating state, and `Retry` recovery.
