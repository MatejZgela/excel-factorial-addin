import { useStore } from "zustand";
import type { Orientation } from "../domain/spill";
import {
  orientationController,
  type OrientationController,
} from "../office/orientationController";
import {
  orientationStore,
  type OrientationStore,
} from "../state/orientationStore";

export interface AppProps {
  readonly store?: OrientationStore;
  readonly controller?: Pick<OrientationController, "selectOrientation" | "retry">;
}

interface OrientationOption {
  readonly value: Orientation;
  readonly label: string;
  readonly hint: string;
}

const ORIENTATION_OPTIONS: readonly OrientationOption[] = [
  {
    value: "row",
    label: "Row",
    hint: "Horizontal — 1 × (N + 1) across columns",
  },
  {
    value: "column",
    label: "Column",
    hint: "Vertical — (N + 1) × 1 down rows",
  },
];

export function App({
  store = orientationStore,
  controller = orientationController,
}: AppProps) {
  const orientation = useStore(store, (state) => state.orientation);
  const isRecalculating = useStore(store, (state) => state.isRecalculating);
  const error = useStore(store, (state) => state.error);

  const handleChange = (nextOrientation: Orientation): void => {
    void controller.selectOrientation(nextOrientation);
  };

  return (
    <main className="taskpane">
      <header className="taskpane__header">
        <span className="taskpane__badge">TESTVELIXO</span>
        <h1 className="taskpane__title">Factorial Row</h1>
        <p className="taskpane__description">
          <code>=TESTVELIXO.FACTORIALROW(N)</code> spills <code>0!</code>{" "}
          through <code>N!</code> (<code>N + 1</code> values for integer{" "}
          <code>0 &lt;= N &lt;= 500</code>). Values from <code>18!</code>{" "}
          onward are returned as exact text to prevent Excel 15-digit
          truncation.
        </p>
      </header>

      <fieldset className="orientation-group" aria-busy={isRecalculating}>
        <legend className="orientation-group__legend">Spill Orientation</legend>
        {ORIENTATION_OPTIONS.map((option) => {
          const isSelected = orientation === option.value;
          return (
            <label
              key={option.value}
              className={
                isSelected
                  ? "orientation-option orientation-option--selected"
                  : "orientation-option"
              }
            >
              <input
                type="radio"
                name="spill-orientation"
                value={option.value}
                checked={isSelected}
                onChange={() => handleChange(option.value)}
                className="orientation-option__input"
              />
              <span className="orientation-option__text">
                <span className="orientation-option__label">
                  {option.label}
                </span>
                <span className="orientation-option__hint">{option.hint}</span>
              </span>
            </label>
          );
        })}
      </fieldset>

      <p className="taskpane__status" role="status" aria-live="polite">
        {isRecalculating ? (
          <>
            <span className="taskpane__spinner" aria-hidden="true" />
            <span>Recalculating workbook formulas…</span>
          </>
        ) : (
          <span>
            Active spill:{" "}
            {orientation === "row" ? "Row (horizontal)" : "Column (vertical)"}
          </span>
        )}
      </p>

      {error !== null && (
        <div className="taskpane__error" role="alert">
          <p className="taskpane__error-message">{error}</p>
          <button
            type="button"
            className="taskpane__retry"
            onClick={() => {
              void controller.retry();
            }}
          >
            Retry
          </button>
        </div>
      )}
    </main>
  );
}
