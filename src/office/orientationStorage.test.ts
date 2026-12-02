import { afterEach, describe, expect, it } from "vitest";
import {
  type DocumentSettingsLike,
  type DocumentSettingsResultLike,
  type LocalStorageLike,
  ORIENTATION_STORAGE_KEY,
  isOrientation,
  persistOrientation,
  readPersistedOrientation,
} from "./orientationStorage";

function createFakeDocumentSettings(options?: {
  readonly initial?: unknown;
  readonly saveResult?: DocumentSettingsResultLike;
}): {
  readonly settings: DocumentSettingsLike;
  readonly getRaw: () => unknown;
  readonly getSaveCount: () => number;
} {
  let stored: unknown = options?.initial;
  let saveCount = 0;
  const saveResult: DocumentSettingsResultLike = options?.saveResult ?? {
    status: "succeeded",
  };

  return {
    getRaw: () => stored,
    getSaveCount: () => saveCount,
    settings: {
      get(name: string): unknown {
        return name === ORIENTATION_STORAGE_KEY ? stored : undefined;
      },
      set(name: string, value: string): void {
        if (name === ORIENTATION_STORAGE_KEY) {
          stored = value;
        }
      },
      saveAsync(callback: (result: DocumentSettingsResultLike) => void): void {
        saveCount += 1;
        queueMicrotask(() => {
          callback(saveResult);
        });
      },
    },
  };
}

function createFakeLocalStorage(initial?: string | null): {
  readonly storage: LocalStorageLike;
  readonly getRaw: (key?: string) => string | null;
} {
  const entries = new Map<string, string>();
  if (typeof initial === "string") {
    entries.set(ORIENTATION_STORAGE_KEY, initial);
  }

  return {
    getRaw: (key = ORIENTATION_STORAGE_KEY) => entries.get(key) ?? null,
    storage: {
      getItem(key: string): string | null {
        return entries.get(key) ?? null;
      },
      setItem(key: string, value: string): void {
        entries.set(key, value);
      },
    },
  };
}

describe("orientationStorage", () => {
  const originalLocalStorageDescriptor = Object.getOwnPropertyDescriptor(
    globalThis,
    "localStorage",
  );

  afterEach(() => {
    if (originalLocalStorageDescriptor) {
      Object.defineProperty(
        globalThis,
        "localStorage",
        originalLocalStorageDescriptor,
      );
    } else {
      Reflect.deleteProperty(globalThis, "localStorage");
    }
  });

  it("validates strictly 'row' | 'column'", () => {
    expect(isOrientation("row")).toBe(true);
    expect(isOrientation("column")).toBe(true);
    expect(isOrientation("ROW")).toBe(false);
    expect(isOrientation("diagonal")).toBe(false);
    expect(isOrientation("")).toBe(false);
    expect(isOrientation(null)).toBe(false);
    expect(isOrientation(undefined)).toBe(false);
  });

  it("gives document.settings strict read precedence over localStorage", () => {
    const docColumn = createFakeDocumentSettings({ initial: "column" });
    const localRow = createFakeLocalStorage("row");
    expect(
      readPersistedOrientation({
        getDocumentSettings: () => docColumn.settings,
        getLocalStorage: () => localRow.storage,
      }),
    ).toBe("column");

    const docRow = createFakeDocumentSettings({ initial: "row" });
    const localColumn = createFakeLocalStorage("column");
    expect(
      readPersistedOrientation({
        getDocumentSettings: () => docRow.settings,
        getLocalStorage: () => localColumn.storage,
      }),
    ).toBe("row");
  });

  it("falls back to localStorage when document.settings is unset or unavailable", () => {
    const docNull = createFakeDocumentSettings({ initial: null });
    const docUndefined = createFakeDocumentSettings({ initial: undefined });
    const localColumn = createFakeLocalStorage("column");

    expect(
      readPersistedOrientation({
        getDocumentSettings: () => docNull.settings,
        getLocalStorage: () => localColumn.storage,
      }),
    ).toBe("column");

    expect(
      readPersistedOrientation({
        getDocumentSettings: () => docUndefined.settings,
        getLocalStorage: () => localColumn.storage,
      }),
    ).toBe("column");

    expect(
      readPersistedOrientation({
        getDocumentSettings: () => undefined,
        getLocalStorage: () => localColumn.storage,
      }),
    ).toBe("column");

    expect(
      readPersistedOrientation({
        getDocumentSettings: () => {
          throw new Error("Office context not ready");
        },
        getLocalStorage: () => localColumn.storage,
      }),
    ).toBe("column");
  });

  it("defaults safely to 'row' when persisted values are corrupt or missing", () => {
    const docCorrupt = createFakeDocumentSettings({ initial: "diagonal" });
    const localColumn = createFakeLocalStorage("column");

    // Corrupt workbook setting defaults to 'row' rather than leaking another workbook's localStorage.
    expect(
      readPersistedOrientation({
        getDocumentSettings: () => docCorrupt.settings,
        getLocalStorage: () => localColumn.storage,
      }),
    ).toBe("row");

    const docUnset = createFakeDocumentSettings({ initial: null });
    const localCorrupt = createFakeLocalStorage("vertical");
    expect(
      readPersistedOrientation({
        getDocumentSettings: () => docUnset.settings,
        getLocalStorage: () => localCorrupt.storage,
      }),
    ).toBe("row");

    const localEmpty = createFakeLocalStorage(null);
    expect(
      readPersistedOrientation({
        getDocumentSettings: () => undefined,
        getLocalStorage: () => localEmpty.storage,
      }),
    ).toBe("row");
  });

  it("does not crash when localStorage getter or methods throw SecurityError", async () => {
    Object.defineProperty(globalThis, "localStorage", {
      configurable: true,
      get(): never {
        const error = new Error(
          "Failed to read the 'localStorage' property from 'Window': Access is denied.",
        );
        error.name = "SecurityError";
        throw error;
      },
    });

    expect(readPersistedOrientation()).toBe("row");

    const doc = createFakeDocumentSettings();
    await expect(
      persistOrientation("column", {
        getDocumentSettings: () => doc.settings,
      }),
    ).resolves.toBeUndefined();
    expect(doc.getRaw()).toBe("column");
    expect(doc.getSaveCount()).toBe(1);

    const throwingMethodsStorage: LocalStorageLike = {
      getItem(): never {
        const error = new Error("SecurityError on getItem");
        error.name = "SecurityError";
        throw error;
      },
      setItem(): never {
        const error = new Error("SecurityError on setItem");
        error.name = "SecurityError";
        throw error;
      },
    };

    expect(
      readPersistedOrientation({
        getDocumentSettings: () => undefined,
        getLocalStorage: () => throwingMethodsStorage,
      }),
    ).toBe("row");

    await expect(
      persistOrientation("column", {
        getDocumentSettings: () => undefined,
        getLocalStorage: () => throwingMethodsStorage,
      }),
    ).resolves.toBeUndefined();
  });

  it("writes to document.settings + saveAsync() and mirrors to localStorage", async () => {
    const doc = createFakeDocumentSettings({ initial: "row" });
    const local = createFakeLocalStorage("row");

    await persistOrientation("column", {
      getDocumentSettings: () => doc.settings,
      getLocalStorage: () => local.storage,
    });

    expect(doc.getRaw()).toBe("column");
    expect(doc.getSaveCount()).toBe(1);
    expect(local.getRaw()).toBe("column");
  });

  it("surfaces saveAsync failure while still mirroring to localStorage", async () => {
    const docFailing = createFakeDocumentSettings({
      initial: "row",
      saveResult: {
        status: "failed",
        error: { message: "Workbook is read-only." },
      },
    });
    const local = createFakeLocalStorage("row");

    await expect(
      persistOrientation("column", {
        getDocumentSettings: () => docFailing.settings,
        getLocalStorage: () => local.storage,
      }),
    ).rejects.toThrow("Workbook is read-only.");

    expect(local.getRaw()).toBe("column");
  });

  it("isolates localStorage fallback per workbook URL and falls back to base key when URL is unavailable", async () => {
    const sharedStorage = createFakeLocalStorage();
    const bookAUrl = "https://onedrive.live.com/BookA.xlsx";
    const bookBUrl = "https://onedrive.live.com/BookB.xlsx";

    const bookADoc = createFakeDocumentSettings({
      initial: null,
      saveResult: { status: "failed", error: { message: "Read-only workbook" } },
    });
    await expect(
      persistOrientation("column", {
        getDocumentSettings: () => bookADoc.settings,
        getDocumentUrl: () => `  ${bookAUrl}  `,
        getLocalStorage: () => sharedStorage.storage,
      }),
    ).rejects.toThrow("Read-only workbook");

    expect(sharedStorage.getRaw(`${ORIENTATION_STORAGE_KEY}:${bookAUrl}`)).toBe(
      "column",
    );
    expect(sharedStorage.getRaw(ORIENTATION_STORAGE_KEY)).toBeNull();

    // Workbook A's read-only reload recovers its own URL-scoped fallback.
    const bookAReloadSettings = createFakeDocumentSettings({ initial: null });
    expect(
      readPersistedOrientation({
        getDocumentSettings: () => bookAReloadSettings.settings,
        getDocumentUrl: () => bookAUrl,
        getLocalStorage: () => sharedStorage.storage,
      }),
    ).toBe("column");

    // Untouched Workbook B does not inherit Workbook A's setting.
    const bookBSettings = createFakeDocumentSettings({ initial: null });
    expect(
      readPersistedOrientation({
        getDocumentSettings: () => bookBSettings.settings,
        getDocumentUrl: () => bookBUrl,
        getLocalStorage: () => sharedStorage.storage,
      }),
    ).toBe("row");

    // Blank, whitespace, or throwing getDocumentUrl uses the unscoped base key cleanly.
    await persistOrientation("column", {
      getDocumentSettings: () => undefined,
      getDocumentUrl: () => "   ",
      getLocalStorage: () => sharedStorage.storage,
    });
    expect(sharedStorage.getRaw(ORIENTATION_STORAGE_KEY)).toBe("column");

    expect(
      readPersistedOrientation({
        getDocumentSettings: () => undefined,
        getDocumentUrl: () => {
          throw new Error("Document URL unavailable");
        },
        getLocalStorage: () => sharedStorage.storage,
      }),
    ).toBe("column");
  });
});
