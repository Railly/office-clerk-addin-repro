export type HistoryDiagnosticsKind =
  | "install"
  | "probe"
  | "call"
  | "call-error"
  | "guarded-error"
  | "simulation"
  | "office-ready"
  | "office-error"
  | "dialog"
  | "navigation"
  | "note";

export type HistoryDiagnosticsEvent = {
  id: number;
  kind: HistoryDiagnosticsKind;
  timestamp: string;
  message: string;
  href: string;
  args?: string[];
  errorName?: string;
  errorMessage?: string;
  result?: string;
  stack?: string;
  office?: {
    host?: string;
    platform?: string;
  };
};

export type HistoryDiagnosticsOptions = {
  guardReplaceState: boolean;
  simulateOfficeReject: boolean;
};

type ReplaceState = History["replaceState"];

type HistoryDiagnosticsStore = {
  events: HistoryDiagnosticsEvent[];
  nextId: number;
  originalReplaceState: ReplaceState;
  activeGuard: boolean;
  replaceStateWatchTimer?: number;
  log: (event: Omit<HistoryDiagnosticsEvent, "id" | "timestamp" | "href">) => HistoryDiagnosticsEvent;
  reset: () => void;
};

declare global {
  interface Window {
    __officeClerkHistoryDiagnostics?: HistoryDiagnosticsStore;
  }
}

const errorToFields = (error: unknown) => {
  if (error instanceof Error) {
    return {
      errorName: error.name,
      errorMessage: error.message,
      stack: error.stack
    };
  }

  return {
    errorName: "UnknownError",
    errorMessage: String(error)
  };
};

const summarizeArg = (value: unknown) => {
  if (typeof value === "string") {
    return value.length > 160 ? `${value.slice(0, 157)}...` : value;
  }

  if (value === null) {
    return "null";
  }

  if (value === undefined) {
    return "undefined";
  }

  try {
    return JSON.stringify(value);
  } catch {
    return Object.prototype.toString.call(value);
  }
};

const STORAGE_KEY = "office-clerk-addin-repro:diagnostics";
const MAX_STORED_EVENTS = 200;

const readStoredEvents = () => {
  try {
    const raw = window.sessionStorage.getItem(STORAGE_KEY);
    if (!raw) {
      return [];
    }

    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) {
      return [];
    }

    return parsed.filter((entry): entry is HistoryDiagnosticsEvent => {
      return (
        entry &&
        typeof entry.id === "number" &&
        typeof entry.kind === "string" &&
        typeof entry.timestamp === "string" &&
        typeof entry.message === "string" &&
        typeof entry.href === "string"
      );
    });
  } catch {
    return [];
  }
};

const writeStoredEvents = (events: HistoryDiagnosticsEvent[]) => {
  try {
    window.sessionStorage.setItem(STORAGE_KEY, JSON.stringify(events.slice(-MAX_STORED_EVENTS)));
  } catch {
    return;
  }
};

const createStore = (originalReplaceState: ReplaceState, activeGuard: boolean): HistoryDiagnosticsStore => {
  const storedEvents = readStoredEvents();
  const nextId = storedEvents.reduce((max, event) => Math.max(max, event.id), 0) + 1;
  const store: HistoryDiagnosticsStore = {
    events: storedEvents,
    nextId,
    originalReplaceState,
    activeGuard,
    log(event) {
      const entry = {
        id: store.nextId,
        timestamp: new Date().toISOString(),
        href: window.location.href,
        ...event
      };
      store.nextId += 1;
      store.events.push(entry);
      writeStoredEvents(store.events);
      const level = event.kind === "call-error" || event.kind === "guarded-error" || event.kind === "office-error" ? "warn" : "log";
      console[level]("[office-clerk-addin-repro]", entry);
      return entry;
    },
    reset() {
      store.events.length = 0;
      store.nextId = 1;
      writeStoredEvents(store.events);
    }
  };

  return store;
};

const installNavigationDiagnostics = (store: HistoryDiagnosticsStore) => {
  const logUnload = (message: string) => {
    store.log({
      kind: "navigation",
      message
    });
  };

  window.addEventListener("pagehide", () => logUnload("pagehide fired before page unload."));
  window.addEventListener("beforeunload", () => logUnload("beforeunload fired before page unload."));
};

const installSimulation = () => {
  const existing = window.__officeClerkHistoryDiagnostics;

  if (existing) {
    existing.log({
      kind: "simulation",
      message: "Simulation was requested after diagnostics were already installed."
    });
    return;
  }

  const simulatedReplaceState: ReplaceState = () => {
    throw new DOMException("Office WebView rejected history.replaceState", "SecurityError");
  };

  window.history.replaceState = simulatedReplaceState;
};

const probeReplaceState = (store: HistoryDiagnosticsStore) => {
  try {
    window.history.replaceState(window.history.state, "", window.location.href);
    store.log({
      kind: "probe",
      message: "history.replaceState probe completed.",
      result: "callable"
    });
  } catch (error) {
    store.log({
      kind: "probe",
      message: "history.replaceState probe threw.",
      result: "throws",
      ...errorToFields(error)
    });
  }
};

const startReplaceStateWatch = (store: HistoryDiagnosticsStore, expectedReplaceState: ReplaceState) => {
  let previousValue = window.history.replaceState;
  let previousType = typeof previousValue;

  store.replaceStateWatchTimer = window.setInterval(() => {
    const currentValue = window.history.replaceState;
    const currentType = typeof currentValue;

    if (currentValue === previousValue && currentType === previousType) {
      return;
    }

    store.log({
      kind: "note",
      message: `history.replaceState changed after diagnostics install. Previous type: ${previousType}. Current type: ${currentType}. Expected wrapper: ${currentValue === expectedReplaceState ? "yes" : "no"}.`
    });

    previousValue = currentValue;
    previousType = currentType;
  }, 250);
};

const installGuardedReplaceStateProperty = (store: HistoryDiagnosticsStore, wrappedReplaceState: ReplaceState) => {
  try {
    Object.defineProperty(window.history, "replaceState", {
      configurable: true,
      get() {
        return wrappedReplaceState;
      },
      set(value) {
        store.log({
          kind: "note",
          message: `history.replaceState assignment intercepted by guard. Assigned type: ${typeof value}.`
        });

        if (typeof value === "function" && value !== wrappedReplaceState) {
          store.originalReplaceState = value.bind(window.history) as ReplaceState;
        }
      }
    });
  } catch (error) {
    store.log({
      kind: "guarded-error",
      message: "Unable to install guarded history.replaceState property.",
      ...errorToFields(error)
    });
    window.history.replaceState = wrappedReplaceState;
  }
};

export const installHistoryDiagnostics = (options: HistoryDiagnosticsOptions) => {
  if (options.simulateOfficeReject) {
    installSimulation();
  }

  const previous = window.__officeClerkHistoryDiagnostics;

  if (previous) {
    previous.activeGuard = options.guardReplaceState;
    previous.log({
      kind: "install",
      message: `Diagnostics already installed. Guard is ${options.guardReplaceState ? "on" : "off"}.`
    });
    return previous;
  }

  const originalReplaceState = window.history.replaceState.bind(window.history) as ReplaceState;
  const store = createStore(originalReplaceState, options.guardReplaceState);
  window.__officeClerkHistoryDiagnostics = store;
  installNavigationDiagnostics(store);

  const wrappedReplaceState: ReplaceState = (...args) => {
    const stack = new Error("history.replaceState call stack").stack;

    store.log({
      kind: "call",
      message: "history.replaceState called.",
      args: args.map(summarizeArg),
      stack
    });

    try {
      return store.originalReplaceState(...args);
    } catch (error) {
      const fields = errorToFields(error);

      if (store.activeGuard) {
        store.log({
          kind: "guarded-error",
          message: "history.replaceState threw and was swallowed by the guard.",
          args: args.map(summarizeArg),
          ...fields
        });
        return;
      }

      store.log({
        kind: "call-error",
        message: "history.replaceState threw and was rethrown.",
        args: args.map(summarizeArg),
        ...fields
      });
      throw error;
    }
  };

  if (options.guardReplaceState) {
    installGuardedReplaceStateProperty(store, wrappedReplaceState);
  } else {
    window.history.replaceState = wrappedReplaceState;
    startReplaceStateWatch(store, wrappedReplaceState);
  }

  store.log({
    kind: "install",
    message: `Diagnostics installed before Clerk mount. Guard is ${options.guardReplaceState ? "on" : "off"}.`
  });
  probeReplaceState(store);

  return store;
};

export const logOfficeReady = (host?: string, platform?: string) => {
  window.__officeClerkHistoryDiagnostics?.log({
    kind: "office-ready",
    message: "Office.onReady completed.",
    office: {
      host,
      platform
    }
  });
};

export const logOfficeError = (error: unknown) => {
  window.__officeClerkHistoryDiagnostics?.log({
    kind: "office-error",
    message: "Office.onReady failed.",
    ...errorToFields(error)
  });
};

export const logRuntimeError = (message: string, error: unknown) => {
  window.__officeClerkHistoryDiagnostics?.log({
    kind: "office-error",
    message,
    ...errorToFields(error)
  });
};

export const logNote = (message: string) => {
  window.__officeClerkHistoryDiagnostics?.log({
    kind: "note",
    message
  });
};

export const logDialogEvent = (message: string, error?: unknown) => {
  window.__officeClerkHistoryDiagnostics?.log({
    kind: error ? "office-error" : "dialog",
    message,
    ...(error ? errorToFields(error) : {})
  });
};

export const getHistoryDiagnostics = () => window.__officeClerkHistoryDiagnostics?.events ?? [];
