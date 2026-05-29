import React from "react";
import ReactDOM from "react-dom/client";
import { installHistoryDiagnostics, logNote, logOfficeError, logOfficeReady, logRuntimeError } from "./history-diagnostics";
import { App } from "./App";
import "./styles.css";

const params = new URLSearchParams(window.location.search);
const guardReplaceState = true;
const simulateOfficeReject = false;
const shouldLoadOfficeJs = params.get("loadOfficeJs") !== "0";

installHistoryDiagnostics({
  guardReplaceState,
  simulateOfficeReject
});

for (const level of ["error", "warn"] as const) {
  const original = console[level];

  console[level] = (...args: unknown[]) => {
    logNote(
      `console.${level}: ${args
        .map((arg) => (arg instanceof Error ? `${arg.name}: ${arg.message}` : String(arg)))
        .join(" | ")}`
    );
    original(...args);
  };
}

const originalFetch = window.fetch.bind(window);

window.fetch = async (...args) => {
  const [input] = args;
  const url = typeof input === "string" ? input : input instanceof URL ? input.href : input.url;
  const shouldLog = url.includes("clerk") || url.includes("/v1/client") || url.includes("/v1/environment");
  const startedAt = Date.now();
  const pendingTimer = shouldLog
    ? window.setTimeout(() => {
        logNote(`fetch pending after 5000ms: ${url}`);
      }, 5000)
    : undefined;

  if (shouldLog) {
    logNote(`fetch start: ${url}`);
  }

  try {
    const response = await originalFetch(...args);

    if (pendingTimer) {
      window.clearTimeout(pendingTimer);
    }

    if (shouldLog) {
      logNote(`fetch done: ${response.status} ${response.type} ${url} (${Date.now() - startedAt}ms)`);
    }

    return response;
  } catch (error) {
    if (pendingTimer) {
      window.clearTimeout(pendingTimer);
    }

    if (shouldLog) {
      logRuntimeError(`fetch failed: ${url}`, error);
    }

    throw error;
  }
};

window.addEventListener("error", (event) => {
  logRuntimeError("Global script error.", event.error ?? new Error(event.message));
});

window.addEventListener("unhandledrejection", (event) => {
  logRuntimeError("Unhandled promise rejection.", event.reason);
});

const loadOfficeJs = () =>
  new Promise<void>((resolve, reject) => {
    const runtime = globalThis as typeof globalThis & { Office?: typeof Office };

    if (runtime.Office) {
      resolve();
      return;
    }

    const script = document.createElement("script");
    script.src = "https://appsforoffice.microsoft.com/lib/1/hosted/office.js";
    script.onload = () => resolve();
    script.onerror = () => reject(new Error("Office.js failed to load."));
    document.head.appendChild(script);
  });

const initializeOffice = () => {
  loadOfficeJs()
    .then(() => {
      logNote("Office.js loaded.");
      return Office.onReady();
    })
    .then((info) => {
      logOfficeReady(info.host ? String(info.host) : undefined, info.platform ? String(info.platform) : undefined);
    })
    .catch(logOfficeError);
};

ReactDOM.createRoot(document.getElementById("root") as HTMLElement).render(
  <React.StrictMode>
    <App guardReplaceState={guardReplaceState} simulateOfficeReject={simulateOfficeReject} />
  </React.StrictMode>
);

if (shouldLoadOfficeJs) {
  window.setTimeout(initializeOffice, 0);
} else {
  logNote("Office.js loading disabled by loadOfficeJs=0.");
}
