import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { getHistoryDiagnostics, installHistoryDiagnostics } from "./history-diagnostics";

describe("history diagnostics", () => {
  const nativeReplaceState = window.history.replaceState.bind(window.history);

  beforeEach(() => {
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
    window.history.replaceState = nativeReplaceState;
    delete window.__officeClerkHistoryDiagnostics;
  });

  afterEach(() => {
    window.history.replaceState = nativeReplaceState;
    delete window.__officeClerkHistoryDiagnostics;
    vi.restoreAllMocks();
  });

  it("records successful calls", () => {
    installHistoryDiagnostics({
      guardReplaceState: false,
      simulateOfficeReject: false
    });

    window.history.replaceState(window.history.state, "", window.location.href);

    expect(getHistoryDiagnostics().some((event) => event.kind === "call")).toBe(true);
    expect(getHistoryDiagnostics().some((event) => event.kind === "probe" && event.result === "callable")).toBe(true);
  });

  it("rethrows simulated Office WebView failures when the guard is off", () => {
    installHistoryDiagnostics({
      guardReplaceState: false,
      simulateOfficeReject: true
    });

    expect(() => window.history.replaceState(window.history.state, "", window.location.href)).toThrow("Office WebView rejected");
    expect(getHistoryDiagnostics().some((event) => event.kind === "call-error")).toBe(true);
  });

  it("swallows simulated Office WebView failures when the guard is on", () => {
    installHistoryDiagnostics({
      guardReplaceState: true,
      simulateOfficeReject: true
    });

    expect(() => window.history.replaceState(window.history.state, "", window.location.href)).not.toThrow();
    expect(getHistoryDiagnostics().some((event) => event.kind === "guarded-error")).toBe(true);
  });
});
