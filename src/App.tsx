import type { Clerk as ClerkInstance } from "@clerk/clerk-js";
import { useEffect, useMemo, useRef, useState } from "react";
import { getHistoryDiagnostics, type HistoryDiagnosticsEvent, logDialogEvent, logNote } from "./history-diagnostics";

type AppProps = {
  guardReplaceState: boolean;
  simulateOfficeReject: boolean;
};

const publishableKey = import.meta.env.VITE_CLERK_PUBLISHABLE_KEY as string | undefined;
const clerkOauthFlow = "popup";

const buildAppUrl = (params: Record<string, string>) => {
  const url = new URL(`${window.location.origin}${window.location.pathname}`);

  for (const [key, value] of Object.entries(params)) {
    url.searchParams.set(key, value);
  }

  return url;
};

const openOfficeDialog = (onAuthComplete?: () => void) => {
  if (typeof Office === "undefined" || !Office.context?.ui?.displayDialogAsync) {
    logDialogEvent("Office Dialog API is not available in this runtime.");
    return;
  }

  const dialogUrl = buildAppUrl({
    dialog: "1",
    mountClerk: "1",
    oauthFlow: "popup",
    guardReplaceState: "1"
  });

  Office.context.ui.displayDialogAsync(
    dialogUrl.href,
    {
      height: 70,
      width: 45,
      displayInIframe: false
    },
    (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        logDialogEvent("Office dialog opened.");
        result.value.addEventHandler(Office.EventType.DialogMessageReceived, (message) => {
          const text = "message" in message ? message.message : `error ${message.error}`;
          logDialogEvent(`Office dialog message: ${text}`);
          onAuthComplete?.();
          result.value.close();
        });
        return;
      }

      logDialogEvent(`Office dialog failed: ${result.error.message}`);
    }
  );
};

const notifyParentAuthComplete = () => {
  const startedAt = Date.now();

  const send = () => {
    if (typeof Office !== "undefined" && typeof Office.context?.ui?.messageParent === "function") {
      Office.context.ui.messageParent("auth-complete");
      logDialogEvent("Office dialog sent auth-complete to parent.");
      return;
    }

    if (Date.now() - startedAt > 5000) {
      logDialogEvent("Office dialog could not message parent. Office Dialog API was not available.");
      return;
    }

    window.setTimeout(send, 250);
  };

  send();
};

const callReplaceState = () => {
  const replaceState = window.history.replaceState;

  if (typeof replaceState !== "function") {
    const message = `history.replaceState is not callable. Current type: ${typeof replaceState}.`;
    logNote(message);
    throw new TypeError(message);
  }

  replaceState.call(window.history, window.history.state, "", window.location.href);
};

const formatEvent = (event: HistoryDiagnosticsEvent) => {
  const base = `[${event.id}] ${event.timestamp} ${event.kind}: ${event.message}`;
  const details = [
    event.result ? `result=${event.result}` : undefined,
    event.errorName ? `error=${event.errorName}: ${event.errorMessage}` : undefined,
    event.office?.host ? `host=${event.office.host}` : undefined,
    event.office?.platform ? `platform=${event.office.platform}` : undefined,
    event.args?.length ? `args=${event.args.join(" | ")}` : undefined,
    event.stack ? `stack=${event.stack}` : undefined
  ].filter(Boolean);

  return details.length ? `${base}\n${details.join("\n")}` : base;
};

type ClerkMountStatus =
  | "idle"
  | "loading-modules"
  | "loading-clerk"
  | "signed-out"
  | "mounted-sign-in"
  | "mounted-user-button"
  | "timeout"
  | "error";

type ClerkAuthSurfaceProps = {
  allowSignIn: boolean;
  mountClerk: boolean;
  onOpenOfficeDialog: () => void;
  onSignedIn?: () => void;
  refreshKey: number;
};

const ClerkAuthSurface = ({ allowSignIn, mountClerk, onOpenOfficeDialog, onSignedIn, refreshKey }: ClerkAuthSurfaceProps) => {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const [status, setStatus] = useState<ClerkMountStatus>("idle");
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!publishableKey || !mountClerk) {
      return;
    }

    let active = true;
    let clerk: ClerkInstance | null = null;
    const timeoutId = window.setTimeout(() => {
      if (!active) {
        return;
      }

      setStatus("timeout");
      logNote("Clerk.load is still pending after 10000ms.");
    }, 10000);

    const mount = async () => {
      setStatus("loading-modules");
      setError(null);
      logNote(`Loading bundled ClerkJS/UI imperatively. OAuth flow: ${clerkOauthFlow}.`);

      const [{ Clerk }, { ui }] = await Promise.all([import("@clerk/clerk-js"), import("@clerk/ui")]);

      if (!active) {
        return;
      }

      clerk = new Clerk(publishableKey);
      window.Clerk = clerk;
      setStatus("loading-clerk");
      logNote("Calling Clerk.load().");

      await clerk.load({ ui });

      if (!active) {
        return;
      }

      window.clearTimeout(timeoutId);
      logNote(`Clerk.load resolved. loaded=${String(clerk.loaded)} status=${String(clerk.status)}.`);

      if (!containerRef.current) {
        throw new Error("Clerk component container was not available.");
      }

      const completionUrl = buildAppUrl({
        dialog: "1",
        mountClerk: "1",
        postAuth: "1",
        oauthFlow: "popup",
        guardReplaceState: "1"
      }).href;

      if (clerk.user || clerk.session) {
        logNote("Active Clerk session detected. Mounting UserButton.");
        clerk.mountUserButton(containerRef.current, {
          showName: true,
          userProfileMode: "modal"
        });
        setStatus("mounted-user-button");
        logNote("clerk.mountUserButton called.");
        onSignedIn?.();
        return;
      }

      if (!allowSignIn) {
        setStatus("signed-out");
        logNote("No active Clerk session. Task pane will not mount SignIn; use Office Dialog API for auth.");
        return;
      }

      clerk.mountSignIn(containerRef.current, {
        routing: "hash",
        oauthFlow: clerkOauthFlow,
        forceRedirectUrl: completionUrl,
        fallbackRedirectUrl: completionUrl,
        signUpForceRedirectUrl: completionUrl,
        signUpFallbackRedirectUrl: completionUrl
      });
      setStatus("mounted-sign-in");
      logNote("clerk.mountSignIn called.");
    };

    mount().catch((caught) => {
      if (!active) {
        return;
      }

      window.clearTimeout(timeoutId);
      const message = caught instanceof Error ? `${caught.name}: ${caught.message}` : String(caught);
      setError(message);
      setStatus("error");
      logNote(`Imperative Clerk SignIn failed: ${message}.`);
    });

    return () => {
      active = false;
      window.clearTimeout(timeoutId);

      if (clerk && containerRef.current) {
        clerk.unmountSignIn(containerRef.current);
        clerk.unmountUserButton(containerRef.current);
      }
    };
  }, [allowSignIn, mountClerk, onSignedIn, refreshKey]);

  if (!publishableKey) {
    return (
      <div className="empty">
        <p>Set VITE_CLERK_PUBLISHABLE_KEY in .env.local to mount Clerk.</p>
        <p>The diagnostics are installed before this branch renders.</p>
      </div>
    );
  }

  if (!mountClerk) {
    return (
      <div className="empty">
        <p>Task pane ready. Open the Office dialog to authenticate outside this WebView.</p>
      </div>
    );
  }

  if (status === "signed-out") {
    return (
      <div className="empty">
        <p>Signed out. Use Office Dialog auth, then return here for the Clerk UserButton.</p>
        <div className="buttonRow">
          <button type="button" onClick={onOpenOfficeDialog}>
            Sign in
          </button>
        </div>
      </div>
    );
  }

  return (
    <>
      {status !== "mounted-sign-in" && status !== "mounted-user-button" ? (
        <div className="empty">
          <p>
            {status === "loading-modules"
              ? "Loading Clerk modules..."
              : status === "loading-clerk"
                ? "Clerk.load is pending..."
                : status === "timeout"
                  ? "Clerk.load is still pending in this Office WebView."
                  : status === "error"
                    ? `Clerk failed: ${error}`
                    : "Preparing Clerk..."}
          </p>
        </div>
      ) : null}
      {status === "mounted-user-button" ? (
        <div className="empty">
          <p>Signed in. Clerk UserButton is mounted below.</p>
        </div>
      ) : null}
      <div ref={containerRef} />
    </>
  );
};

export const App = ({ guardReplaceState, simulateOfficeReject }: AppProps) => {
  const [events, setEvents] = useState<HistoryDiagnosticsEvent[]>(() => getHistoryDiagnostics());
  const [manualError, setManualError] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);
  const [authRefreshKey, setAuthRefreshKey] = useState(0);

  const params = useMemo(() => new URLSearchParams(window.location.search), []);
  const inDialog = params.get("dialog") === "1";
  const isOfficeTaskPane = !inDialog && (params.get("officeTaskPane") === "1" || params.has("_host_Info"));
  const mountClerk = inDialog || isOfficeTaskPane || params.get("mountClerk") === "1";
  const allowSignIn = inDialog || (!isOfficeTaskPane && params.get("mountClerk") === "1");
  const loadOfficeJs = params.get("loadOfficeJs") !== "0";
  const logText = events.map(formatEvent).join("\n\n");

  useEffect(() => {
    const interval = window.setInterval(() => {
      setEvents([...getHistoryDiagnostics()]);
    }, 500);

    return () => window.clearInterval(interval);
  }, []);

  const onCallReplaceState = () => {
    setManualError(null);

    try {
      callReplaceState();
    } catch (error) {
      setManualError(error instanceof Error ? `${error.name}: ${error.message}` : String(error));
    } finally {
      setEvents([...getHistoryDiagnostics()]);
    }
  };

  const onOpenOfficeDialog = () => {
    openOfficeDialog(() => {
      setAuthRefreshKey((current) => current + 1);
      logDialogEvent("Task pane refreshing Clerk surface after dialog auth.");
    });
  };

  const onSignedIn = inDialog && params.get("postAuth") === "1" ? notifyParentAuthComplete : undefined;

  const onCopy = async () => {
    setCopied(false);
    await navigator.clipboard.writeText(logText);
    setCopied(true);
  };

  return (
    <main>
      <section className="toolbar" aria-label="Runtime controls">
        <div>
          <h1>Clerk Office WebView Repro</h1>
          <p>
            Best case: guard <strong>{guardReplaceState ? "on" : "off"}</strong> · OAuth flow{" "}
            <strong>{clerkOauthFlow}</strong> · Office.js <strong>{loadOfficeJs ? "on" : "off"}</strong>
            {simulateOfficeReject ? " · simulated rejection on" : ""}
          </p>
        </div>
      </section>

      <section className="grid">
        <div className="panel">
          <h2>Clerk surface</h2>
          <ClerkAuthSurface
            allowSignIn={allowSignIn}
            mountClerk={mountClerk}
            onOpenOfficeDialog={onOpenOfficeDialog}
            onSignedIn={onSignedIn}
            refreshKey={authRefreshKey}
          />
        </div>

        <div className="panel">
          <h2>Runtime probes</h2>
          <div className="buttonRow">
            <button type="button" onClick={onCallReplaceState}>
              Call replaceState
            </button>
            <button type="button" onClick={onOpenOfficeDialog}>
              Open Office dialog
            </button>
            <button type="button" onClick={onCopy} disabled={!logText}>
              {copied ? "Copied" : "Copy logs"}
            </button>
          </div>
          {manualError ? <p className="error">Manual call threw: {manualError}</p> : null}
          {inDialog ? <p className="notice">This page is running inside an Office dialog test window.</p> : null}
          <pre>{logText || "Waiting for diagnostics..."}</pre>
        </div>
      </section>
    </main>
  );
};
