# Clerk Office Add-in Repro

Minimal Office add-in repro for validating Clerk auth behavior in a real Excel or PowerPoint task pane runtime.

Current best-case path:

- The task pane installs `history.replaceState` diagnostics and a narrow guard before Office.js or Clerk code can mutate it.
- The task pane loads Clerk only to detect an existing session and mount `UserButton`.
- The task pane does not mount `SignIn`; if signed out, it opens an Office Dialog API window for auth.
- The dialog mounts Clerk with `oauthFlow: "popup"` and explicit Clerk redirect URLs back to the dialog route.
- After auth, the dialog sends `auth-complete` to the task pane and closes.
- The task pane refreshes its Clerk surface and mounts `UserButton` inline for account lifecycle actions.

This avoids the observed empty/loading loop from mounting Clerk SignIn directly inside the constrained task pane WebView while still keeping the signed-in lifecycle surface in the add-in panel.

## Setup

```bash
cd office-clerk-addin-repro
bun install
```

Create `.env.local` with only a publishable key:

```bash
VITE_CLERK_PUBLISHABLE_KEY=pk_test_xxx
```

Do not commit `.env.local`. A Clerk secret key is not needed by the frontend repro.

If using the Clerk CLI to provision a dev app:

```bash
clerk whoami --mode agent
clerk apps create "office-clerk-addin-repro-YYYYMMDD" --json --mode agent
clerk link --app app_xxx --mode agent
clerk env pull --app app_xxx --instance dev --file .env.local --mode agent
```

If `clerk env pull` writes `CLERK_SECRET_KEY`, keep it only in `.env.local`.

## Run

Office add-ins require HTTPS.

```bash
bun run certs
bun run certs:verify
bun run build
bun run preview
```

The local preview runs at:

```text
https://localhost:3000/
```

On this machine, Excel for Mac blocked the localhost certificate even after `office-addin-dev-certs verify` passed:

```text
Add-in Error
The content is blocked because it isn't signed by a valid security certificate.
```

For real Excel validation, use a tunnel:

```bash
ngrok http https://localhost:3000 --host-header=localhost:3000
```

Generate a tunnel manifest:

```bash
PUBLIC_URL=https://your-ngrok-url.ngrok-free.app bun -e 'import { readFileSync, writeFileSync } from "node:fs"; writeFileSync("manifest.tunnel.xml", readFileSync("manifest.xml", "utf8").replaceAll("https://localhost:3000", process.env.PUBLIC_URL));'
```

Copy the manifest:

```bash
cp manifest.tunnel.xml "$HOME/Library/Containers/com.microsoft.Excel/Data/Documents/wef/office-clerk-addin-repro.xml"
cp manifest.tunnel.xml "$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/office-clerk-addin-repro.xml"
```

Then open Excel or PowerPoint and press `Open Clerk Repro` from the ribbon.

## Routes

```text
/?officeTaskPane=1                    Stable Office task pane. Mounts UserButton only when signed in.
/?dialog=1&mountClerk=1               Office dialog path. Mounts Clerk SignIn or UserButton.
/?dialog=1&mountClerk=1&postAuth=1    Post-auth dialog path. Messages the task pane when signed in.
/?mountClerk=1&loadOfficeJs=0         Browser baseline with Clerk mounted and Office.js disabled.
```

The manifest points the task pane at `/?officeTaskPane=1&guardReplaceState=1&oauthFlow=popup&v=bestcase-inline`. Excel for Mac may strip the manifest query params and add `_host_Info`, so the repro also treats `_host_Info` as the task pane signal.

## Instrumentation

Installed before Clerk mounts:

- `history.replaceState` wrapper with call stacks.
- Guard that swallows thrown `replaceState` failures and rejects non-function assignments.
- Detection when Office.js assigns over `history.replaceState`.
- Fetch logging for Clerk environment and client calls.
- Global error and unhandled rejection logging.
- `pagehide` and `beforeunload` logging.
- `sessionStorage` persistence so logs survive Office dialog redirects.

## Validated Environment

Validated on 2026-05-28 America/Lima, 2026-05-29 UTC:

```text
macOS 26.3.1, arm64
Excel for Mac 16.94
Excel task pane via manifest.tunnel.xml
Excel Office Dialog API via ngrok HTTPS tunnel
Public tunnel URL used for local validation. Replace with your own ngrok or HTTPS tunnel URL.
@clerk/clerk-js 6.13.0
@clerk/ui 1.14.0
@clerk/react 6.7.2 installed for the original React surface tests
Bun
```

PowerPoint manifest copying is included, but the final best-case lifecycle flow in this README was validated in Excel.

## Checks

```bash
bun run test
bun run build
bun run validate:manifest
rg "sk_test|sk_live|CLERK_SECRET_KEY" dist
```

Observed:

```text
vitest: 1 file, 3 tests passed
vite build: passed, output asset index-D-WM4QLB.js
manifest validation: passed
secret scan: no matches
```

## Observed Results

### Browser Baseline

The browser baseline with Clerk mounted and Office.js disabled renders Clerk SignIn:

```text
https://localhost:3000/?mountClerk=1&loadOfficeJs=0
```

This verifies that the publishable key, bundled Clerk UI, and local app are functional outside Office.

### Excel Task Pane, Best Case

The Excel task pane loads the stable route and mounts only the signed-in Clerk lifecycle surface:

```text
Signed out. Use Office Dialog auth, then return here for the Clerk UserButton.
```

Excel for Mac observed URL shape after sideloading:

```text
https://your-public-tunnel.ngrok-free.app/?_host_Info=Excel$Mac$16.01$en-US$$$$0
```

Log excerpt:

```text
[1] 2026-05-29T00:41:22.696Z install: Diagnostics installed before Clerk mount. Guard is on.
[2] 2026-05-29T00:41:22.697Z call: history.replaceState called.
args=null |  | https://your-public-tunnel.ngrok-free.app/?_host_Info=Excel$Mac$16.01$en-US$$$$0
[3] 2026-05-29T00:41:22.697Z probe: history.replaceState probe completed.
result=callable
[4] 2026-05-29T00:41:22.731Z note: history.replaceState assignment intercepted by guard. Assigned type: object.
[6] 2026-05-29T00:41:22.769Z office-ready: Office.onReady completed.
host=Excel
platform=Mac
```

Verified: Excel for Mac changes `window.history.replaceState` to a non-function object after the page loads. The guard keeps `replaceState` callable.

### Excel Office Dialog, Best Case

When the task pane is signed out, clicking `Sign in` or `Open Office dialog` opens:

```text
/?dialog=1&mountClerk=1&oauthFlow=popup&guardReplaceState=1
```

The final Excel run verified that the task pane `Sign in` button opens an Office Dialog API window and that the dialog mounts Clerk `SignIn` on the current bundle. Clerk redirects back to:

```text
/?dialog=1&mountClerk=1&postAuth=1&oauthFlow=popup&guardReplaceState=1
```

When the post-auth route sees a Clerk session, it sends `auth-complete` to the task pane. The task pane closes the dialog, refreshes its Clerk surface, and mounts `UserButton` inline.

Expected post-auth task pane UI:

```text
Signed in. Clerk UserButton is mounted below.
Open user menu
Manage account
Sign out
```

Dialog log excerpt from the active-session validation before the final task-pane handoff change:

```text
[6] note: Loading bundled ClerkJS/UI imperatively. OAuth flow: popup.
[7] note: Calling Clerk.load().
[13] note: fetch done: 200 cors ... /v1/environment ...
[14] note: fetch done: 200 cors ... /v1/client ...
[15] note: Clerk.load resolved. loaded=true status=ready.
[16] note: Active Clerk session detected. Mounting UserButton.
[17] note: clerk.mountUserButton called.
[18] dialog: Office dialog sent auth-complete to parent.
```

Verified in the final Excel run: the task pane no longer mounts `SignIn` inline, and its `Sign in` button opens the Office dialog with Clerk `SignIn`. The exact post-auth handoff back to inline task pane `UserButton` still requires a manual provider login on this final build.

### Previous Inline Clerk Behavior

Mounting Clerk directly inside the task pane produced empty or loading states in Excel during earlier iterations.

Most useful direct-Clerk dialog log from before the callback fix:

```text
[6] note: Loading bundled ClerkJS/UI imperatively. OAuth flow: popup.
[7] note: Calling Clerk.load().
[13] note: fetch done: 200 cors ... /v1/environment ...
[14] note: fetch done: 200 cors ... /v1/client ...
[15] note: Clerk.load resolved. loaded=true status=ready.
[16] note: clerk.mountSignIn called.
[17] navigation: pagehide fired before page unload.
```

This showed that the visible loop was not `Clerk.load()` hanging in the dialog. It was SignIn redirecting after detecting an existing session. The current implementation avoids that by mounting `UserButton` when Clerk is already signed in.

## Verified vs Inferred

Verified:

- Excel for Mac task panes run the add-in in a real Office WebView runtime.
- Localhost HTTPS certs were blocked by Excel on this machine.
- Ngrok HTTPS sideloading works.
- Office.js in Excel for Mac assigns a non-function object to `window.history.replaceState`.
- A pre-mount guard keeps `replaceState` callable.
- The Office Dialog API opens from the task pane.
- Clerk loads in the task pane for signed-in state without mounting SignIn.
- Clerk loads in the dialog for auth and renders `SignIn`.
- The final best-case signed-out flow leaves the task pane open and stable.

Inferred:

- Other Office hosts, Windows WebView2, Office on the web, and production Clerk instances may differ.
- Full OAuth provider completion was not re-run after the final task-pane handoff change. The earlier signed-in branch used an already authenticated Clerk development session.
- The task-pane `UserButton` after `auth-complete` is implemented but still needs a manual provider-login pass on the final build.
- A production integration should avoid relying on inline task pane redirects and should validate provider-specific popup behavior in the target Office host.

## Recommended Workaround

For Office add-ins, do not mount Clerk SignIn directly in the task pane as the default flow.

Use this pattern instead:

1. Install a narrow `history.replaceState` guard before Office.js and Clerk.
2. In the task pane, load Clerk only for signed-in state and mount `UserButton` when a session exists.
3. Do not mount `SignIn` directly in the task pane.
4. If signed out, open Clerk auth in an Office Dialog API window.
5. Use `oauthFlow="popup"` where provider UX requires it.
6. Set Clerk redirect props back to the same dialog route with `postAuth=1`.
7. On post-auth session detection, call `Office.context.ui.messageParent("auth-complete")`, close the dialog from the task pane, and remount the task pane `UserButton`.

## References

- [Browsers and webview controls used by Office Add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/concepts/browsers-used-by-office-web-add-ins)
- [Use the Office dialog API in Office Add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/dialog-api-in-office-add-ins)
- [Authenticate and authorize with the Office dialog API](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/auth-with-office-dialog-api)
- [Sideload Office Add-ins on Mac for testing](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)
- [Clerk SignIn component props](https://clerk.com/docs/react/reference/components/authentication/sign-in)
