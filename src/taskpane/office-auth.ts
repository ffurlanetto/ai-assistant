// Boundary module: acquires a delegated Microsoft Graph access token via
// Nested App Authentication (NAA). This replaces the deprecated
// getCallbackTokenAsync / EWS callback-token path on Exchange Online.
// See docs/adr/ADR-001-naa-graph-replaces-ews-callback-tokens.md.

import {
  createNestablePublicClientApplication,
  type IPublicClientApplication,
} from "@azure/msal-browser";
import { debugLog } from "./debug";

// Minimum delegated scopes. Mail.Read covers list/search/get-body; User.Read is
// required so the token request includes a scope beyond openid/profile/email.
// Calendars.Read enables read-only calendar grounding (GET /me/calendarView) —
// see docs/superpowers/plans/2026-07-02-gap-1-grounding-calendar-attachments.md.
// Mail.ReadWrite elevates mailbox access for triage: moving a message between
// folders and writing categories both require write access — see
// docs/superpowers/plans/2026-07-02-gap-4-triage-auto-categorization.md.
const GRAPH_SCOPES = ["Mail.Read", "Mail.ReadWrite", "User.Read", "Calendars.Read"];

// `common` supports work/school and personal accounts. A multi-tenant app
// registration means one registration serves every tenant.
const AUTHORITY = "https://login.microsoftonline.com/common";

let msalInstance: IPublicClientApplication | null = null;
let cachedClientId: string | null = null;

async function getMsalInstance(clientId: string): Promise<IPublicClientApplication> {
  if (msalInstance && cachedClientId === clientId) {
    return msalInstance;
  }
  msalInstance = await createNestablePublicClientApplication({
    auth: { clientId, authority: AUTHORITY },
  });
  cachedClientId = clientId;
  return msalInstance;
}

/**
 * Acquires a Graph token silently (no UI). Returns null on any failure — the
 * caller degrades gracefully; interactive sign-in happens only from a user
 * gesture via {@link getGraphTokenInteractive}.
 */
export async function getGraphTokenSilent(clientId: string): Promise<string | null> {
  if (!clientId) {
    return null;
  }
  try {
    const pca = await getMsalInstance(clientId);
    const result = await pca.acquireTokenSilent({ scopes: GRAPH_SCOPES });
    debugLog("auth:silent", "token acquired");
    return result.accessToken;
  } catch (error) {
    debugLog("auth:silent-failed", error instanceof Error ? error.name : "unknown");
    return null;
  }
}

/**
 * Acquires a Graph token via an interactive popup. MUST be called from a
 * synchronous user-gesture handler (e.g. a button click) or the browser blocks
 * the popup. Returns null on blocked/cancelled/declined.
 *
 * Relies on {@link getMsalInstance}'s memoization for warmup: the silent call
 * at mount ({@link getGraphTokenSilent}, via `detectAdapter`) already resolves
 * `createNestablePublicClientApplication` for the configured clientId, so this
 * call reuses the cached instance instead of awaiting construction after the
 * click — keeping the async gap before `acquireTokenPopup` minimal so the
 * popup isn't blocked. If the clientId changes (e.g. updated in Settings),
 * `ChatPanel` remounts and re-runs `detectAdapter`, re-warming the instance
 * before the "Connect" affordance can be clicked again.
 */
export async function getGraphTokenInteractive(clientId: string): Promise<string | null> {
  if (!clientId) {
    return null;
  }
  try {
    const pca = await getMsalInstance(clientId);
    const result = await pca.acquireTokenPopup({ scopes: GRAPH_SCOPES });
    debugLog("auth:popup", "token acquired");
    return result.accessToken;
  } catch (error) {
    debugLog("auth:popup-failed", error instanceof Error ? error.name : "unknown");
    return null;
  }
}

/** True when the host supports Nested App Authentication (Exchange Online). */
export function isNaaSupported(): boolean {
  return Office.context.requirements.isSetSupported("NestedAppAuth", "1.1");
}

// Test seam: reset the memoized MSAL instance between unit tests.
export function __resetMsalForTests(): void {
  msalInstance = null;
  cachedClientId = null;
}
