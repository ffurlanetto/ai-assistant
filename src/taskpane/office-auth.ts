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
const GRAPH_SCOPES = ["Mail.Read", "User.Read"];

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
 * Acquires a delegated Graph bearer token for the signed-in user.
 * Tries silent acquisition first; on InteractionRequiredAuthError falls back to
 * an interactive popup (first-run consent, MFA, expired session).
 *
 * @returns the raw access token, or `null` when no client ID is configured or
 *          the user could not be authenticated (caller decides how to degrade).
 */
export async function getGraphToken(clientId: string): Promise<string | null> {
  if (!clientId) {
    return null;
  }
  try {
    const pca = await getMsalInstance(clientId);
    const request = { scopes: GRAPH_SCOPES };
    try {
      const result = await pca.acquireTokenSilent(request);
      debugLog("auth:silent", "token acquired");
      return result.accessToken;
    } catch (silentError) {
      // First run has no cached account, so acquireTokenSilent may throw
      // BrowserAuthError (no_account_error / no_tokens_found) rather than
      // InteractionRequiredAuthError. Any silent failure warrants going
      // interactive — the standard MSAL silent-then-popup pattern.
      const name = silentError instanceof Error ? silentError.name : "unknown";
      const message = silentError instanceof Error ? silentError.message : String(silentError);
      // TODO(AI-remove-debug): temporary unconditional log while diagnosing auth.
      console.error("[ai-assistant] acquireTokenSilent failed:", name, message);
      const result = await pca.acquireTokenPopup(request);
      debugLog("auth:popup", "token acquired");
      return result.accessToken;
    }
  } catch (error) {
    // TODO(AI-remove-debug): temporary unconditional log while diagnosing auth.
    console.error("[ai-assistant] getGraphToken failed:", error);
    debugLog("auth:failed", error instanceof Error ? error.message : String(error));
    return null;
  }
}

// Test seam: reset the memoized MSAL instance between unit tests.
export function __resetMsalForTests(): void {
  msalInstance = null;
  cachedClientId = null;
}
