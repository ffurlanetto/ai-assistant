import { DEFAULT_BASE_URL, DEFAULT_API_KEY, DEFAULT_MODEL } from "./config";
import { OrgPolicy, applyPolicy } from "./policy";

export interface AddinSettings {
  baseUrl: string;
  apiKey: string;
  model: string;
  /**
   * Entra (Azure AD) application (client) ID used for NAA/Graph mailbox access.
   * Empty = fall back to EWS (on-premises Exchange) with limited access.
   * Not a secret — it's a public identifier — so storing it in roamingSettings is fine.
   */
  graphClientId: string;
}

const DEFAULTS: AddinSettings = {
  baseUrl: DEFAULT_BASE_URL,
  apiKey: DEFAULT_API_KEY,
  model: DEFAULT_MODEL,
  graphClientId: "",
};

const LOOPBACK_HOSTS = new Set(["localhost", "127.0.0.1", "[::1]", "::1"]);

/**
 * Returns true when the host is a loopback address. Loopback hosts are treated
 * as a secure context by browsers, so plaintext HTTP is acceptable there.
 */
export function isLoopbackHost(hostname: string): boolean {
  return LOOPBACK_HOSTS.has(hostname.toLowerCase());
}

/** True when a base URL points at a loopback host (secure context, key optional). */
export function isLoopbackBaseUrl(url: string): boolean {
  try {
    return isLoopbackHost(new URL(url).hostname);
  } catch {
    return false;
  }
}

/**
 * Validates an AI provider base URL. HTTPS is always allowed; plaintext HTTP is
 * allowed only for loopback hosts (e.g. a local Ollama at http://localhost:11434/v1).
 */
export function isValidBaseUrl(url: string): boolean {
  let parsed: URL;
  try {
    parsed = new URL(url);
  } catch {
    return false;
  }
  if (parsed.protocol === "https:") {
    return true;
  }
  if (parsed.protocol === "http:") {
    return isLoopbackHost(parsed.hostname);
  }
  return false;
}

export function loadSettings(): AddinSettings {
  const rs = Office.context.roamingSettings;
  return {
    baseUrl: (rs.get("baseUrl") as string | undefined) ?? DEFAULTS.baseUrl,
    apiKey: (rs.get("apiKey") as string | undefined) ?? DEFAULTS.apiKey,
    model: (rs.get("model") as string | undefined) ?? DEFAULTS.model,
    graphClientId: (rs.get("graphClientId") as string | undefined) ?? DEFAULTS.graphClientId,
  };
}

/**
 * Resolves effective settings under an org policy: imposed policy fields win
 * over the user's stored override, which wins over the build-time default.
 * `policy` defaults to `{}` (no org policy configured / not yet loaded).
 */
export function resolveSettings(policy: OrgPolicy = {}): AddinSettings {
  return applyPolicy(loadSettings(), policy);
}

export async function saveSettings(settings: AddinSettings): Promise<void> {
  const rs = Office.context.roamingSettings;
  rs.set("baseUrl", settings.baseUrl);
  rs.set("apiKey", settings.apiKey);
  rs.set("model", settings.model);
  rs.set("graphClientId", settings.graphClientId);
  return new Promise((resolve, reject) => {
    rs.saveAsync((result: Office.AsyncResult<void>) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
      } else {
        reject(new Error(`Failed to save settings: ${result.error?.message ?? "unknown error"}`));
      }
    });
  });
}
