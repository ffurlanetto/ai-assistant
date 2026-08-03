import { describe, it, expect, vi, beforeEach } from "vitest";
import { createNestablePublicClientApplication } from "@azure/msal-browser";
import {
  getGraphTokenSilent,
  getGraphTokenInteractive,
  getActiveGraphAccountName,
  disconnectGraph,
  ensureGraphToken,
  isNaaSupported,
  BASELINE_SCOPES,
  FEATURE_SCOPES,
  NEEDS_CONSENT,
  GraphConsentRequiredError,
  __resetMsalForTests,
} from "../src/taskpane/office-auth";

vi.mock("@azure/msal-browser", () => ({
  createNestablePublicClientApplication: vi.fn(),
}));

function mockPca(overrides: Partial<{ silent: unknown; popup: unknown }>) {
  const acquireTokenSilent = vi.fn();
  const acquireTokenPopup = vi.fn();
  if (overrides.silent instanceof Error) acquireTokenSilent.mockRejectedValue(overrides.silent);
  else acquireTokenSilent.mockResolvedValue(overrides.silent);
  if (overrides.popup instanceof Error) acquireTokenPopup.mockRejectedValue(overrides.popup);
  else acquireTokenPopup.mockResolvedValue(overrides.popup);
  vi.mocked(createNestablePublicClientApplication).mockResolvedValue({
    acquireTokenSilent,
    acquireTokenPopup,
  } as never);
  return { acquireTokenSilent, acquireTokenPopup };
}

describe("office-auth token acquisition", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    __resetMsalForTests();
  });

  it("GetGraphTokenSilent_WhenAcquireSucceeds_ReturnsToken", async () => {
    const { acquireTokenPopup } = mockPca({ silent: { accessToken: "silent-token" } });
    const token = await getGraphTokenSilent("client-123");
    expect(token).toBe("silent-token");
    expect(acquireTokenPopup).not.toHaveBeenCalled();
  });

  it("GetGraphTokenSilent_WithDefaultScopes_RequestsOnlyBaselineScopes", async () => {
    const { acquireTokenSilent } = mockPca({ silent: { accessToken: "silent-token" } });
    await getGraphTokenSilent("client-123");
    expect(acquireTokenSilent).toHaveBeenCalledWith(
      expect.objectContaining({ scopes: BASELINE_SCOPES })
    );
    expect(BASELINE_SCOPES).toEqual(["Mail.Read", "User.Read"]);
  });

  it("GetGraphTokenSilent_WithExplicitScopes_RequestsThoseScopesInstead", async () => {
    const { acquireTokenSilent } = mockPca({ silent: { accessToken: "silent-token" } });
    await getGraphTokenSilent("client-123", FEATURE_SCOPES.calendarsRead);
    expect(acquireTokenSilent).toHaveBeenCalledWith(
      expect.objectContaining({ scopes: ["Calendars.Read"] })
    );
  });

  it("GetGraphTokenSilent_WhenAcquireFails_ReturnsNullWithoutPopup", async () => {
    const { acquireTokenPopup } = mockPca({ silent: new Error("no_account_error") });
    const token = await getGraphTokenSilent("client-123");
    expect(token).toBeNull();
    expect(acquireTokenPopup).not.toHaveBeenCalled();
  });

  it("GetGraphTokenSilent_WhenNoClientId_ReturnsNull", async () => {
    const token = await getGraphTokenSilent("");
    expect(token).toBeNull();
    expect(createNestablePublicClientApplication).not.toHaveBeenCalled();
  });

  it("GetGraphTokenInteractive_WhenPopupSucceeds_ReturnsToken", async () => {
    mockPca({ popup: { accessToken: "popup-token" } });
    const token = await getGraphTokenInteractive("client-123");
    expect(token).toBe("popup-token");
  });

  it("GetGraphTokenInteractive_WithDefaultScopes_RequestsOnlyBaselineScopes", async () => {
    const { acquireTokenPopup } = mockPca({ popup: { accessToken: "popup-token" } });
    await getGraphTokenInteractive("client-123");
    expect(acquireTokenPopup).toHaveBeenCalledWith(
      expect.objectContaining({ scopes: BASELINE_SCOPES })
    );
  });

  it("GetGraphTokenInteractive_WithExplicitScopes_RequestsThoseScopesInstead", async () => {
    const { acquireTokenPopup } = mockPca({ popup: { accessToken: "popup-token" } });
    await getGraphTokenInteractive("client-123", FEATURE_SCOPES.mailReadWrite);
    expect(acquireTokenPopup).toHaveBeenCalledWith(
      expect.objectContaining({ scopes: ["Mail.ReadWrite"] })
    );
  });

  it("GetGraphTokenInteractive_WhenPopupFails_ReturnsNull", async () => {
    mockPca({ popup: new Error("user cancelled") });
    const token = await getGraphTokenInteractive("client-123");
    expect(token).toBeNull();
  });

  it("GetGraphTokenInteractive_AfterPriorSilentCallWithSameClientId_ReusesWarmedMsalInstance", async () => {
    // The nominal "Connect" flow: detectAdapter's silent call at mount already
    // resolved createNestablePublicClientApplication for this clientId. The
    // interactive popup must reuse that memoized instance rather than
    // re-awaiting construction after the user gesture — an async gap there
    // is what risks the browser blocking the popup.
    mockPca({ silent: null, popup: { accessToken: "popup-token" } });
    await getGraphTokenSilent("client-123");
    expect(createNestablePublicClientApplication).toHaveBeenCalledTimes(1);

    const token = await getGraphTokenInteractive("client-123");

    expect(token).toBe("popup-token");
    expect(createNestablePublicClientApplication).toHaveBeenCalledTimes(1);
  });

  // The msal-browser module is loaded through a dynamic import() so its ~232 KiB
  // stay out of the initial taskpane chunk (CLAUDE.md A10). That async boundary
  // sits between the memoization check and the instance construction, so the
  // cache key has to survive it — a stale instance would silently hand a token
  // for the wrong tenant/app registration to the next caller.
  it("GetGraphTokenSilent_WhenClientIdChanges_RebuildsMsalInstance", async () => {
    mockPca({ silent: { accessToken: "token-a" } });
    await getGraphTokenSilent("client-a");
    expect(createNestablePublicClientApplication).toHaveBeenCalledTimes(1);

    await getGraphTokenSilent("client-b");

    expect(createNestablePublicClientApplication).toHaveBeenCalledTimes(2);
    expect(vi.mocked(createNestablePublicClientApplication).mock.calls[1][0]).toMatchObject({
      auth: { clientId: "client-b" },
    });
  });

  it("IsNaaSupported_DelegatesToIsSetSupported", () => {
    vi.mocked(Office.context.requirements.isSetSupported).mockReturnValue(true);
    expect(isNaaSupported()).toBe(true);
    expect(Office.context.requirements.isSetSupported).toHaveBeenCalledWith("NestedAppAuth", "1.1");
  });
});

describe("ensureGraphToken (elevated scope acquisition)", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    __resetMsalForTests();
  });

  it("EnsureGraphToken_WhenScopeAlreadyConsented_ReturnsTokenSilently", async () => {
    const { acquireTokenSilent, acquireTokenPopup } = mockPca({
      silent: { accessToken: "elevated-token" },
    });
    const token = await ensureGraphToken("client-123", FEATURE_SCOPES.mailReadWrite);
    expect(token).toBe("elevated-token");
    expect(acquireTokenSilent).toHaveBeenCalledWith(
      expect.objectContaining({ scopes: ["Mail.ReadWrite"] })
    );
    // Elevation is never interactive from this path — the caller decides
    // whether to prompt, from a user gesture, if this resolves null.
    expect(acquireTokenPopup).not.toHaveBeenCalled();
  });

  it("EnsureGraphToken_WhenScopeNotYetConsented_ReturnsNullWithoutPopup", async () => {
    const { acquireTokenPopup } = mockPca({ silent: new Error("consent_required") });
    const token = await ensureGraphToken("client-123", FEATURE_SCOPES.calendarsRead);
    expect(token).toBeNull();
    expect(acquireTokenPopup).not.toHaveBeenCalled();
  });
});

describe("GraphConsentRequiredError", () => {
  it("GraphConsentRequiredError_WhenConstructed_CarriesNeedsConsentCode", () => {
    const error = new GraphConsentRequiredError("needs more permission", ["Mail.ReadWrite"]);
    expect(error.code).toBe(NEEDS_CONSENT);
    expect(error.message).toBe("needs more permission");
    expect(error).toBeInstanceOf(Error);
  });

  it("GraphConsentRequiredError_WhenConstructed_CarriesTheSpecificMissingScopes", () => {
    const error = new GraphConsentRequiredError("needs more permission", [
      "MailboxSettings.ReadWrite",
    ]);
    expect(error.scopes).toEqual(["MailboxSettings.ReadWrite"]);
  });
});

describe("office-auth interactive prompt + account name", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    __resetMsalForTests();
  });

  it("GetGraphTokenInteractive_WithPrompt_PassesPromptToAcquireTokenPopup", async () => {
    const { acquireTokenPopup } = mockPca({ popup: { accessToken: "popup-token" } });
    await getGraphTokenInteractive("client-123", BASELINE_SCOPES, "select_account");
    expect(acquireTokenPopup).toHaveBeenCalledWith(
      expect.objectContaining({ scopes: BASELINE_SCOPES, prompt: "select_account" })
    );
  });

  it("GetGraphTokenInteractive_WithoutPrompt_OmitsPromptField", async () => {
    const { acquireTokenPopup } = mockPca({ popup: { accessToken: "popup-token" } });
    await getGraphTokenInteractive("client-123");
    const arg = acquireTokenPopup.mock.calls[0][0];
    expect(arg).not.toHaveProperty("prompt");
  });

  it("GetActiveGraphAccountName_WhenAccountExists_ReturnsUsername", async () => {
    const getAllAccounts = vi.fn(() => [{ username: "user@corp.com" }]);
    vi.mocked(createNestablePublicClientApplication).mockResolvedValue({
      acquireTokenSilent: vi.fn(),
      acquireTokenPopup: vi.fn(),
      getAllAccounts,
    } as never);
    const name = await getActiveGraphAccountName("client-123");
    expect(name).toBe("user@corp.com");
  });

  it("GetActiveGraphAccountName_WhenNoAccounts_ReturnsNull", async () => {
    vi.mocked(createNestablePublicClientApplication).mockResolvedValue({
      acquireTokenSilent: vi.fn(),
      acquireTokenPopup: vi.fn(),
      getAllAccounts: vi.fn(() => []),
    } as never);
    const name = await getActiveGraphAccountName("client-123");
    expect(name).toBeNull();
  });

  it("GetActiveGraphAccountName_WithEmptyClientId_ReturnsNull", async () => {
    const name = await getActiveGraphAccountName("");
    expect(name).toBeNull();
  });

  it("DisconnectGraph_WhenClearCacheAvailable_CallsIt", async () => {
    const clearCache = vi.fn().mockResolvedValue(undefined);
    vi.mocked(createNestablePublicClientApplication).mockResolvedValue({
      acquireTokenSilent: vi.fn(),
      acquireTokenPopup: vi.fn(),
      clearCache,
    } as never);
    await disconnectGraph("client-123");
    expect(clearCache).toHaveBeenCalled();
  });

  it("DisconnectGraph_WhenClearCacheThrows_DoesNotReject", async () => {
    const clearCache = vi.fn().mockRejectedValue(new Error("nope"));
    vi.mocked(createNestablePublicClientApplication).mockResolvedValue({
      acquireTokenSilent: vi.fn(),
      acquireTokenPopup: vi.fn(),
      clearCache,
    } as never);
    await expect(disconnectGraph("client-123")).resolves.toBeUndefined();
  });

  it("DisconnectGraph_WithEmptyClientId_IsNoOp", async () => {
    await expect(disconnectGraph("")).resolves.toBeUndefined();
    expect(createNestablePublicClientApplication).not.toHaveBeenCalled();
  });
});
