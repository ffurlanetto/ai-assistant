import { describe, it, expect, vi, beforeEach } from "vitest";
import { createNestablePublicClientApplication } from "@azure/msal-browser";
import {
  getGraphTokenSilent,
  getGraphTokenInteractive,
  isNaaSupported,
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

  it("GetGraphTokenSilent_RequestsMailUserAndCalendarScopes", async () => {
    const { acquireTokenSilent } = mockPca({ silent: { accessToken: "silent-token" } });
    await getGraphTokenSilent("client-123");
    expect(acquireTokenSilent).toHaveBeenCalledWith(
      expect.objectContaining({
        scopes: ["Mail.Read", "Mail.ReadWrite", "User.Read", "Calendars.Read"],
      })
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

  it("IsNaaSupported_DelegatesToIsSetSupported", () => {
    vi.mocked(Office.context.requirements.isSetSupported).mockReturnValue(true);
    expect(isNaaSupported()).toBe(true);
    expect(Office.context.requirements.isSetSupported).toHaveBeenCalledWith("NestedAppAuth", "1.1");
  });
});
