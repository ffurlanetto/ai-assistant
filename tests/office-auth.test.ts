import { describe, it, expect, vi, beforeEach } from 'vitest';
import { createNestablePublicClientApplication } from '@azure/msal-browser';
import { getGraphToken, __resetMsalForTests } from '../src/taskpane/office-auth';

vi.mock('@azure/msal-browser', () => {
  class InteractionRequiredAuthError extends Error {}
  return {
    createNestablePublicClientApplication: vi.fn(),
    InteractionRequiredAuthError,
  };
});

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

describe('getGraphToken', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    __resetMsalForTests();
  });

  it('GetGraphToken_WithEmptyClientId_ReturnsNullWithoutMsal', async () => {
    const token = await getGraphToken('');
    expect(token).toBeNull();
    expect(createNestablePublicClientApplication).not.toHaveBeenCalled();
  });

  it('GetGraphToken_WhenSilentSucceeds_ReturnsAccessToken', async () => {
    const { acquireTokenPopup } = mockPca({ silent: { accessToken: 'silent-token' } });
    const token = await getGraphToken('client-123');
    expect(token).toBe('silent-token');
    expect(acquireTokenPopup).not.toHaveBeenCalled();
  });

  it('GetGraphToken_WhenSilentFailsForAnyReason_FallsBackToPopup', async () => {
    // A generic BrowserAuthError (e.g. no cached account) — not InteractionRequired —
    // must still trigger the interactive popup.
    const { acquireTokenPopup } = mockPca({
      silent: new Error('no_account_error'),
      popup: { accessToken: 'popup-token' },
    });
    const token = await getGraphToken('client-123');
    expect(token).toBe('popup-token');
    expect(acquireTokenPopup).toHaveBeenCalled();
  });

  it('GetGraphToken_WhenPopupAlsoFails_ReturnsNull', async () => {
    mockPca({
      silent: new Error('no_account_error'),
      popup: new Error('user cancelled'),
    });
    const token = await getGraphToken('client-123');
    expect(token).toBeNull();
  });
});
