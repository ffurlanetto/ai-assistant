import { describe, it, expect, vi, beforeEach } from 'vitest';
import { detectAdapter } from '../src/taskpane/mailbox-adapter';
import { GRAPH_CLIENT_ID } from '../src/taskpane/config';
import type { AddinSettings } from '../src/taskpane/settings';

// office-auth is mocked; config is deliberately NOT mocked so the real shipped
// GRAPH_CLIENT_ID default is exercised (guards EWS reachability on-premises).
vi.mock('../src/taskpane/office-auth', () => ({
  getGraphTokenSilent: vi.fn().mockResolvedValue(null),
  getGraphTokenInteractive: vi.fn(),
  isNaaSupported: vi.fn(() => false),
}));

const BASE_SETTINGS: AddinSettings = {
  baseUrl: 'https://api.openai.com/v1',
  apiKey: 'sk-test',
  model: 'gpt-4o-mini',
  graphClientId: '',
};

describe('detectAdapter with real config', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('DetectAdapter_WithRealGraphClientIdAndNaaUnsupported_ReturnsOfficeJsAdapter', async () => {
    // The shipped default must be non-empty for this guard to be meaningful.
    expect(GRAPH_CLIENT_ID).not.toBe('');
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: '' });
    expect(adapter.type).toBe('officejs');
  });
});
