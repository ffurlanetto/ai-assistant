import { describe, it, expect, vi, beforeEach } from 'vitest';
import { loadPolicy, applyPolicy, loadAppName } from '../src/taskpane/policy';
import { AddinSettings } from '../src/taskpane/settings';
import { DEFAULT_APP_NAME } from '../src/taskpane/config';

const BASE_SETTINGS: AddinSettings = {
  baseUrl: 'https://user.example.com/v1',
  apiKey: 'user-key',
  model: 'user-model',
  graphClientId: '',
};

describe('loadPolicy', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('LoadPolicy_WithConfigJsonPresent_ReturnsImposedValues', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ baseUrl: 'https://org.example.com/v1', locked: ['baseUrl'] }),
    });
    const policy = await loadPolicy();
    expect(policy).toEqual({ baseUrl: 'https://org.example.com/v1', locked: ['baseUrl'] });
    expect(global.fetch).toHaveBeenCalledWith('/config.json');
  });

  it('LoadPolicy_WithConfigJsonMissing_ReturnsEmptyPolicy', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 404 });
    const policy = await loadPolicy();
    expect(policy).toEqual({});
  });

  it('LoadPolicy_WithNetworkError_ReturnsEmptyPolicyWithoutThrowing', async () => {
    global.fetch = vi.fn().mockRejectedValue(new Error('network down'));
    await expect(loadPolicy()).resolves.toEqual({});
  });

  it('LoadPolicy_WithInvalidJson_ReturnsEmptyPolicyWithoutThrowing', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => {
        throw new SyntaxError('Unexpected token');
      },
    });
    await expect(loadPolicy()).resolves.toEqual({});
  });
});

describe('loadAppName', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('LoadAppName_WithConfigJsonAppName_ReturnsConfiguredName', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ appName: 'Acme Mail AI' }),
    });
    await expect(loadAppName()).resolves.toBe('Acme Mail AI');
  });

  it('LoadAppName_WithConfigJsonMissingAppName_ReturnsDefault', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ baseUrl: 'https://org.example.com/v1' }),
    });
    await expect(loadAppName()).resolves.toBe(DEFAULT_APP_NAME);
  });

  it('LoadAppName_WithConfigJsonAbsent_ReturnsDefaultWithoutThrowing', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 404 });
    await expect(loadAppName()).resolves.toBe(DEFAULT_APP_NAME);
  });

  it('LoadAppName_WithNetworkError_ReturnsDefaultWithoutThrowing', async () => {
    global.fetch = vi.fn().mockRejectedValue(new Error('network down'));
    await expect(loadAppName()).resolves.toBe(DEFAULT_APP_NAME);
  });
});

describe('applyPolicy', () => {
  it('ApplyPolicy_WithImposedFields_OverridesUserSettings', () => {
    const result = applyPolicy(BASE_SETTINGS, { baseUrl: 'https://org.example.com/v1', model: 'org-model' });
    expect(result.baseUrl).toBe('https://org.example.com/v1');
    expect(result.model).toBe('org-model');
    expect(result.apiKey).toBe('user-key');
  });

  it('ApplyPolicy_WithEmptyPolicy_ReturnsSettingsUnchanged', () => {
    const result = applyPolicy(BASE_SETTINGS, {});
    expect(result).toEqual(BASE_SETTINGS);
  });

  it('ApplyPolicy_PreservesGraphClientId_NotAPolicyField', () => {
    const result = applyPolicy(BASE_SETTINGS, { baseUrl: 'https://org.example.com/v1' });
    expect(result.graphClientId).toBe('');
  });
});
