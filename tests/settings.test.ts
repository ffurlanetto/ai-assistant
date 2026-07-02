import { describe, it, expect, vi, beforeEach } from 'vitest';
import { isValidBaseUrl, loadSettings, saveSettings, resolveSettings } from '../src/taskpane/settings';

describe('isValidBaseUrl', () => {
  it('IsValidBaseUrl_WithHttpsRemote_ReturnsTrue', () => {
    expect(isValidBaseUrl('https://api.openai.com/v1')).toBe(true);
  });

  it('IsValidBaseUrl_WithHttpLocalhost_ReturnsTrue', () => {
    expect(isValidBaseUrl('http://localhost:11434/v1')).toBe(true);
  });

  it('IsValidBaseUrl_WithHttpLoopbackIp_ReturnsTrue', () => {
    expect(isValidBaseUrl('http://127.0.0.1:11434/v1')).toBe(true);
  });

  it('IsValidBaseUrl_WithHttpRemote_ReturnsFalse', () => {
    expect(isValidBaseUrl('http://api.openai.com/v1')).toBe(false);
  });

  it('IsValidBaseUrl_WithMalformedUrl_ReturnsFalse', () => {
    expect(isValidBaseUrl('not a url')).toBe(false);
  });
});

describe('loadSettings', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('LoadSettings_WithNoStoredValues_ReturnsDefaults', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    const settings = loadSettings();
    expect(settings.baseUrl).toBe('http://localhost:11434/v1');
    expect(settings.apiKey).toBe('');
    expect(settings.model).toBe('gpt-oss-120b');
    expect(settings.graphClientId).toBe('');
  });

  it('LoadSettings_WithStoredValues_ReturnsStoredValues', () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) => {
      const store: Record<string, string> = {
        baseUrl: 'https://custom.api.com/v1',
        apiKey: 'sk-test-123',
        model: 'gpt-4',
      };
      return store[key];
    });
    const settings = loadSettings();
    expect(settings.baseUrl).toBe('https://custom.api.com/v1');
    expect(settings.apiKey).toBe('sk-test-123');
    expect(settings.model).toBe('gpt-4');
  });
});

describe('resolveSettings', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('ResolveSettings_WithImposedField_IgnoresUserOverride', () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) => {
      const store: Record<string, string> = { baseUrl: 'https://user.example.com/v1' };
      return store[key];
    });
    const settings = resolveSettings({ baseUrl: 'https://org.example.com/v1' });
    expect(settings.baseUrl).toBe('https://org.example.com/v1');
  });

  it('ResolveSettings_WithFieldNotImposed_KeepsUserOverride', () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) => {
      const store: Record<string, string> = { model: 'user-model' };
      return store[key];
    });
    const settings = resolveSettings({ baseUrl: 'https://org.example.com/v1' });
    expect(settings.model).toBe('user-model');
  });

  it('ResolveSettings_WithNoStoredValueAndNoPolicy_ReturnsBuildTimeDefault', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    const settings = resolveSettings({});
    expect(settings.baseUrl).toBe('http://localhost:11434/v1');
    expect(settings.model).toBe('gpt-oss-120b');
  });

  it('ResolveSettings_WithNoPolicyArgument_DefaultsToEmptyPolicy', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    const settings = resolveSettings();
    expect(settings.baseUrl).toBe('http://localhost:11434/v1');
  });
});

describe('saveSettings', () => {
  it('SaveSettings_WithValidSettings_CallsSetForEachKeyAndSavesAsync', async () => {
    await saveSettings({ baseUrl: 'https://api.openai.com/v1', apiKey: 'sk-test', model: 'gpt-4', graphClientId: 'client-123' });
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('baseUrl', 'https://api.openai.com/v1');
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('apiKey', 'sk-test');
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('model', 'gpt-4');
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('graphClientId', 'client-123');
    expect(Office.context.roamingSettings.saveAsync).toHaveBeenCalled();
  });

  it('SaveSettings_WhenSaveAsyncFails_ThrowsError', async () => {
    vi.mocked(Office.context.roamingSettings.saveAsync).mockImplementation(
      (cb?: (result: { status: string; error?: { message: string } }) => void) => {
        cb?.({ status: 'failed', error: { message: 'Network error' } });
      }
    );
    await expect(
      saveSettings({ baseUrl: 'https://api.openai.com/v1', apiKey: 'sk', model: 'gpt-4', graphClientId: '' })
    ).rejects.toThrow('Failed to save settings: Network error');
  });
});
