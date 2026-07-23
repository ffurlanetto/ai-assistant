import { describe, it, expect, vi, beforeEach } from 'vitest';
import {
  isValidBaseUrl,
  loadSettings,
  saveSettings,
  resolveSettings,
  loadStyleProfile,
  saveStyleProfile,
  type StyleProfile,
} from '../src/taskpane/settings';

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
    expect(settings.model).toBe('gpt-oss:120b-cloud');
    expect(settings.graphClientId).toBe('');
  });

  it('LoadSettings_NoStoredValue_DefaultsAutoAnalyzeFalse', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    expect(loadSettings().autoAnalyze).toBe(false);
  });

  it('LoadSettings_NoStoredValue_DefaultsThemePreferenceToSystem', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    expect(loadSettings().themePreference).toBe('system');
  });

  it('LoadSettings_WithStoredThemePreference_ReturnsStoredValue', () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) => {
      const store: Record<string, string> = { themePreference: 'dark' };
      return store[key];
    });
    expect(loadSettings().themePreference).toBe('dark');
  });

  it('LoadSettings_WithCorruptStoredThemePreference_FallsBackToSystem', () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) => {
      const store: Record<string, string> = { themePreference: 'purple' };
      return store[key];
    });
    expect(loadSettings().themePreference).toBe('system');
  });

  it('LoadSettings_NoStoredValue_DefaultsRedactionEnabledTrue', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    expect(loadSettings().redactionEnabled).toBe(true);
  });

  it('LoadSettings_WithStoredRedactionEnabledFalse_ReturnsStoredValue', () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) => {
      const store: Record<string, unknown> = { redactionEnabled: false };
      return store[key];
    });
    expect(loadSettings().redactionEnabled).toBe(false);
  });

  it('LoadSettings_NoStoredValue_DefaultsTelemetryEnabledFalse', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    expect(loadSettings().telemetryEnabled).toBe(false);
  });

  it('LoadSettings_NoStoredValue_DefaultsTelemetryEndpointEmpty', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    expect(loadSettings().telemetryEndpoint).toBe('');
  });

  it('LoadSettings_NoStoredValue_DefaultsTelemetryTokenEmpty', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    expect(loadSettings().telemetryToken).toBe('');
  });

  it('LoadSettings_WithStoredTelemetryFields_ReturnsStoredValues', () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) => {
      const store: Record<string, unknown> = {
        telemetryEnabled: true,
        telemetryEndpoint: 'https://langfuse.internal/api/public/otel/v1/traces',
        telemetryToken: 'Basic abc123',
      };
      return store[key];
    });
    const settings = loadSettings();
    expect(settings.telemetryEnabled).toBe(true);
    expect(settings.telemetryEndpoint).toBe('https://langfuse.internal/api/public/otel/v1/traces');
    expect(settings.telemetryToken).toBe('Basic abc123');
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
    expect(settings.model).toBe('gpt-oss:120b-cloud');
  });

  it('ResolveSettings_WithNoPolicyArgument_DefaultsToEmptyPolicy', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    const settings = resolveSettings();
    expect(settings.baseUrl).toBe('http://localhost:11434/v1');
  });
});

describe('saveSettings', () => {
  it('SaveSettings_WithValidSettings_CallsSetForEachKeyAndSavesAsync', async () => {
    await saveSettings({ baseUrl: 'https://api.openai.com/v1', apiKey: 'sk-test', model: 'gpt-4', graphClientId: 'client-123', autoAnalyze: false });
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('baseUrl', 'https://api.openai.com/v1');
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('apiKey', 'sk-test');
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('model', 'gpt-4');
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('graphClientId', 'client-123');
    expect(Office.context.roamingSettings.saveAsync).toHaveBeenCalled();
  });

  it('SaveSettings_PersistsAutoAnalyze', async () => {
    await saveSettings({ baseUrl: 'https://a/v1', apiKey: 'k', model: 'm', graphClientId: '', autoAnalyze: true });
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('autoAnalyze', true);
  });

  it('SaveSettings_PersistsThemePreference', async () => {
    await saveSettings({
      baseUrl: 'https://a/v1',
      apiKey: 'k',
      model: 'm',
      graphClientId: '',
      autoAnalyze: true,
      purviewFilterEnabled: true,
      themePreference: 'dark',
      redactionEnabled: true,
    });
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('themePreference', 'dark');
  });

  it('SaveSettings_PersistsRedactionEnabled', async () => {
    await saveSettings({
      baseUrl: 'https://a/v1',
      apiKey: 'k',
      model: 'm',
      graphClientId: '',
      autoAnalyze: false,
      purviewFilterEnabled: true,
      themePreference: 'system',
      redactionEnabled: false,
    });
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('redactionEnabled', false);
  });

  it('SaveSettings_PersistsTelemetryFields', async () => {
    await saveSettings({
      baseUrl: 'https://a/v1',
      apiKey: 'k',
      model: 'm',
      graphClientId: '',
      autoAnalyze: false,
      purviewFilterEnabled: true,
      themePreference: 'system',
      redactionEnabled: true,
      telemetryEnabled: true,
      telemetryEndpoint: 'https://langfuse.internal/api/public/otel/v1/traces',
      telemetryToken: 'Basic abc123',
    });
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('telemetryEnabled', true);
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith(
      'telemetryEndpoint',
      'https://langfuse.internal/api/public/otel/v1/traces'
    );
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('telemetryToken', 'Basic abc123');
  });

  it('SaveSettings_WhenSaveAsyncFails_ThrowsError', async () => {
    vi.mocked(Office.context.roamingSettings.saveAsync).mockImplementation(
      (cb?: (result: { status: string; error?: { message: string } }) => void) => {
        cb?.({ status: 'failed', error: { message: 'Network error' } });
      }
    );
    await expect(
      saveSettings({ baseUrl: 'https://api.openai.com/v1', apiKey: 'sk', model: 'gpt-4', graphClientId: '', autoAnalyze: false })
    ).rejects.toThrow('Failed to save settings: Network error');
  });
});

describe('loadStyleProfile', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('LoadStyleProfile_WithNoStoredValue_ReturnsNull', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    expect(loadStyleProfile()).toBeNull();
  });

  it('LoadStyleProfile_WithStoredJson_ReturnsParsedProfile', () => {
    const profile: StyleProfile = {
      tone: 'formal',
      length: 'short',
      greeting: 'Dear',
      signature: 'Best regards, Alex',
      dosAndDonts: ['Avoid slang'],
      language: 'en',
    };
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) =>
      key === 'styleProfile' ? JSON.stringify(profile) : undefined
    );
    expect(loadStyleProfile()).toEqual(profile);
  });

  it('LoadStyleProfile_WithCorruptJson_ReturnsNull', () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) =>
      key === 'styleProfile' ? '{not valid json' : undefined
    );
    expect(loadStyleProfile()).toBeNull();
  });
});

describe('saveStyleProfile', () => {
  const profile: StyleProfile = {
    tone: 'friendly',
    length: 'medium',
    greeting: 'Hi',
    signature: 'Thanks, Alex',
    dosAndDonts: ['Keep it concise'],
    language: 'en',
  };

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(Office.context.roamingSettings.saveAsync).mockImplementation(
      (cb?: (result: { status: string }) => void) => {
        cb?.({ status: 'succeeded' });
      }
    );
  });

  it('SaveStyleProfile_WithValidProfile_StoresJsonAndSaves', async () => {
    await saveStyleProfile(profile);
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('styleProfile', JSON.stringify(profile));
    expect(Office.context.roamingSettings.saveAsync).toHaveBeenCalled();
  });

  it('SaveStyleProfile_WhenSaveAsyncFails_ThrowsError', async () => {
    vi.mocked(Office.context.roamingSettings.saveAsync).mockImplementation(
      (cb?: (result: { status: string; error?: { message: string } }) => void) => {
        cb?.({ status: 'failed', error: { message: 'Network error' } });
      }
    );
    await expect(saveStyleProfile(profile)).rejects.toThrow('Failed to save style profile: Network error');
  });

  it('SaveStyleProfile_WithOversizedProfile_ThrowsWithoutSaving', async () => {
    const oversized: StyleProfile = {
      ...profile,
      dosAndDonts: Array.from({ length: 500 }, (_, i) => `Do not repeat rule number ${i} ever again`),
    };
    await expect(saveStyleProfile(oversized)).rejects.toThrow(/exceeds/i);
    expect(Office.context.roamingSettings.set).not.toHaveBeenCalledWith('styleProfile', expect.anything());
  });

  it('SaveStyleProfile_WithMultiByteContentOverByteLimitButUnderCodeUnitLimit_Throws', async () => {
    // Each '🎉' is 1 UTF-16 code unit... no — it's a surrogate pair (2 code
    // units) encoding to 4 UTF-8 bytes. Use a BMP CJK character instead: 1
    // UTF-16 code unit (counted by `.length`) but 3 UTF-8 bytes. A profile
    // sized so `.length` reports comfortably under MAX_STYLE_PROFILE_BYTES,
    // while the real UTF-8 byte count exceeds it, must still be rejected —
    // proving the guard measures bytes, not UTF-16 code units.
    const multiByte: StyleProfile = {
      ...profile,
      signature: '漢'.repeat(900), // .length === 900, UTF-8 bytes === 2700
    };
    const codeUnitLength = JSON.stringify(multiByte).length;
    const byteLength = new TextEncoder().encode(JSON.stringify(multiByte)).length;
    expect(codeUnitLength).toBeLessThan(2048);
    expect(byteLength).toBeGreaterThan(2048);

    await expect(saveStyleProfile(multiByte)).rejects.toThrow(/exceeds/i);
    expect(Office.context.roamingSettings.set).not.toHaveBeenCalledWith('styleProfile', expect.anything());
  });
});
