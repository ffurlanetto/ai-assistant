import { describe, it, expect, vi, beforeEach } from 'vitest';
import { loadSettings, saveSettings } from '../src/taskpane/settings';

describe('loadSettings', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('LoadSettings_WithNoStoredValues_ReturnsDefaults', () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    const settings = loadSettings();
    expect(settings.baseUrl).toBe('https://api.openai.com/v1');
    expect(settings.apiKey).toBe('');
    expect(settings.model).toBe('gpt-4o-mini');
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

describe('saveSettings', () => {
  it('SaveSettings_WithValidSettings_CallsSetForEachKeyAndSavesAsync', async () => {
    await saveSettings({ baseUrl: 'https://api.openai.com/v1', apiKey: 'sk-test', model: 'gpt-4' });
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('baseUrl', 'https://api.openai.com/v1');
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('apiKey', 'sk-test');
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith('model', 'gpt-4');
    expect(Office.context.roamingSettings.saveAsync).toHaveBeenCalled();
  });

  it('SaveSettings_WhenSaveAsyncFails_ThrowsError', async () => {
    vi.mocked(Office.context.roamingSettings.saveAsync).mockImplementation(
      (cb?: (result: { status: string; error?: { message: string } }) => void) => {
        cb?.({ status: 'failed', error: { message: 'Network error' } });
      }
    );
    await expect(
      saveSettings({ baseUrl: 'https://api.openai.com/v1', apiKey: 'sk', model: 'gpt-4' })
    ).rejects.toThrow('Failed to save settings: Network error');
  });
});
