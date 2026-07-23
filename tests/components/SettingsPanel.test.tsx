import React from 'react';
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { SettingsPanel } from '../../src/taskpane/components/SettingsPanel';

vi.mock('../../src/taskpane/settings', async () => {
  const actual = await vi.importActual<typeof import('../../src/taskpane/settings')>('../../src/taskpane/settings');
  return {
    ...actual,
    loadSettings: vi.fn(() => ({ baseUrl: 'https://api.openai.com/v1', apiKey: '', model: 'gpt-4o-mini', graphClientId: '', autoAnalyze: false })),
    saveSettings: vi.fn().mockResolvedValue(undefined),
    loadStyleProfile: vi.fn(() => null),
    saveStyleProfile: vi.fn().mockResolvedValue(undefined),
  };
});

vi.mock('../../src/taskpane/mailbox-adapter', () => ({
  reconnectGraphAdapter: vi.fn().mockResolvedValue({ type: 'graph' }),
  disconnectGraphAdapter: vi.fn().mockResolvedValue({ type: 'unavailable' }),
  getConnectedAccountName: vi.fn().mockResolvedValue('user@corp.com'),
}));

vi.mock('../../src/taskpane/policy', async () => {
  const actual = await vi.importActual<typeof import('../../src/taskpane/policy')>('../../src/taskpane/policy');
  return {
    ...actual,
    loadPolicy: vi.fn().mockResolvedValue({}),
  };
});

vi.mock('../../src/taskpane/ai-client', async () => {
  const actual = await vi.importActual<typeof import('../../src/taskpane/ai-client')>('../../src/taskpane/ai-client');
  return {
    ...actual,
    listModels: vi.fn().mockResolvedValue([]),
  };
});

import { loadSettings, saveSettings, loadStyleProfile, saveStyleProfile } from '../../src/taskpane/settings';
import { loadPolicy } from '../../src/taskpane/policy';
import { listModels } from '../../src/taskpane/ai-client';
import {
  reconnectGraphAdapter,
  disconnectGraphAdapter,
  getConnectedAccountName,
} from '../../src/taskpane/mailbox-adapter';

describe('SettingsPanel', () => {
  const onSave = vi.fn();
  const onClose = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: 'https://api.openai.com/v1', apiKey: '', model: 'gpt-4o-mini', graphClientId: '', autoAnalyze: false });
    vi.mocked(loadPolicy).mockResolvedValue({});
    vi.mocked(listModels).mockResolvedValue([]);
  });

  it('SettingsPanel_WhenRendered_ShowsAllFields', () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    expect(screen.queryByText(/base url/i)).not.toBeNull();
    expect(screen.queryByText(/api key/i)).not.toBeNull();
    expect(screen.queryByText(/^model$/i)).not.toBeNull();
  });

  it('SettingsPanel_WhenSaveClicked_CallsSaveSettingsAndOnSave', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalled());
    expect(onSave).toHaveBeenCalled();
  });

  it('SettingsPanel_ToggleAutoAnalyze_UpdatesAndSaves', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('switch', { name: /auto-analyze emails/i }));
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalled());
    expect(saveSettings).toHaveBeenCalledWith(expect.objectContaining({ autoAnalyze: true }));
  });

  it('SettingsPanel_ToggleBlockAiOnClassifiedEmails_UpdatesAndSaves', async () => {
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'https://api.openai.com/v1',
      apiKey: '',
      model: 'gpt-4o-mini',
      graphClientId: '',
      autoAnalyze: false,
      purviewFilterEnabled: true,
    });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /advanced/i }));
    fireEvent.click(screen.getByRole('switch', { name: /block ai on classified emails/i }));
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalled());
    expect(saveSettings).toHaveBeenCalledWith(expect.objectContaining({ purviewFilterEnabled: false }));
  });

  it('SettingsPanel_ToggleRedactionEnabled_UpdatesAndSaves', async () => {
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'https://api.openai.com/v1',
      apiKey: '',
      model: 'gpt-4o-mini',
      graphClientId: '',
      autoAnalyze: false,
      purviewFilterEnabled: true,
      themePreference: 'system',
      redactionEnabled: true,
    });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /advanced/i }));
    fireEvent.click(screen.getByRole('switch', { name: /redact sensitive content/i }));
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalled());
    expect(saveSettings).toHaveBeenCalledWith(expect.objectContaining({ redactionEnabled: false }));
  });

  it('SettingsPanel_ToggleTelemetryEnabled_UpdatesAndSaves', async () => {
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'https://api.openai.com/v1',
      apiKey: '',
      model: 'gpt-4o-mini',
      graphClientId: '',
      autoAnalyze: false,
      purviewFilterEnabled: true,
      themePreference: 'system',
      redactionEnabled: true,
      telemetryEnabled: false,
      telemetryEndpoint: '',
      telemetryToken: '',
    });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /advanced/i }));
    fireEvent.click(screen.getByRole('switch', { name: /send operational telemetry/i }));
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalled());
    expect(saveSettings).toHaveBeenCalledWith(expect.objectContaining({ telemetryEnabled: true }));
  });

  it('SettingsPanel_EditTelemetryEndpointAndToken_UpdatesAndSaves', async () => {
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'https://api.openai.com/v1',
      apiKey: '',
      model: 'gpt-4o-mini',
      graphClientId: '',
      autoAnalyze: false,
      purviewFilterEnabled: true,
      themePreference: 'system',
      redactionEnabled: true,
      telemetryEnabled: false,
      telemetryEndpoint: '',
      telemetryToken: '',
    });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /advanced/i }));
    fireEvent.change(screen.getByLabelText(/telemetry endpoint/i), {
      target: { value: 'https://langfuse.internal/api/public/otel/v1/traces' },
    });
    fireEvent.change(screen.getByLabelText(/telemetry token/i), {
      target: { value: 'Basic abc123' },
    });
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalled());
    expect(saveSettings).toHaveBeenCalledWith(
      expect.objectContaining({
        telemetryEndpoint: 'https://langfuse.internal/api/public/otel/v1/traces',
        telemetryToken: 'Basic abc123',
      })
    );
  });

  it('SettingsPanel_TelemetryTokenFieldLockedByPolicy_InputIsDisabled', async () => {
    vi.mocked(loadPolicy).mockResolvedValue({ locked: ['telemetryToken'] });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /advanced/i }));
    await waitFor(() => expect(screen.getByLabelText(/telemetry token/i)).toBeDisabled());
  });

  it('SettingsPanel_TelemetryEnabledFieldHiddenByPolicy_SwitchNotRendered', async () => {
    vi.mocked(loadPolicy).mockResolvedValue({ hidden: ['telemetryEnabled'] });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /advanced/i }));
    await waitFor(() =>
      expect(screen.queryByRole('switch', { name: /send operational telemetry/i })).toBeNull()
    );
  });

  it('SettingsPanel_PurviewFilterFieldLockedByPolicy_SwitchIsDisabled', async () => {
    vi.mocked(loadPolicy).mockResolvedValue({ purviewFilterEnabled: true, locked: ['purviewFilterEnabled'] });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /advanced/i }));
    await waitFor(() =>
      expect(screen.getByRole('switch', { name: /block ai on classified emails/i })).toBeDisabled()
    );
  });

  it('SettingsPanel_WhenSaveAsyncFails_ShowsErrorMessage', async () => {
    vi.mocked(saveSettings).mockRejectedValue(new Error('Network error'));
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(screen.queryByText('Network error')).not.toBeNull());
    expect(onSave).not.toHaveBeenCalled();
  });

  it('SettingsPanel_WhenCancelClicked_CallsOnClose', () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('button', { name: /cancel/i }));
    expect(onClose).toHaveBeenCalled();
  });

  it('SettingsPanel_WhenBaseUrlIsHttpRemote_ShowsHttpsErrorAndDoesNotSave', async () => {
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: 'http://api.openai.com/v1', apiKey: 'sk-test', model: 'gpt-4o-mini', graphClientId: '', autoAnalyze: false });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(screen.queryByText(/base url must use https/i)).not.toBeNull());
    expect(saveSettings).not.toHaveBeenCalled();
    expect(onSave).not.toHaveBeenCalled();
  });

  it('SettingsPanel_WhenBaseUrlIsHttpLocalhost_SavesSettings', async () => {
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: 'http://localhost:11434/v1', apiKey: '', model: 'llama3', graphClientId: '' });
    vi.mocked(saveSettings).mockResolvedValue(undefined);
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalled());
    expect(onSave).toHaveBeenCalled();
  });

  it('SettingsPanel_WhenNoPolicy_DoesNotShowOrgBanner', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    await waitFor(() => expect(loadPolicy).toHaveBeenCalled());
    expect(screen.queryByText(/managed by your organization/i)).toBeNull();
  });

  it('SettingsPanel_WhenFieldLocked_DisablesInputAndShowsOrgBanner', async () => {
    vi.mocked(loadPolicy).mockResolvedValue({ baseUrl: 'https://org.example.com/v1', locked: ['baseUrl'] });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    await waitFor(() => expect(screen.queryByText(/managed by your organization/i)).not.toBeNull());
    const baseUrlInput = screen.getByDisplayValue('https://org.example.com/v1');
    expect(baseUrlInput).toBeDisabled();
  });

  it('SettingsPanel_WhenFieldHidden_DoesNotRenderField', async () => {
    vi.mocked(loadPolicy).mockResolvedValue({ apiKey: 'org-key', hidden: ['apiKey'] });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    await waitFor(() => expect(screen.queryByText(/managed by your organization/i)).not.toBeNull());
    expect(screen.queryByText(/^api key$/i)).toBeNull();
  });

  it('SettingsPanel_WhenSaving_SavesImposedValueNotStaleUserValue', async () => {
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: 'https://user.example.com/v1', apiKey: '', model: 'gpt-4o-mini', graphClientId: '', autoAnalyze: false });
    vi.mocked(loadPolicy).mockResolvedValue({ baseUrl: 'https://org.example.com/v1', locked: ['baseUrl'] });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    await waitFor(() => expect(screen.getByDisplayValue('https://org.example.com/v1')).not.toBeNull());
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalled());
    expect(saveSettings).toHaveBeenCalledWith(expect.objectContaining({ baseUrl: 'https://org.example.com/v1' }));
  });

  it('SettingsPanel_WhenOpened_LoadsModelsAndPopulatesCombobox', async () => {
    vi.mocked(listModels).mockResolvedValue(['gpt-4o-mini', 'gpt-oss-120b']);
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    await waitFor(() => expect(listModels).toHaveBeenCalled());
    fireEvent.click(screen.getByRole('combobox', { name: /model/i }));
    expect(await screen.findByRole('option', { name: 'gpt-oss-120b' })).not.toBeNull();
  });

  // Longer timeout: this chains combobox-open + option-select + save + a
  // waitFor, and has been observed to occasionally exceed Vitest's 5000ms
  // default under CI runner load even though it's ~1.5s locally — see PR #3
  // CI history. Not a logic issue with the test itself, just headroom.
  it('SettingsPanel_WhenModelOptionSelected_UpdatesSettingsModel', async () => {
    vi.mocked(listModels).mockResolvedValue(['gpt-4o-mini', 'gpt-oss-120b']);
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    await waitFor(() => expect(listModels).toHaveBeenCalled());
    fireEvent.click(screen.getByRole('combobox', { name: /model/i }));
    fireEvent.click(await screen.findByRole('option', { name: 'gpt-oss-120b' }));
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalledWith(expect.objectContaining({ model: 'gpt-oss-120b' })));
  }, 15000);

  it('SettingsPanel_WhenListModelsFails_ShowsDiscreetErrorAndAllowsFreeText', async () => {
    vi.mocked(listModels).mockRejectedValue(new Error('Not Found'));
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    await waitFor(() => expect(listModels).toHaveBeenCalled());
    expect(await screen.findByText(/could not load models/i)).not.toBeNull();
    const combobox = screen.getByRole('combobox', { name: /model/i });
    fireEvent.change(combobox, { target: { value: 'custom-model' } });
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalledWith(expect.objectContaining({ model: 'custom-model' })));
  });

  it('SettingsPanel_WhenRefreshClicked_ReloadsModels', async () => {
    vi.mocked(listModels).mockResolvedValue(['gpt-4o-mini']);
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    await waitFor(() => expect(listModels).toHaveBeenCalledTimes(1));
    fireEvent.click(screen.getByRole('button', { name: /refresh models/i }));
    await waitFor(() => expect(listModels).toHaveBeenCalledTimes(2));
  });

  // Bug 5: refresh worked but gave no visible feedback (identical reload → the
  // user perceived "nothing happened"). Loading models must confirm the outcome.
  it('SettingsPanel_WhenModelsLoad_ShowsLoadedCountFeedback', async () => {
    vi.mocked(listModels).mockResolvedValue(['gpt-4o-mini', 'gpt-oss-120b']);
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    expect(await screen.findByText(/2 models loaded/i)).not.toBeNull();
  });

  it('SettingsPanel_WhenEndpointReturnsNoModels_ShowsManualEntryHint', async () => {
    vi.mocked(listModels).mockResolvedValue([]);
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    expect(await screen.findByText(/no models/i)).not.toBeNull();
  });

  it('SettingsPanel_WhenModelFieldLocked_DisablesCombobox', async () => {
    vi.mocked(loadPolicy).mockResolvedValue({ model: 'org-model', locked: ['model'] });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    await waitFor(() => expect(screen.queryByText(/managed by your organization/i)).not.toBeNull());
    const combobox = screen.getByRole('combobox', { name: /model/i });
    expect(combobox).toBeDisabled();
    expect(listModels).not.toHaveBeenCalled();
  });

  it('SettingsPanel_WhenModelFieldHidden_DoesNotRenderComboboxOrFetch', async () => {
    vi.mocked(loadPolicy).mockResolvedValue({ model: 'org-model', hidden: ['model'] });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    await waitFor(() => expect(screen.queryByText(/managed by your organization/i)).not.toBeNull());
    expect(screen.queryByRole('combobox', { name: /model/i })).toBeNull();
    expect(listModels).not.toHaveBeenCalled();
  });

  it('SettingsPanel_ByDefault_ShowsAiTabWithModelField', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    expect(screen.getByRole('tab', { name: /ai model/i })).not.toBeNull();
    expect(screen.getByLabelText(/base url/i)).not.toBeNull();
  });

  it('SettingsPanel_WhenMailboxTabSelected_ShowsMailboxControls', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /mailbox/i }));
    expect(await screen.findByText(/switch account/i)).not.toBeNull();
  });

  it('SettingsPanel_WhenAdvancedTabSelected_ShowsGraphClientId', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /advanced/i }));
    expect(await screen.findByLabelText(/graph client id/i)).not.toBeNull();
  });
});

describe('SettingsPanel appearance (Axis 12: dark mode)', () => {
  const onSave = vi.fn();
  const onClose = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'https://api.openai.com/v1',
      apiKey: '',
      model: 'gpt-4o-mini',
      graphClientId: '',
      autoAnalyze: false,
      purviewFilterEnabled: true,
      themePreference: 'system',
    });
    vi.mocked(loadPolicy).mockResolvedValue({});
    vi.mocked(listModels).mockResolvedValue([]);
  });

  it('SettingsPanel_WhenRendered_ShowsAppearanceSectionWithSystemSelected', () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    expect(screen.getByText(/appearance/i)).not.toBeNull();
    expect(screen.getByRole('radio', { name: /^system$/i })).toBeChecked();
    expect(screen.getByRole('radio', { name: /^light$/i })).not.toBeChecked();
    expect(screen.getByRole('radio', { name: /^dark$/i })).not.toBeChecked();
  });

  it('SettingsPanel_AppearanceVisibleRegardlessOfSelectedTab', () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /writing style/i }));
    expect(screen.getByText(/appearance/i)).not.toBeNull();
  });

  it('SettingsPanel_WhenDarkSelected_SavesThemePreferenceDark', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('radio', { name: /^dark$/i }));
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() =>
      expect(saveSettings).toHaveBeenCalledWith(expect.objectContaining({ themePreference: 'dark' }))
    );
  });

  it('SettingsPanel_WhenLightSelected_SavesThemePreferenceLight', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('radio', { name: /^light$/i }));
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() =>
      expect(saveSettings).toHaveBeenCalledWith(expect.objectContaining({ themePreference: 'light' }))
    );
  });
});

describe('SettingsPanel mailbox access', () => {
  const onSave = vi.fn();
  const onClose = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: 'https://api.openai.com/v1', apiKey: '', model: 'gpt-4o-mini', graphClientId: '', autoAnalyze: false });
    vi.mocked(loadPolicy).mockResolvedValue({});
    vi.mocked(listModels).mockResolvedValue([]);
    vi.mocked(loadStyleProfile).mockReturnValue(null);
    vi.mocked(saveStyleProfile).mockResolvedValue(undefined);
    vi.mocked(getConnectedAccountName).mockResolvedValue('user@corp.com');
    vi.mocked(reconnectGraphAdapter).mockResolvedValue({ type: 'graph' } as never);
  });

  it('SettingsPanel_WhenRendered_ShowsMailboxAccessSection', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /mailbox/i }));
    expect(await screen.findByText(/mailbox access/i)).not.toBeNull();
    expect(screen.getByRole('button', { name: /switch account/i })).not.toBeNull();
    expect(screen.getByRole('button', { name: /re-grant permissions/i })).not.toBeNull();
  });

  it('SettingsPanel_WhenConnected_ShowsAccountName', async () => {
    vi.mocked(getConnectedAccountName).mockResolvedValue('user@corp.com');
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /mailbox/i }));
    expect(await screen.findByText(/user@corp\.com/)).not.toBeNull();
  });

  it('SettingsPanel_WhenSwitchAccountClicked_CallsReconnectSwitch', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /mailbox/i }));
    fireEvent.click(await screen.findByRole('button', { name: /switch account/i }));
    await waitFor(() =>
      expect(reconnectGraphAdapter).toHaveBeenCalledWith(expect.anything(), 'switch_account')
    );
  });

  it('SettingsPanel_WhenRegrantClicked_CallsReconnectExpand', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /mailbox/i }));
    fireEvent.click(await screen.findByRole('button', { name: /re-grant permissions/i }));
    await waitFor(() =>
      expect(reconnectGraphAdapter).toHaveBeenCalledWith(expect.anything(), 'expand_permissions')
    );
  });

  it('SettingsPanel_WhenReconnectSucceeds_ShowsConfirmationFeedback', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /mailbox/i }));
    fireEvent.click(await screen.findByRole('button', { name: /switch account/i }));
    expect(await screen.findByText(/reconnected/i)).not.toBeNull();
  });

  it('SettingsPanel_WhenReconnectFails_ShowsErrorFeedback', async () => {
    vi.mocked(reconnectGraphAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /mailbox/i }));
    fireEvent.click(await screen.findByRole('button', { name: /switch account/i }));
    expect(await screen.findByText(/reconnection failed/i)).not.toBeNull();
  });

  it('SettingsPanel_WhenDisconnectClicked_CallsDisconnectAndConfirms', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /mailbox/i }));
    fireEvent.click(await screen.findByRole('button', { name: /disconnect/i }));
    await waitFor(() => expect(disconnectGraphAdapter).toHaveBeenCalled());
    expect(await screen.findByText(/^disconnected\.?$/i)).not.toBeNull();
  });
});

describe('SettingsPanel writing style', () => {
  const onSave = vi.fn();
  const onClose = vi.fn();
  const SAMPLE = {
    tone: 'Formal', length: 'Short', greeting: 'Hi', signature: 'Best',
    language: 'English', dosAndDonts: [] as string[],
  };

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: 'https://api.openai.com/v1', apiKey: '', model: 'gpt-4o-mini', graphClientId: '', autoAnalyze: false });
    vi.mocked(loadPolicy).mockResolvedValue({});
    vi.mocked(listModels).mockResolvedValue([]);
    vi.mocked(saveSettings).mockResolvedValue(undefined);
    vi.mocked(saveStyleProfile).mockResolvedValue(undefined);
    vi.mocked(getConnectedAccountName).mockResolvedValue(null);
  });

  it('SettingsPanel_WhenRendered_ShowsWritingStyleSection', async () => {
    vi.mocked(loadStyleProfile).mockReturnValue({ ...SAMPLE });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /writing style/i }));
    expect(await screen.findByRole('heading', { name: /writing style/i })).not.toBeNull();
  });

  it('SettingsPanel_WhenSaved_PersistsStyleProfile', async () => {
    vi.mocked(loadStyleProfile).mockReturnValue({ ...SAMPLE });
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('tab', { name: /writing style/i }));
    fireEvent.change(await screen.findByLabelText(/greeting/i), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /^save$/i }));
    await waitFor(() =>
      expect(saveStyleProfile).toHaveBeenCalledWith(expect.objectContaining({ greeting: 'Hello' }))
    );
  });

  it('SettingsPanel_WhenStyleProfileTooLarge_ShowsError', async () => {
    vi.mocked(loadStyleProfile).mockReturnValue({
      tone: '', length: '', greeting: '', signature: '', language: '', dosAndDonts: [],
    });
    vi.mocked(saveStyleProfile).mockRejectedValueOnce(
      new Error('Style profile exceeds the 2048-byte limit (3000 bytes).')
    );
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('button', { name: /^save$/i }));
    expect(await screen.findByText(/2048-byte limit/i)).not.toBeNull();
  });
});
