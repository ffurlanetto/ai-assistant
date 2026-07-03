import React from 'react';
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { FluentProvider } from '@fluentui/react-components';
import { ChatPanel } from '../../src/taskpane/components/ChatPanel';
import { bnpLightTheme } from '../../src/taskpane/theme';

vi.mock('../../src/taskpane/office-mail', () => ({
  getEmailContext: vi.fn().mockResolvedValue(null),
  hasActiveMailItem: vi.fn(() => false),
  addItemChangedHandler: vi.fn(),
  removeItemChangedHandler: vi.fn(),
}));

vi.mock('../../src/taskpane/mailbox-adapter', () => ({
  detectAdapter: vi.fn().mockResolvedValue({ type: 'officejs' }),
  connectGraphAdapter: vi.fn(),
  elevateGraphAdapter: vi.fn(),
  reconnectGraphAdapter: vi.fn().mockResolvedValue({ type: 'graph' }),
  disconnectGraphAdapter: vi.fn().mockResolvedValue({ type: 'unavailable' }),
  getConnectedAccountName: vi.fn().mockResolvedValue('user@corp.com'),
  isGraphConsentError: vi.fn(() => false),
  getConsentScopes: vi.fn(() => []),
}));

vi.mock('../../src/taskpane/agent-loop', () => ({
  runAgentLoop: vi.fn().mockResolvedValue({ text: 'Here is your answer.', sources: [] }),
  buildSystemPrompt: vi.fn().mockReturnValue('System prompt'),
  distillStyleProfile: vi.fn(),
  EMAIL_TOOLS: [],
}));

vi.mock('../../src/taskpane/settings', () => {
  const loadSettings = vi.fn().mockReturnValue({
    baseUrl: 'https://api.openai.com/v1',
    apiKey: 'sk-test',
    model: 'gpt-4o-mini',
  });
  // Mirrors the real resolveSettings/applyPolicy resolution order (imposed
  // policy field > stored/user setting) against whatever `loadSettings` is
  // currently mocked to return, so tests can prove imposed policy values win
  // on the live path without pulling in the real Office roamingSettings I/O.
  const resolveSettings = vi.fn(
    (policy: { baseUrl?: string; apiKey?: string; model?: string } = {}) => {
      const settings = loadSettings();
      return {
        ...settings,
        ...(policy.baseUrl !== undefined ? { baseUrl: policy.baseUrl } : {}),
        ...(policy.apiKey !== undefined ? { apiKey: policy.apiKey } : {}),
        ...(policy.model !== undefined ? { model: policy.model } : {}),
      };
    }
  );
  return {
    loadSettings,
    resolveSettings,
    loadStyleProfile: vi.fn().mockReturnValue(null),
    saveStyleProfile: vi.fn().mockResolvedValue(undefined),
    isLoopbackBaseUrl: (url: string) => {
      try {
        return ['localhost', '127.0.0.1', '[::1]', '::1'].includes(new URL(url).hostname.toLowerCase());
      } catch {
        return false;
      }
    },
  };
});

import {
  getEmailContext,
  hasActiveMailItem,
  addItemChangedHandler,
  removeItemChangedHandler,
} from '../../src/taskpane/office-mail';
import { runAgentLoop, distillStyleProfile } from '../../src/taskpane/agent-loop';
import { loadSettings, resolveSettings, loadStyleProfile, saveStyleProfile } from '../../src/taskpane/settings';
import {
  detectAdapter,
  connectGraphAdapter,
  elevateGraphAdapter,
  reconnectGraphAdapter,
  disconnectGraphAdapter,
  getConnectedAccountName,
  isGraphConsentError,
  getConsentScopes,
} from '../../src/taskpane/mailbox-adapter';

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={bnpLightTheme}>{ui}</FluentProvider>);
}

describe('ChatPanel', () => {
  const onSettings = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(getEmailContext).mockResolvedValue(null);
    vi.mocked(runAgentLoop).mockResolvedValue({ text: 'Here is your answer.', sources: [] });
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'https://api.openai.com/v1',
      apiKey: 'sk-test',
      model: 'gpt-4o-mini',
      graphClientId: '',
    });
    vi.mocked(loadStyleProfile).mockReturnValue(null);
    vi.mocked(saveStyleProfile).mockResolvedValue(undefined);
    vi.mocked(isGraphConsentError).mockReturnValue(false);
    vi.mocked(getConsentScopes).mockReturnValue([]);
  });

  it('ChatPanel_OnMount_ShowsAccessBadge', async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/access/i)).not.toBeNull());
  });

  it('ChatPanel_WithAppNameProp_RendersProvidedName', () => {
    wrap(<ChatPanel onSettings={onSettings} appName="Acme Mail AI" />);
    expect(screen.queryByText('Acme Mail AI')).not.toBeNull();
    expect(screen.queryByText('AI Assistant')).toBeNull();
  });

  it('ChatPanel_WithoutAppNameProp_RendersDefaultName', () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    expect(screen.queryByText('AI Assistant')).not.toBeNull();
  });

  it('ChatPanel_WhenUserSendsMessage_AppendsUserAndAssistantBubbles', async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Show me today emails' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText('Here is your answer.')).not.toBeNull());
    expect(screen.queryByText('Show me today emails')).not.toBeNull();
  });

  it('ChatPanel_WithImposedOrgPolicy_UsesImposedBaseUrlOverStoredSettingsOnLiveAiCall', async () => {
    // roamingSettings holds a user-stored endpoint...
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'https://stored.example/v1',
      apiKey: 'stored-key',
      model: 'stored-model',
      graphClientId: '',
    });
    // ...but the org imposes a different one via config.json. The live chat
    // path must resolve through the policy, not the raw stored value.
    wrap(
      <ChatPanel
        onSettings={onSettings}
        policy={{ baseUrl: 'https://imposed.example/v1', model: 'imposed-model' }}
      />
    );
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(runAgentLoop).toHaveBeenCalled());
    expect(resolveSettings).toHaveBeenCalledWith({
      baseUrl: 'https://imposed.example/v1',
      model: 'imposed-model',
    });
    const settingsArg = vi.mocked(runAgentLoop).mock.calls[0][2] as {
      baseUrl: string;
      apiKey: string;
      model: string;
    };
    expect(settingsArg.baseUrl).toBe('https://imposed.example/v1');
    expect(settingsArg.model).toBe('imposed-model');
    // Fields the policy doesn't touch still come from the stored setting.
    expect(settingsArg.apiKey).toBe('stored-key');
  });

  it('ChatPanel_WhenClearButtonClicked_ResetsMessages', async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));
    await waitFor(() => screen.queryByText('Here is your answer.') !== null);

    fireEvent.click(screen.getByRole('button', { name: /clear/i }));
    expect(screen.queryByText('Here is your answer.')).toBeNull();
    expect(screen.queryByText('Hello')).toBeNull();
  });

  it('ChatPanel_WhenApiKeyMissing_CallsOnSettings', async () => {
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: '', apiKey: '', model: '', graphClientId: '' });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(onSettings).toHaveBeenCalled());
    expect(runAgentLoop).not.toHaveBeenCalled();
  });

  it('ChatPanel_WhenApiKeyBlankButLoopbackBaseUrl_SendsWithoutOpeningSettings', async () => {
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'http://localhost:11434/v1',
      apiKey: '',
      model: 'gpt-oss-120b',
      graphClientId: '',
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText('Here is your answer.')).not.toBeNull());
    expect(onSettings).not.toHaveBeenCalled();
  });

  it('ChatPanel_WithEmailContext_ShowsContextPill', async () => {
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: 'Q3 Budget Review',
      from: 'boss@corp.com',
      body: 'Please review.',
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/Q3 Budget Review/)).not.toBeNull());
  });

  it('ChatPanel_WhenAgentLoopStreamsDeltas_ShowsProgressiveTextThenSettlesToFinalReply', async () => {
    vi.mocked(runAgentLoop).mockImplementation(async (_history, _adapter, _settings, _onToolStatus, onDelta) => {
      await new Promise(resolve => setTimeout(resolve, 0));
      onDelta?.('Hel');
      await new Promise(resolve => setTimeout(resolve, 0));
      onDelta?.('lo!');
      return { text: 'Hello!', sources: [] };
    });

    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hi' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText('Hel')).not.toBeNull());
    await waitFor(() => expect(screen.queryByText('Hello!')).not.toBeNull());
  });

  it('ChatPanel_WhenRunAgentLoopReturnsSources_RendersSourcesUnderTheAnswer', async () => {
    vi.mocked(runAgentLoop).mockResolvedValue({
      text: 'Here is your answer.',
      sources: [{ id: 'msg1', subject: 'Hello', from: 'alice@example.com' }],
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Summarize my inbox' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText('Here is your answer.')).not.toBeNull());
    expect(screen.queryByText('Sources')).not.toBeNull();
    expect(screen.queryByText('Hello — alice@example.com')).not.toBeNull();
  });

  it('ChatPanel_WhenRunAgentLoopReturnsNoSources_RendersNoSourcesBlock', async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hi' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText('Here is your answer.')).not.toBeNull());
    expect(screen.queryByText('Sources')).toBeNull();
  });

  it('ChatPanel_WhenAgentLoopFails_ShowsErrorMessage', async () => {
    vi.mocked(runAgentLoop).mockRejectedValue(new Error('Network error'));
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText(/something went wrong/i)).not.toBeNull());
  });

  it('ChatPanel_WhenItemChanges_RefreshesContextPill', async () => {
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: 'First subject',
      from: 'a@corp.com',
      body: 'First body.',
    });

    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/First subject/)).not.toBeNull());

    // A handler must have been registered on mount.
    expect(addItemChangedHandler).toHaveBeenCalledTimes(1);
    const registeredHandler = vi.mocked(addItemChangedHandler).mock.calls[0][0];

    // Simulate the user selecting a different email.
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: 'Second subject',
      from: 'b@corp.com',
      body: 'Second body.',
    });
    registeredHandler();

    await waitFor(() => expect(screen.queryByText(/Second subject/)).not.toBeNull());
    expect(screen.queryByText(/First subject/)).toBeNull();
  });

  it('ChatPanel_WhenAdapterUnavailable_ShowsConnectButton', async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /connect account/i })).not.toBeNull()
    );
  });

  it('ChatPanel_WhenConnectSucceeds_ShowsFullAccessBadge', async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    vi.mocked(connectGraphAdapter).mockResolvedValue({ type: 'graph' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /connect account/i })).not.toBeNull()
    );
    fireEvent.click(screen.getByRole('button', { name: /connect account/i }));
    await waitFor(() => expect(screen.queryByText(/full access/i)).not.toBeNull());
  });

  it('ChatPanel_WhenBadgeClickedWhileUnavailable_TriggersConnect', async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    vi.mocked(connectGraphAdapter).mockResolvedValue({ type: 'graph' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/not connected/i)).not.toBeNull());

    fireEvent.click(screen.getByText(/not connected/i));

    await waitFor(() => expect(connectGraphAdapter).toHaveBeenCalled());
    await waitFor(() => expect(screen.queryByText(/full access/i)).not.toBeNull());
  });

  it('ChatPanel_WhenToolNeedsConsent_ShowsGrantPermissionButtonThenElevates', async () => {
    vi.mocked(isGraphConsentError).mockReturnValue(true);
    vi.mocked(runAgentLoop).mockRejectedValue(new Error('needs consent'));
    vi.mocked(elevateGraphAdapter).mockResolvedValue({ type: 'graph' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Label this email' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /grant permission/i })).not.toBeNull()
    );

    fireEvent.click(screen.getByRole('button', { name: /grant permission/i }));

    await waitFor(() => expect(elevateGraphAdapter).toHaveBeenCalled());
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /grant permission/i })).toBeNull()
    );
  });

  it('ChatPanel_WhenToolNeedsConsent_ElevatesOnlyTheSpecificScopeTheToolNeeded', async () => {
    // I1: a label/delete tool only needs MailboxSettings.ReadWrite — the
    // re-consent popup must request only that, never the full feature-scope
    // bundle (which would drag in the admin-consent-only
    // RecordsManagement.ReadWrite.All and break "Grant permission" for a
    // non-admin user).
    vi.mocked(isGraphConsentError).mockReturnValue(true);
    vi.mocked(getConsentScopes).mockReturnValue(['MailboxSettings.ReadWrite']);
    vi.mocked(runAgentLoop).mockRejectedValue(new Error('needs consent'));
    vi.mocked(elevateGraphAdapter).mockResolvedValue({ type: 'graph' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Label this email' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /grant permission/i })).not.toBeNull()
    );

    fireEvent.click(screen.getByRole('button', { name: /grant permission/i }));

    await waitFor(() =>
      expect(elevateGraphAdapter).toHaveBeenCalledWith(
        expect.anything(),
        ['MailboxSettings.ReadWrite']
      )
    );
  });

  it('ChatPanel_WhenConnectFails_ShowsError', async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    vi.mocked(connectGraphAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /connect account/i })).not.toBeNull()
    );
    fireEvent.click(screen.getByRole('button', { name: /connect account/i }));
    await waitFor(() => expect(screen.queryByText(/connection failed/i)).not.toBeNull());
  });

  describe('style coaching and memory', () => {
    async function sendAndAwaitReply() {
      await waitFor(() => screen.queryByRole('textbox') !== null);
      fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Draft a reply' } });
      fireEvent.click(screen.getByRole('button', { name: /send/i }));
      await waitFor(() => expect(screen.queryByText('Here is your answer.')).not.toBeNull());
    }

    it('ChatPanel_BeforeAnyDraft_HidesRememberStyleButton', async () => {
      wrap(<ChatPanel onSettings={onSettings} />);
      await waitFor(() => screen.queryByRole('textbox') !== null);
      expect(screen.queryByRole('button', { name: /remember this style/i })).toBeNull();
    });

    it('ChatPanel_AfterADraftExists_ShowsRememberStyleButton', async () => {
      wrap(<ChatPanel onSettings={onSettings} />);
      await sendAndAwaitReply();
      expect(screen.queryByRole('button', { name: /remember this style/i })).not.toBeNull();
    });

    it('ChatPanel_WhenRememberStyleClicked_DistillsAndSavesProfile', async () => {
      const profile = {
        tone: 'formal',
        length: 'short',
        greeting: 'Dear',
        signature: 'Best regards',
        dosAndDonts: ['Avoid slang'],
        language: 'en',
      };
      vi.mocked(distillStyleProfile).mockResolvedValue(profile);

      wrap(<ChatPanel onSettings={onSettings} />);
      await sendAndAwaitReply();

      fireEvent.click(screen.getByRole('button', { name: /remember this style/i }));

      await waitFor(() => expect(saveStyleProfile).toHaveBeenCalledWith(profile));
      expect(distillStyleProfile).toHaveBeenCalled();
      await waitFor(() => expect(screen.queryByText(/style saved/i)).not.toBeNull());
    });

    it('ChatPanel_WhenDistillFails_ShowsErrorFeedback', async () => {
      vi.mocked(distillStyleProfile).mockRejectedValue(new Error('bad json'));

      wrap(<ChatPanel onSettings={onSettings} />);
      await sendAndAwaitReply();

      fireEvent.click(screen.getByRole('button', { name: /remember this style/i }));

      await waitFor(() => expect(screen.queryByText(/couldn't save/i)).not.toBeNull());
      expect(saveStyleProfile).not.toHaveBeenCalled();
    });

    it('ChatPanel_WhenToneOptionSelected_SendsRefinementInstructionThroughAgentLoop', async () => {
      wrap(<ChatPanel onSettings={onSettings} />);
      await sendAndAwaitReply();
      vi.mocked(runAgentLoop).mockResolvedValue({ text: 'Here is the more formal draft.', sources: [] });

      fireEvent.click(screen.getByRole('combobox', { name: /tone/i }));
      fireEvent.click(await screen.findByRole('option', { name: /more formal/i }));

      await waitFor(() =>
        expect(screen.queryByText('Here is the more formal draft.')).not.toBeNull()
      );
      expect(runAgentLoop).toHaveBeenCalledTimes(2);
      const lastCallMessages = vi.mocked(runAgentLoop).mock.calls[1][0];
      expect(lastCallMessages.some(m => /more formal/i.test(m.content))).toBe(true);
    });

    it('ChatPanel_WhenLengthOptionSelected_SendsRefinementInstructionThroughAgentLoop', async () => {
      wrap(<ChatPanel onSettings={onSettings} />);
      await sendAndAwaitReply();
      vi.mocked(runAgentLoop).mockResolvedValue({ text: 'Here is the shorter draft.', sources: [] });

      fireEvent.click(screen.getByRole('combobox', { name: /length/i }));
      fireEvent.click(await screen.findByRole('option', { name: /^short$/i }));

      await waitFor(() => expect(screen.queryByText('Here is the shorter draft.')).not.toBeNull());
      expect(runAgentLoop).toHaveBeenCalledTimes(2);
    });
  });
});

describe('ChatPanel account menu', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(getEmailContext).mockResolvedValue(null);
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'graph' } as never);
    vi.mocked(reconnectGraphAdapter).mockResolvedValue({ type: 'graph' } as never);
    vi.mocked(disconnectGraphAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    vi.mocked(getConnectedAccountName).mockResolvedValue('user@corp.com');
    vi.mocked(loadStyleProfile).mockReturnValue(null);
  });

  it('ChatPanel_WhenConnected_BadgeMenuOffersSwitchAndExpand', async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    const trigger = await screen.findByRole('button', { name: /account menu/i });
    fireEvent.click(trigger);
    expect(await screen.findByRole('menuitem', { name: /switch account/i })).not.toBeNull();
    expect(screen.getByRole('menuitem', { name: /grant more permissions/i })).not.toBeNull();
    expect(screen.getByRole('menuitem', { name: /manage in settings/i })).not.toBeNull();
  });

  it('ChatPanel_WhenSwitchAccountClicked_CallsReconnectWithSwitchIntent', async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole('button', { name: /account menu/i }));
    fireEvent.click(await screen.findByRole('menuitem', { name: /switch account/i }));
    await waitFor(() =>
      expect(reconnectGraphAdapter).toHaveBeenCalledWith(expect.anything(), 'switch_account')
    );
  });

  it('ChatPanel_WhenGrantMoreClicked_CallsReconnectWithExpandIntent', async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole('button', { name: /account menu/i }));
    fireEvent.click(await screen.findByRole('menuitem', { name: /grant more permissions/i }));
    await waitFor(() =>
      expect(reconnectGraphAdapter).toHaveBeenCalledWith(expect.anything(), 'expand_permissions')
    );
  });

  it('ChatPanel_WhenManageInSettingsClicked_CallsOnSettings', async () => {
    const onSettings = vi.fn();
    wrap(<ChatPanel onSettings={onSettings} />);
    fireEvent.click(await screen.findByRole('button', { name: /account menu/i }));
    fireEvent.click(await screen.findByRole('menuitem', { name: /manage in settings/i }));
    expect(onSettings).toHaveBeenCalled();
  });

  it('ChatPanel_WhenReconnectSucceeds_ShowsConfirmationFeedback', async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole('button', { name: /account menu/i }));
    fireEvent.click(await screen.findByRole('menuitem', { name: /switch account/i }));
    expect(await screen.findByText(/reconnected/i)).not.toBeNull();
  });

  it('ChatPanel_WhenReconnectFails_ShowsErrorFeedback', async () => {
    vi.mocked(reconnectGraphAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole('button', { name: /account menu/i }));
    fireEvent.click(await screen.findByRole('menuitem', { name: /switch account/i }));
    expect(await screen.findByText(/reconnection failed/i)).not.toBeNull();
  });

  it('ChatPanel_WhenDisconnectClicked_DropsToNotConnected', async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole('button', { name: /account menu/i }));
    fireEvent.click(await screen.findByRole('menuitem', { name: /disconnect/i }));
    await waitFor(() => expect(disconnectGraphAdapter).toHaveBeenCalled());
    expect(await screen.findByText(/^disconnected\.?$/i)).not.toBeNull();
  });
});

describe('ChatPanel quick actions gating', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(getEmailContext).mockResolvedValue(null);
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'graph' } as never);
    vi.mocked(loadStyleProfile).mockReturnValue(null);
  });

  it('ChatPanel_WhenMailItemPresent_EnablesQuickActions', async () => {
    vi.mocked(hasActiveMailItem).mockReturnValue(true);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    // Even though getEmailContext resolves null (flaky body read), item presence
    // alone must enable the quick actions. The button's accessible name comes
    // from the tooltip; query by the visible label text instead.
    await waitFor(() =>
      expect(screen.getByText('Summarize').closest('button')).not.toBeDisabled()
    );
  });

  it('ChatPanel_WhenNoMailItem_DisablesQuickActions', async () => {
    vi.mocked(hasActiveMailItem).mockReturnValue(false);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await waitFor(() =>
      expect(screen.getByText('Summarize').closest('button')).toBeDisabled()
    );
  });
});
