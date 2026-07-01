import React from 'react';
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { FluentProvider, webLightTheme } from '@fluentui/react-components';
import { ChatPanel } from '../../src/taskpane/components/ChatPanel';

vi.mock('../../src/taskpane/office-mail', () => ({
  getEmailContext: vi.fn().mockResolvedValue(null),
}));

vi.mock('../../src/taskpane/mailbox-adapter', () => ({
  detectAdapter: vi.fn().mockResolvedValue({ type: 'officejs' }),
}));

vi.mock('../../src/taskpane/agent-loop', () => ({
  runAgentLoop: vi.fn().mockResolvedValue('Here is your answer.'),
  buildSystemPrompt: vi.fn().mockReturnValue('System prompt'),
  EMAIL_TOOLS: [],
}));

vi.mock('../../src/taskpane/settings', () => ({
  loadSettings: vi.fn().mockReturnValue({
    baseUrl: 'https://api.openai.com/v1',
    apiKey: 'sk-test',
    model: 'gpt-4o-mini',
  }),
}));

import { getEmailContext } from '../../src/taskpane/office-mail';
import { runAgentLoop } from '../../src/taskpane/agent-loop';
import { loadSettings } from '../../src/taskpane/settings';

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);
}

describe('ChatPanel', () => {
  const onSettings = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(getEmailContext).mockResolvedValue(null);
    vi.mocked(runAgentLoop).mockResolvedValue('Here is your answer.');
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'https://api.openai.com/v1',
      apiKey: 'sk-test',
      model: 'gpt-4o-mini',
    });
  });

  it('ChatPanel_OnMount_ShowsAccessBadge', async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/access/i)).not.toBeNull());
  });

  it('ChatPanel_WhenUserSendsMessage_AppendsUserAndAssistantBubbles', async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Show me today emails' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText('Here is your answer.')).not.toBeNull());
    expect(screen.queryByText('Show me today emails')).not.toBeNull();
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
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: '', apiKey: '', model: '' });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(onSettings).toHaveBeenCalled());
    expect(runAgentLoop).not.toHaveBeenCalled();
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

  it('ChatPanel_WhenAgentLoopFails_ShowsErrorMessage', async () => {
    vi.mocked(runAgentLoop).mockRejectedValue(new Error('Network error'));
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText(/something went wrong/i)).not.toBeNull());
  });
});
