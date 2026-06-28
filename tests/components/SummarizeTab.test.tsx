import React from 'react';
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { SummarizeTab } from '../../src/taskpane/components/SummarizeTab';

vi.mock('../../src/taskpane/office-mail', () => ({
  readCurrentEmail: vi.fn(),
}));
vi.mock('../../src/taskpane/ai-client', async (importActual) => {
  const mod = await importActual<typeof import('../../src/taskpane/ai-client')>();
  return { ...mod, chatCompletion: vi.fn() };
});

import { readCurrentEmail } from '../../src/taskpane/office-mail';
import { chatCompletion, AiError } from '../../src/taskpane/ai-client';

const MOCK_EMAIL = { subject: 'Q3 Review', body: 'Please review attached.', from: 'boss@acme.com' };

describe('SummarizeTab', () => {
  const onNeedSettings = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(readCurrentEmail).mockResolvedValue(MOCK_EMAIL);
  });

  it('SummarizeTab_WhenSummarizeClicked_DisplaysAiSummary', async () => {
    vi.mocked(chatCompletion).mockResolvedValue('This email asks you to review Q3 results.');
    render(<SummarizeTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /summarize email/i }));
    await waitFor(() => expect(screen.queryByText('This email asks you to review Q3 results.')).not.toBeNull());
  });

  it('SummarizeTab_WhenApiKeyMissing_CallsOnNeedSettings', async () => {
    vi.mocked(chatCompletion).mockRejectedValue(new AiError('API key is not configured', undefined, 'NO_API_KEY'));
    render(<SummarizeTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /summarize email/i }));
    await waitFor(() => expect(onNeedSettings).toHaveBeenCalled());
  });

  it('SummarizeTab_WhenAiErrors_ShowsErrorMessage', async () => {
    vi.mocked(chatCompletion).mockRejectedValue(new Error('AI provider error: 500'));
    render(<SummarizeTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /summarize email/i }));
    await waitFor(() => expect(screen.queryByText('AI provider error: 500')).not.toBeNull());
  });
});
