import React from 'react';
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { DraftTab } from '../../src/taskpane/components/DraftTab';

vi.mock('../../src/taskpane/office-mail', () => ({
  readCurrentEmail: vi.fn(),
  insertReplyBody: vi.fn(),
}));
vi.mock('../../src/taskpane/ai-client', async (importActual) => {
  const mod = await importActual<typeof import('../../src/taskpane/ai-client')>();
  return { ...mod, chatCompletion: vi.fn() };
});

import { readCurrentEmail, insertReplyBody } from '../../src/taskpane/office-mail';
import { chatCompletion, AiError } from '../../src/taskpane/ai-client';

const MOCK_EMAIL = { subject: 'Invite', body: 'Can you attend?', from: 'host@acme.com' };

describe('DraftTab', () => {
  const onNeedSettings = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(readCurrentEmail).mockResolvedValue(MOCK_EMAIL);
    vi.mocked(insertReplyBody).mockResolvedValue(undefined);
  });

  it('DraftTab_WhenGenerateClicked_DisplaysDraftText', async () => {
    vi.mocked(chatCompletion).mockResolvedValue('Thank you for the invite, I will attend.');
    render(<DraftTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /generate draft/i }));
    await waitFor(() => expect(screen.queryByDisplayValue('Thank you for the invite, I will attend.')).not.toBeNull());
  });

  it('DraftTab_WhenInsertClicked_CallsInsertReplyBody', async () => {
    vi.mocked(chatCompletion).mockResolvedValue('My reply text here.');
    render(<DraftTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /generate draft/i }));
    await waitFor(() => screen.getByRole('button', { name: /insert into reply/i }));
    fireEvent.click(screen.getByRole('button', { name: /insert into reply/i }));
    await waitFor(() => expect(insertReplyBody).toHaveBeenCalledWith('My reply text here.'));
  });

  it('DraftTab_WhenApiKeyMissing_CallsOnNeedSettings', async () => {
    vi.mocked(chatCompletion).mockRejectedValue(new AiError('API key is not configured', undefined, 'NO_API_KEY'));
    render(<DraftTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /generate draft/i }));
    await waitFor(() => expect(onNeedSettings).toHaveBeenCalled());
  });
});
