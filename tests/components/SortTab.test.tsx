import React from 'react';
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { SortTab } from '../../src/taskpane/components/SortTab';

vi.mock('../../src/taskpane/office-mail', () => ({
  readCurrentEmail: vi.fn(),
}));
vi.mock('../../src/taskpane/ai-client', async (importActual) => {
  const mod = await importActual<typeof import('../../src/taskpane/ai-client')>();
  return { ...mod, chatCompletion: vi.fn() };
});

import { readCurrentEmail } from '../../src/taskpane/office-mail';
import { chatCompletion, AiError } from '../../src/taskpane/ai-client';

const MOCK_EMAIL = { subject: 'Invoice #123', body: 'Please pay the attached invoice.', from: 'billing@vendor.com' };

describe('SortTab', () => {
  const onNeedSettings = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(readCurrentEmail).mockResolvedValue(MOCK_EMAIL);
    Object.assign(navigator, { clipboard: { writeText: vi.fn().mockResolvedValue(undefined) } });
  });

  it('SortTab_WhenSuggestClicked_DisplaysSuggestedFolder', async () => {
    vi.mocked(chatCompletion).mockResolvedValue('Finance/Invoices');
    render(<SortTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /suggest folder/i }));
    await waitFor(() => expect(screen.queryByText('Finance/Invoices')).not.toBeNull());
  });

  it('SortTab_WhenCopyClicked_WritesFolderNameToClipboard', async () => {
    vi.mocked(chatCompletion).mockResolvedValue('Finance/Invoices');
    render(<SortTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /suggest folder/i }));
    await waitFor(() => screen.getByText('Finance/Invoices'));
    fireEvent.click(screen.getByRole('button', { name: /copy/i }));
    expect(navigator.clipboard.writeText).toHaveBeenCalledWith('Finance/Invoices');
  });

  it('SortTab_WhenApiKeyMissing_CallsOnNeedSettings', async () => {
    vi.mocked(chatCompletion).mockRejectedValue(new AiError('API key is not configured', undefined, 'NO_API_KEY'));
    render(<SortTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /suggest folder/i }));
    await waitFor(() => expect(onNeedSettings).toHaveBeenCalled());
  });
});
