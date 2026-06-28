import React from 'react';
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { CategoriesTab } from '../../src/taskpane/components/CategoriesTab';

vi.mock('../../src/taskpane/office-mail', () => ({
  readCurrentEmail: vi.fn(),
  applyCategories: vi.fn(),
}));
vi.mock('../../src/taskpane/ai-client', async (importActual) => {
  const mod = await importActual<typeof import('../../src/taskpane/ai-client')>();
  return { ...mod, chatCompletion: vi.fn() };
});

import { readCurrentEmail, applyCategories } from '../../src/taskpane/office-mail';
import { chatCompletion, AiError } from '../../src/taskpane/ai-client';

const MOCK_EMAIL = { subject: 'URGENT: Server down', body: 'Production is down!', from: 'ops@acme.com' };

describe('CategoriesTab', () => {
  const onNeedSettings = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(readCurrentEmail).mockResolvedValue(MOCK_EMAIL);
    vi.mocked(applyCategories).mockResolvedValue(undefined);
  });

  it('CategoriesTab_WhenSuggestClicked_DisplaysCheckboxesForEachSuggestion', async () => {
    vi.mocked(chatCompletion).mockResolvedValue('["Urgent", "Operations"]');
    render(<CategoriesTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /suggest categories/i }));
    await waitFor(() => {
      expect(screen.queryByRole('checkbox', { name: 'Urgent' })).not.toBeNull();
      expect(screen.queryByRole('checkbox', { name: 'Operations' })).not.toBeNull();
    });
  });

  it('CategoriesTab_WhenCategoriesSelectedAndApplied_CallsApplyCategories', async () => {
    vi.mocked(chatCompletion).mockResolvedValue('["Urgent", "Operations"]');
    render(<CategoriesTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /suggest categories/i }));
    await waitFor(() => screen.getByRole('checkbox', { name: 'Urgent' }));
    fireEvent.click(screen.getByRole('checkbox', { name: 'Urgent' }));
    fireEvent.click(screen.getByRole('button', { name: /apply selected/i }));
    await waitFor(() => expect(applyCategories).toHaveBeenCalledWith(['Urgent']));
  });

  it('CategoriesTab_WhenApiKeyMissing_CallsOnNeedSettings', async () => {
    vi.mocked(chatCompletion).mockRejectedValue(new AiError('API key is not configured', undefined, 'NO_API_KEY'));
    render(<CategoriesTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /suggest categories/i }));
    await waitFor(() => expect(onNeedSettings).toHaveBeenCalled());
  });

  it('CategoriesTab_WhenAiReturnsInvalidJson_ShowsErrorMessage', async () => {
    vi.mocked(chatCompletion).mockResolvedValue('not valid json');
    render(<CategoriesTab onNeedSettings={onNeedSettings} />);
    fireEvent.click(screen.getByRole('button', { name: /suggest categories/i }));
    await waitFor(() => expect(screen.queryByText(/failed to parse/i)).not.toBeNull());
  });
});
