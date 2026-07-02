import React from 'react';
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { SettingsPanel } from '../../src/taskpane/components/SettingsPanel';

vi.mock('../../src/taskpane/settings', async () => {
  const actual = await vi.importActual<typeof import('../../src/taskpane/settings')>('../../src/taskpane/settings');
  return {
    ...actual,
    loadSettings: vi.fn(() => ({ baseUrl: 'https://api.openai.com/v1', apiKey: '', model: 'gpt-4o-mini', graphClientId: '' })),
    saveSettings: vi.fn().mockResolvedValue(undefined),
  };
});

import { loadSettings, saveSettings } from '../../src/taskpane/settings';

describe('SettingsPanel', () => {
  const onSave = vi.fn();
  const onClose = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: 'https://api.openai.com/v1', apiKey: '', model: 'gpt-4o-mini', graphClientId: '' });
  });

  it('SettingsPanel_WhenRendered_ShowsAllFields', () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    expect(screen.queryByText(/base url/i)).not.toBeNull();
    expect(screen.queryByText(/api key/i)).not.toBeNull();
    expect(screen.queryByText(/model/i)).not.toBeNull();
  });

  it('SettingsPanel_WhenSaveClicked_CallsSaveSettingsAndOnSave', async () => {
    render(<SettingsPanel onSave={onSave} onClose={onClose} />);
    fireEvent.click(screen.getByRole('button', { name: /save/i }));
    await waitFor(() => expect(saveSettings).toHaveBeenCalled());
    expect(onSave).toHaveBeenCalled();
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
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: 'http://api.openai.com/v1', apiKey: 'sk-test', model: 'gpt-4o-mini', graphClientId: '' });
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
});
