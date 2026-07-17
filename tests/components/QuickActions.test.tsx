import React from 'react';
import { describe, it, expect, vi } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { FluentProvider, webLightTheme } from '@fluentui/react-components';
import { QuickActions } from '../../src/taskpane/components/QuickActions';

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);
}

function suggestProps(overrides: Partial<Parameters<typeof QuickActions>[0]> = {}) {
  return {
    graphConnected: true,
    onSuggestFolder: vi.fn().mockResolvedValue({ suggestions: [], existing: [] }),
    onMoveToFolder: vi.fn(),
    onSuggestTags: vi.fn().mockResolvedValue({ suggestions: [], existing: [] }),
    onApplyTags: vi.fn().mockResolvedValue(undefined),
    composeMode: false,
    ...overrides,
  };
}

describe('QuickActions', () => {
  it('QuickActions_WithEmail_RendersAllFourChips', () => {
    wrap(<QuickActions hasEmail onAction={vi.fn()} disabled={false} {...suggestProps()} />);
    expect(screen.queryByRole('button', { name: /summarize/i })).not.toBeNull();
    expect(screen.queryByRole('button', { name: /draft reply/i })).not.toBeNull();
    expect(screen.queryByRole('button', { name: /suggest folder/i })).not.toBeNull();
    expect(screen.queryByRole('button', { name: /suggest tags/i })).not.toBeNull();
  });

  it('QuickActions_WithNoEmail_AllChipsDisabled', () => {
    wrap(
      <QuickActions hasEmail={false} onAction={vi.fn()} disabled={false} {...suggestProps()} />
    );
    const buttons = screen.getAllByRole('button');
    buttons.forEach(btn => expect(btn).toBeDisabled());
  });

  it('QuickActions_WhenSummarizeClicked_CallsOnActionWithSummarizePrompt', () => {
    const onAction = vi.fn();
    wrap(<QuickActions hasEmail onAction={onAction} disabled={false} {...suggestProps()} />);
    fireEvent.click(screen.getByRole('button', { name: /summarize/i }));
    expect(onAction).toHaveBeenCalledWith(
      'Please summarize the current email in concise bullet points.'
    );
  });

  it('QuickActions_WhenDraftReplyClicked_CallsOnActionWithDraftPrompt', () => {
    const onAction = vi.fn();
    wrap(<QuickActions hasEmail onAction={onAction} disabled={false} {...suggestProps()} />);
    fireEvent.click(screen.getByRole('button', { name: /draft reply/i }));
    expect(onAction).toHaveBeenCalledWith(
      'Please draft a professional reply to this email.'
    );
  });

  it('QuickActions_WhenDisabledPropTrue_AllChipsDisabled', () => {
    wrap(<QuickActions hasEmail onAction={vi.fn()} disabled={true} {...suggestProps()} />);
    const buttons = screen.getAllByRole('button');
    buttons.forEach(btn => expect(btn).toBeDisabled());
  });

  it('QuickActions_RendersAnIconAndLabelForEachAction', () => {
    wrap(<QuickActions hasEmail onAction={vi.fn()} disabled={false} {...suggestProps()} />);
    ['summarize', 'draft reply', 'suggest folder', 'suggest tags'].forEach(name => {
      expect(screen.getByRole('button', { name: new RegExp(name, 'i') })).not.toBeNull();
    });
  });

  it('QuickActions_WhenNotGraphConnected_SuggestButtonsDisabledButOthersEnabled', () => {
    wrap(
      <QuickActions
        hasEmail
        onAction={vi.fn()}
        disabled={false}
        {...suggestProps({ graphConnected: false })}
      />
    );
    expect(screen.getByRole('button', { name: /summarize/i })).not.toBeDisabled();
    expect(screen.getByRole('button', { name: /suggest folder/i })).toBeDisabled();
    expect(screen.getByRole('button', { name: /suggest tags/i })).toBeDisabled();
  });

  describe('Suggest Folder', () => {
    it('SuggestFolder_WhenClicked_ShowsSuggestedAndExistingFolders', async () => {
      const props = suggestProps({
        onSuggestFolder: vi.fn().mockResolvedValue({
          suggestions: [{ name: 'Finance', reason: 'invoice' }],
          existing: [
            { id: 'f1', displayName: 'Finance' },
            { id: 'f2', displayName: 'Personal' },
          ],
        }),
      });
      wrap(<QuickActions hasEmail onAction={vi.fn()} disabled={false} {...props} />);
      fireEvent.click(screen.getByRole('button', { name: /suggest folder/i }));

      expect(await screen.findByText('Finance')).not.toBeNull();
      expect(await screen.findByText('Personal')).not.toBeNull();
      // "Finance" is both a suggestion and existing — must not be listed twice.
      expect(screen.getAllByText('Finance')).toHaveLength(1);
    });

    it('SuggestFolder_WhenSuggestionClicked_CallsOnMoveToFolderAndCloses', async () => {
      const onMoveToFolder = vi.fn();
      const props = suggestProps({
        onSuggestFolder: vi.fn().mockResolvedValue({
          suggestions: [{ name: 'Finance', reason: 'invoice' }],
          existing: [],
        }),
        onMoveToFolder,
      });
      wrap(<QuickActions hasEmail onAction={vi.fn()} disabled={false} {...props} />);
      fireEvent.click(screen.getByRole('button', { name: /suggest folder/i }));

      fireEvent.click(await screen.findByText('Finance'));

      expect(onMoveToFolder).toHaveBeenCalledWith('Finance');
      await waitFor(() => expect(screen.queryByText('Finance')).toBeNull());
    });
  });

  describe('Suggest Tags', () => {
    it('SuggestTags_WhenTwoBoxesCheckedAndApplyClicked_CallsOnApplyTagsWithBoth', async () => {
      const onApplyTags = vi.fn().mockResolvedValue(undefined);
      const props = suggestProps({
        onSuggestTags: vi.fn().mockResolvedValue({
          suggestions: [{ name: 'Invoice', reason: 'billing doc' }],
          existing: [{ id: 'c1', displayName: 'Urgent', color: 'preset0' }],
        }),
        onApplyTags,
      });
      wrap(<QuickActions hasEmail onAction={vi.fn()} disabled={false} {...props} />);
      fireEvent.click(screen.getByRole('button', { name: /suggest tags/i }));

      fireEvent.click(await screen.findByRole('checkbox', { name: /invoice/i }));
      fireEvent.click(screen.getByRole('checkbox', { name: /urgent/i }));
      fireEvent.click(screen.getByRole('button', { name: /apply \(2\)/i }));

      await waitFor(() =>
        expect(onApplyTags).toHaveBeenCalledWith(expect.arrayContaining(['Invoice', 'Urgent']))
      );
    });

    it('SuggestTags_ApplyButton_DisabledUntilAtLeastOneChecked', async () => {
      const props = suggestProps({
        onSuggestTags: vi.fn().mockResolvedValue({
          suggestions: [{ name: 'Invoice', reason: 'billing doc' }],
          existing: [],
        }),
      });
      wrap(<QuickActions hasEmail onAction={vi.fn()} disabled={false} {...props} />);
      fireEvent.click(screen.getByRole('button', { name: /suggest tags/i }));
      await screen.findByRole('checkbox', { name: /invoice/i });

      expect(screen.getByRole('button', { name: /apply \(0\)/i })).toBeDisabled();
    });

    // Regression: the spinner must clear even if onSuggest rejects — it's
    // expected to catch its own errors and resolve, but this is the last
    // line of defense against a stuck "Thinking…" state.
    it('SuggestTags_WhenOnSuggestRejects_SpinnerStillClears', async () => {
      const props = suggestProps({
        onSuggestTags: vi.fn().mockRejectedValue(new Error('boom')),
      });
      wrap(<QuickActions hasEmail onAction={vi.fn()} disabled={false} {...props} />);
      fireEvent.click(screen.getByRole('button', { name: /suggest tags/i }));

      expect(await screen.findByText(/thinking/i)).not.toBeNull();
      await waitFor(() => expect(screen.queryByText(/thinking/i)).toBeNull());
    });
  });

  describe('Suggest Folder spinner safety net', () => {
    it('SuggestFolder_WhenOnSuggestRejects_SpinnerStillClears', async () => {
      const props = suggestProps({
        onSuggestFolder: vi.fn().mockRejectedValue(new Error('boom')),
      });
      wrap(<QuickActions hasEmail onAction={vi.fn()} disabled={false} {...props} />);
      fireEvent.click(screen.getByRole('button', { name: /suggest folder/i }));

      expect(await screen.findByText(/thinking/i)).not.toBeNull();
      await waitFor(() => expect(screen.queryByText(/thinking/i)).toBeNull());
    });
  });

  describe('compose mode', () => {
    it('QuickActions_ComposeMode_ShowsProofreadAndImproveInsteadOfReadActions', () => {
      wrap(
        <QuickActions
          hasEmail
          onAction={vi.fn()}
          disabled={false}
          {...suggestProps({ composeMode: true })}
        />
      );
      expect(screen.queryByRole('button', { name: /proofread/i })).not.toBeNull();
      expect(screen.queryByRole('button', { name: /improve/i })).not.toBeNull();
      expect(screen.queryByRole('button', { name: /summarize/i })).toBeNull();
      expect(screen.queryByRole('button', { name: /draft reply/i })).toBeNull();
      expect(screen.queryByRole('button', { name: /suggest folder/i })).toBeNull();
      expect(screen.queryByRole('button', { name: /suggest tags/i })).toBeNull();
    });

    it('QuickActions_ComposeMode_ProofreadClicked_CallsOnActionWithProofreadPrompt', () => {
      const onAction = vi.fn();
      wrap(
        <QuickActions
          hasEmail
          onAction={onAction}
          disabled={false}
          {...suggestProps({ composeMode: true })}
        />
      );
      fireEvent.click(screen.getByRole('button', { name: /proofread/i }));
      expect(onAction).toHaveBeenCalledWith(expect.stringContaining('proofread'));
    });

    it('QuickActions_ComposeMode_ImproveClicked_CallsOnActionWithImprovePrompt', () => {
      const onAction = vi.fn();
      wrap(
        <QuickActions
          hasEmail
          onAction={onAction}
          disabled={false}
          {...suggestProps({ composeMode: true })}
        />
      );
      fireEvent.click(screen.getByRole('button', { name: /improve/i }));
      expect(onAction).toHaveBeenCalledWith(expect.stringContaining('improve'));
    });
  });
});
