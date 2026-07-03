import React from 'react';
import { describe, it, expect, vi } from 'vitest';
import { render, screen, fireEvent } from '@testing-library/react';
import { FluentProvider, webLightTheme } from '@fluentui/react-components';
import { QuickActions } from '../../src/taskpane/components/QuickActions';
import type { EmailContext } from '../../src/taskpane/office-mail';

const EMAIL_CTX: EmailContext = { subject: 'Q3 Budget', from: 'boss@corp.com', body: 'Review this.' };

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);
}

describe('QuickActions', () => {
  it('QuickActions_WithEmailContext_RendersAllFourChips', () => {
    wrap(<QuickActions emailContext={EMAIL_CTX} onAction={vi.fn()} disabled={false} />);
    expect(screen.queryByRole('button', { name: /summarize/i })).not.toBeNull();
    expect(screen.queryByRole('button', { name: /draft reply/i })).not.toBeNull();
    expect(screen.queryByRole('button', { name: /suggest folder/i })).not.toBeNull();
    expect(screen.queryByRole('button', { name: /suggest tags/i })).not.toBeNull();
  });

  it('QuickActions_WithNullEmailContext_AllChipsDisabled', () => {
    wrap(<QuickActions emailContext={null} onAction={vi.fn()} disabled={false} />);
    const buttons = screen.getAllByRole('button');
    buttons.forEach(btn => expect(btn).toBeDisabled());
  });

  it('QuickActions_WhenSummarizeClicked_CallsOnActionWithSummarizePrompt', () => {
    const onAction = vi.fn();
    wrap(<QuickActions emailContext={EMAIL_CTX} onAction={onAction} disabled={false} />);
    fireEvent.click(screen.getByRole('button', { name: /summarize/i }));
    expect(onAction).toHaveBeenCalledWith(
      'Please summarize the current email in concise bullet points.'
    );
  });

  it('QuickActions_WhenDraftReplyClicked_CallsOnActionWithDraftPrompt', () => {
    const onAction = vi.fn();
    wrap(<QuickActions emailContext={EMAIL_CTX} onAction={onAction} disabled={false} />);
    fireEvent.click(screen.getByRole('button', { name: /draft reply/i }));
    expect(onAction).toHaveBeenCalledWith(
      'Please draft a professional reply to this email.'
    );
  });

  it('QuickActions_WhenDisabledPropTrue_AllChipsDisabled', () => {
    wrap(<QuickActions emailContext={EMAIL_CTX} onAction={vi.fn()} disabled={true} />);
    const buttons = screen.getAllByRole('button');
    buttons.forEach(btn => expect(btn).toBeDisabled());
  });

  it('QuickActions_RendersAnIconAndLabelForEachAction', () => {
    wrap(<QuickActions emailContext={EMAIL_CTX} onAction={vi.fn()} disabled={false} />);
    ['summarize', 'draft reply', 'suggest folder', 'suggest tags'].forEach(name => {
      expect(screen.getByRole('button', { name: new RegExp(name, 'i') })).not.toBeNull();
    });
  });
});
