import React from 'react';
import { describe, it, expect } from 'vitest';
import { render, screen } from '@testing-library/react';
import { FluentProvider } from '@fluentui/react-components';
import { ChatMessage } from '../../src/taskpane/components/ChatMessage';
import { bnpLightTheme } from '../../src/taskpane/theme';

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={bnpLightTheme}>{ui}</FluentProvider>);
}

describe('ChatMessage', () => {
  it('ChatMessage_UserRole_RendersContent', () => {
    wrap(<ChatMessage role="user" content="Hello AI" />);
    expect(screen.queryByText('Hello AI')).not.toBeNull();
  });

  it('ChatMessage_AssistantRole_RendersContent', () => {
    wrap(<ChatMessage role="assistant" content="How can I help?" />);
    expect(screen.queryByText('How can I help?')).not.toBeNull();
  });

  it('ChatMessage_IsTypingTrue_RendersTypingIndicatorNotContent', () => {
    wrap(<ChatMessage role="assistant" content="" isTyping />);
    expect(screen.queryByTestId('typing-indicator')).not.toBeNull();
  });

  it('ChatMessage_IsToolStatus_RendersContentWithToolStatusStyle', () => {
    wrap(<ChatMessage role="assistant" content="Searching emails…" isToolStatus />);
    expect(screen.queryByText('Searching emails…')).not.toBeNull();
    const el = screen.getByText('Searching emails…');
    expect(el.style.fontStyle).toBe('italic');
  });
});
