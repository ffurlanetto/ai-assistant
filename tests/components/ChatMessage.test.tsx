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

  describe('Markdown rendering (assistant answers)', () => {
    it('ChatMessage_WithGfmTable_RendersHtmlTable', () => {
      const content = '| A | B |\n| --- | --- |\n| 1 | 2 |\n';
      const { container } = wrap(<ChatMessage role="assistant" content={content} />);
      expect(container.querySelector('table')).not.toBeNull();
      expect(screen.queryByText('A')).not.toBeNull();
      expect(screen.queryByText('1')).not.toBeNull();
    });

    it('ChatMessage_WithHttpsImage_RendersImgElement', () => {
      const content = '![a chart](https://example.com/chart.png)';
      const { container } = wrap(<ChatMessage role="assistant" content={content} />);
      const img = container.querySelector('img');
      expect(img).not.toBeNull();
      expect(img?.getAttribute('src')).toBe('https://example.com/chart.png');
    });

    it('ChatMessage_WithAllowedDataImage_RendersImgElement', () => {
      const content = '![tiny](data:image/png;base64,iVBORw0KGgo=)';
      const { container } = wrap(<ChatMessage role="assistant" content={content} />);
      const img = container.querySelector('img');
      expect(img).not.toBeNull();
    });

    it('ChatMessage_WithHttpImage_DoesNotRenderImgElement', () => {
      const content = '![insecure](http://example.com/chart.png)';
      const { container } = wrap(<ChatMessage role="assistant" content={content} />);
      expect(container.querySelector('img')).toBeNull();
    });

    it('ChatMessage_WithJavascriptLink_StripsHrefAndDoesNotExecute', () => {
      const content = '[click me](javascript:alert(1))';
      const { container } = wrap(<ChatMessage role="assistant" content={content} />);
      const link = container.querySelector('a');
      expect(link).not.toBeNull();
      expect(link?.getAttribute('href')).toBeNull();
      expect(container.innerHTML).not.toContain('javascript:');
    });

    it('ChatMessage_WithHttpsLink_AddsTargetBlankAndNoopener', () => {
      const content = '[docs](https://example.com/docs)';
      const { container } = wrap(<ChatMessage role="assistant" content={content} />);
      const link = container.querySelector('a');
      expect(link?.getAttribute('href')).toBe('https://example.com/docs');
      expect(link?.getAttribute('target')).toBe('_blank');
      expect(link?.getAttribute('rel')).toContain('noopener');
    });

    it('ChatMessage_WithRawScriptTag_DoesNotRenderScriptElement', () => {
      const content = 'Hello <script>window.__pwned = true;</script> world';
      const { container } = wrap(<ChatMessage role="assistant" content={content} />);
      expect(container.querySelector('script')).toBeNull();
      expect((window as unknown as { __pwned?: boolean }).__pwned).toBeUndefined();
    });
  });
});
