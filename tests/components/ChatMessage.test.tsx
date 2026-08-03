import React from 'react';
import { describe, it, expect, vi } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { FluentProvider } from '@fluentui/react-components';
import {
  ChatMessage,
  stripMarkdownToPlainText,
  extractEmailBodyForInsert,
} from '../../src/taskpane/components/ChatMessage';
import { bnpLightTheme } from '../../src/taskpane/theme';

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={bnpLightTheme}>{ui}</FluentProvider>);
}

/**
 * Renders and waits for the lazily-loaded Markdown chunk to mount. Without
 * this the assertions would run against the plain-text Suspense fallback —
 * which would quietly turn the XSS guards below into no-ops.
 */
async function wrapMarkdown(ui: React.ReactElement) {
  const result = wrap(ui);
  await waitFor(() => expect(screen.queryByTestId('markdown-content')).not.toBeNull());
  return result;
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
    it('ChatMessage_WhileMarkdownChunkLoading_RendersEscapedPlainText', () => {
      // Synchronous assertion, before any await: this is the first paint, while
      // the Markdown chunk is still in flight. The fallback must show the text
      // as text — never as interpreted HTML (CLAUDE.md B3, XSS).
      const content = 'Hello <img src=x onerror="window.__pwned = true"> **world**';
      const { container } = wrap(<ChatMessage role="assistant" content={content} />);

      expect(screen.queryByTestId('markdown-content')).toBeNull();
      expect(container.textContent).toContain(content);
      expect(container.querySelector('img')).toBeNull();
      expect((window as unknown as { __pwned?: boolean }).__pwned).toBeUndefined();
    });

    it('ChatMessage_WithGfmTable_RendersHtmlTable', async () => {
      const content = '| A | B |\n| --- | --- |\n| 1 | 2 |\n';
      const { container } = await wrapMarkdown(<ChatMessage role="assistant" content={content} />);
      expect(container.querySelector('table')).not.toBeNull();
      expect(screen.queryByText('A')).not.toBeNull();
      expect(screen.queryByText('1')).not.toBeNull();
    });

    it('ChatMessage_WithHttpsImage_RendersImgElement', async () => {
      const content = '![a chart](https://example.com/chart.png)';
      const { container } = await wrapMarkdown(<ChatMessage role="assistant" content={content} />);
      const img = container.querySelector('img');
      expect(img).not.toBeNull();
      expect(img?.getAttribute('src')).toBe('https://example.com/chart.png');
    });

    it('ChatMessage_WithAllowedDataImage_RendersImgElement', async () => {
      const content = '![tiny](data:image/png;base64,iVBORw0KGgo=)';
      const { container } = await wrapMarkdown(<ChatMessage role="assistant" content={content} />);
      const img = container.querySelector('img');
      expect(img).not.toBeNull();
    });

    it('ChatMessage_WithHttpImage_DoesNotRenderImgElement', async () => {
      const content = '![insecure](http://example.com/chart.png)';
      const { container } = await wrapMarkdown(<ChatMessage role="assistant" content={content} />);
      expect(container.querySelector('img')).toBeNull();
    });

    it('ChatMessage_WithJavascriptLink_StripsHrefAndDoesNotExecute', async () => {
      const content = '[click me](javascript:alert(1))';
      const { container } = await wrapMarkdown(<ChatMessage role="assistant" content={content} />);
      const link = container.querySelector('a');
      expect(link).not.toBeNull();
      expect(link?.getAttribute('href')).toBeNull();
      expect(container.innerHTML).not.toContain('javascript:');
    });

    it('ChatMessage_WithHttpsLink_AddsTargetBlankAndNoopener', async () => {
      const content = '[docs](https://example.com/docs)';
      const { container } = await wrapMarkdown(<ChatMessage role="assistant" content={content} />);
      const link = container.querySelector('a');
      expect(link?.getAttribute('href')).toBe('https://example.com/docs');
      expect(link?.getAttribute('target')).toBe('_blank');
      expect(link?.getAttribute('rel')).toContain('noopener');
    });

    it('ChatMessage_WithRawScriptTag_DoesNotRenderScriptElement', async () => {
      const content = 'Hello <script>window.__pwned = true;</script> world';
      const { container } = await wrapMarkdown(<ChatMessage role="assistant" content={content} />);
      expect(container.querySelector('script')).toBeNull();
      expect((window as unknown as { __pwned?: boolean }).__pwned).toBeUndefined();
    });
  });

  describe('onInsert action (compose mode)', () => {
    it('ChatMessage_NoOnInsert_DoesNotRenderInsertButton', () => {
      wrap(<ChatMessage role="assistant" content="Some reply" />);
      expect(screen.queryByRole('button', { name: /insert into email/i })).toBeNull();
    });

    it('ChatMessage_WithOnInsert_RendersInsertButtonAndCallsHandlerOnClick', () => {
      const onInsert = vi.fn();
      wrap(<ChatMessage role="assistant" content="Some reply" onInsert={onInsert} />);
      fireEvent.click(screen.getByRole('button', { name: /insert into email/i }));
      expect(onInsert).toHaveBeenCalledTimes(1);
    });

    it('ChatMessage_UserRoleWithOnInsert_DoesNotRenderInsertButton', () => {
      const onInsert = vi.fn();
      wrap(<ChatMessage role="user" content="Some reply" onInsert={onInsert} />);
      expect(screen.queryByRole('button', { name: /insert into email/i })).toBeNull();
    });

    it('ChatMessage_ToolStatusWithOnInsert_DoesNotRenderInsertButton', () => {
      const onInsert = vi.fn();
      wrap(
        <ChatMessage role="assistant" content="Searching…" isToolStatus onInsert={onInsert} />
      );
      expect(screen.queryByRole('button', { name: /insert into email/i })).toBeNull();
    });
  });
});

describe('stripMarkdownToPlainText', () => {
  it('StripMarkdown_WithBoldAndItalic_RemovesMarkers', () => {
    expect(stripMarkdownToPlainText('This is **bold** and *italic* and _also italic_.')).toBe(
      'This is bold and italic and also italic.'
    );
  });

  it('StripMarkdown_WithHeadings_RemovesHashMarkers', () => {
    expect(stripMarkdownToPlainText('# Title\n## Subtitle\nBody text')).toBe(
      'Title\nSubtitle\nBody text'
    );
  });

  it('StripMarkdown_WithBulletList_RemovesBulletMarkers', () => {
    expect(stripMarkdownToPlainText('- first\n- second\n* third')).toBe(
      'first\nsecond\nthird'
    );
  });

  it('StripMarkdown_WithNumberedList_RemovesNumberMarkers', () => {
    expect(stripMarkdownToPlainText('1. first\n2. second')).toBe('first\nsecond');
  });

  it('StripMarkdown_WithLink_KeepsLinkTextOnly', () => {
    expect(stripMarkdownToPlainText('See [our docs](https://example.com/docs) for more.')).toBe(
      'See our docs for more.'
    );
  });

  it('StripMarkdown_WithPlainText_ReturnsUnchanged', () => {
    expect(stripMarkdownToPlainText('Hi there, I wanted to reach out about this.')).toBe(
      'Hi there, I wanted to reach out about this.'
    );
  });
});

describe('extractEmailBodyForInsert', () => {
  it('ExtractEmailBody_WithFencedCodeBlockAndCommentary_ReturnsOnlyBlockContent', () => {
    const content =
      "Here's a proofread version, I fixed a typo and tightened the closing line:\n\n" +
      '```\n' +
      'Hi Sam,\n\nThanks for the update. Talk soon.\n\nBest,\nAlex\n' +
      '```\n\n' +
      'Let me know if you want it more formal.';
    expect(extractEmailBodyForInsert(content)).toBe(
      'Hi Sam,\n\nThanks for the update. Talk soon.\n\nBest,\nAlex'
    );
  });

  it('ExtractEmailBody_WithLanguageTaggedFence_StripsTheTag', () => {
    const content = '```text\nHi Sam,\n\nBest,\nAlex\n```';
    expect(extractEmailBodyForInsert(content)).toBe('Hi Sam,\n\nBest,\nAlex');
  });

  it('ExtractEmailBody_WithMarkdownInsideFence_StripsFormattingToo', () => {
    const content = '```\n**Hi Sam,**\n\n- point one\n\nBest,\nAlex\n```';
    expect(extractEmailBodyForInsert(content)).toBe('Hi Sam,\n\npoint one\n\nBest,\nAlex');
  });

  it('ExtractEmailBody_WithNoFencedBlock_FallsBackToWholeMessagePlainTexted', () => {
    expect(extractEmailBodyForInsert('Sure, **happy** to help with that.')).toBe(
      'Sure, happy to help with that.'
    );
  });
});
