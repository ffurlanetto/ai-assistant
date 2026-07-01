import { describe, it, expect, vi, beforeEach } from 'vitest';
import { runAgentLoop, buildSystemPrompt, EMAIL_TOOLS } from '../src/taskpane/agent-loop';
import type { Message, AddinSettings } from '../src/taskpane/ai-client';
import type { MailboxAdapter, EmailSummary } from '../src/taskpane/mailbox-adapter';
import type { EmailContext } from '../src/taskpane/office-mail';

vi.mock('../src/taskpane/ai-client', () => ({
  sendChat: vi.fn(),
  AiError: class AiError extends Error {
    constructor(msg: string) { super(msg); this.name = 'AiError'; }
  },
}));

import { sendChat } from '../src/taskpane/ai-client';

const SETTINGS: AddinSettings = {
  baseUrl: 'https://api.openai.com/v1',
  apiKey: 'sk-test',
  model: 'gpt-4o-mini',
};

const MOCK_SUMMARY: EmailSummary = {
  id: 'msg1',
  subject: 'Hello',
  from: 'alice@example.com',
  receivedAt: '2026-06-30T09:00:00Z',
  isRead: false,
  preview: 'Quick question',
};

function makeMockAdapter(overrides: Partial<MailboxAdapter> = {}): MailboxAdapter {
  return {
    type: 'officejs',
    listEmails: vi.fn().mockResolvedValue([MOCK_SUMMARY]),
    searchEmails: vi.fn().mockResolvedValue([MOCK_SUMMARY]),
    getEmailBody: vi.fn().mockResolvedValue('Full body of the email'),
    draftNewEmail: vi.fn().mockResolvedValue(undefined),
    replyToEmail: vi.fn().mockResolvedValue(undefined),
    ...overrides,
  };
}

const MESSAGES: Message[] = [{ role: 'user', content: 'What emails did I get today?' }];

describe('buildSystemPrompt', () => {
  it('BuildSystemPrompt_WithOfficeJsAdapter_IncludesLimitedAccessText', () => {
    const adapter = makeMockAdapter({ type: 'officejs' });
    const prompt = buildSystemPrompt(adapter, null);
    expect(prompt).toContain('Limited');
    expect(prompt).toContain('Today');
  });

  it('BuildSystemPrompt_WithGraphAdapter_IncludesFullAccessText', () => {
    const adapter = makeMockAdapter({ type: 'graph' });
    const prompt = buildSystemPrompt(adapter, null);
    expect(prompt).toContain('Full');
  });

  it('BuildSystemPrompt_WithEmailContext_IncludesEmailBlock', () => {
    const ctx: EmailContext = { subject: 'Q3 Budget', from: 'boss@corp.com', body: 'Review needed' };
    const adapter = makeMockAdapter();
    const prompt = buildSystemPrompt(adapter, ctx);
    expect(prompt).toContain('Q3 Budget');
    expect(prompt).toContain('boss@corp.com');
    expect(prompt).toContain('Review needed');
  });

  it('BuildSystemPrompt_WithNullContext_OmitsEmailBlock', () => {
    const prompt = buildSystemPrompt(makeMockAdapter(), null);
    expect(prompt).not.toContain('[CURRENT EMAIL]');
  });
});

describe('EMAIL_TOOLS', () => {
  it('EmailTools_ContainsFiveTools', () => {
    expect(EMAIL_TOOLS).toHaveLength(5);
    const names = EMAIL_TOOLS.map(t => t.function.name);
    expect(names).toContain('list_emails');
    expect(names).toContain('search_emails');
    expect(names).toContain('get_email_body');
    expect(names).toContain('draft_new_email');
    expect(names).toContain('reply_to_email');
  });
});

describe('runAgentLoop', () => {
  const onToolStatus = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('RunAgentLoop_WhenLlmReturnsTextDirectly_ReturnsText', async () => {
    vi.mocked(sendChat).mockResolvedValue({ content: 'You have 3 emails today.', tool_calls: null });
    const adapter = makeMockAdapter();

    const result = await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(result).toBe('You have 3 emails today.');
    expect(sendChat).toHaveBeenCalledTimes(1);
  });

  it('RunAgentLoop_WhenLlmCallsListEmails_ExecutesToolAndLoopsBack', async () => {
    vi.mocked(sendChat)
      .mockResolvedValueOnce({
        content: null,
        tool_calls: [{ id: 'call_1', type: 'function', function: { name: 'list_emails', arguments: '{"filter":"today"}' } }],
      })
      .mockResolvedValueOnce({ content: 'You have 1 email today: Hello from Alice.', tool_calls: null });
    const adapter = makeMockAdapter();

    const result = await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(adapter.listEmails).toHaveBeenCalledWith('today', undefined);
    expect(sendChat).toHaveBeenCalledTimes(2);
    expect(result).toBe('You have 1 email today: Hello from Alice.');
    expect(onToolStatus).toHaveBeenCalledWith('Listing emails…');
  });

  it('RunAgentLoop_WhenLlmCallsSearchEmails_ExecutesToolWithOptions', async () => {
    vi.mocked(sendChat)
      .mockResolvedValueOnce({
        content: null,
        tool_calls: [{
          id: 'call_2',
          type: 'function',
          function: { name: 'search_emails', arguments: '{"query":"budget","date_from":"2026-06-01"}' },
        }],
      })
      .mockResolvedValueOnce({ content: 'Found 1 budget email.', tool_calls: null });
    const adapter = makeMockAdapter();

    await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(adapter.searchEmails).toHaveBeenCalledWith({
      query: 'budget',
      dateFrom: '2026-06-01',
      dateTo: undefined,
      from: undefined,
    });
  });

  it('RunAgentLoop_WhenLlmCallsGetEmailBody_FetchesBody', async () => {
    vi.mocked(sendChat)
      .mockResolvedValueOnce({
        content: null,
        tool_calls: [{ id: 'call_3', type: 'function', function: { name: 'get_email_body', arguments: '{"item_id":"msg1"}' } }],
      })
      .mockResolvedValueOnce({ content: 'Here is the email body.', tool_calls: null });
    const adapter = makeMockAdapter();

    await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(adapter.getEmailBody).toHaveBeenCalledWith('msg1');
  });

  it('RunAgentLoop_WhenLlmCallsDraftNewEmail_OpensDraftAndReturnsConfirmation', async () => {
    vi.mocked(sendChat)
      .mockResolvedValueOnce({
        content: null,
        tool_calls: [{ id: 'call_4', type: 'function', function: { name: 'draft_new_email', arguments: '{"to":"x@y.com","subject":"Hi","body":"Hello"}' } }],
      })
      .mockResolvedValueOnce({ content: 'Draft email opened.', tool_calls: null });
    const adapter = makeMockAdapter();

    await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(adapter.draftNewEmail).toHaveBeenCalledWith('x@y.com', 'Hi', 'Hello');
  });

  it('RunAgentLoop_WhenMaxIterationsReached_ReturnsTimeoutMessage', async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: null,
      tool_calls: [{ id: 'call_loop', type: 'function', function: { name: 'list_emails', arguments: '{"filter":"today"}' } }],
    });
    const adapter = makeMockAdapter();

    const result = await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(result).toContain("wasn't able to complete");
    expect(sendChat).toHaveBeenCalledTimes(6);
  });

  it('RunAgentLoop_WhenToolFails_AppendsErrorAndContinues', async () => {
    vi.mocked(sendChat)
      .mockResolvedValueOnce({
        content: null,
        tool_calls: [{ id: 'call_5', type: 'function', function: { name: 'list_emails', arguments: '{"filter":"today"}' } }],
      })
      .mockResolvedValueOnce({ content: 'Had a problem listing emails.', tool_calls: null });
    const adapter = makeMockAdapter({
      listEmails: vi.fn().mockRejectedValue(new Error('EWS timeout')),
    });

    const result = await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(result).toBe('Had a problem listing emails.');
    // Second sendChat call should include the tool error in messages
    const secondCallMessages = vi.mocked(sendChat).mock.calls[1][0] as Message[];
    const toolResult = secondCallMessages.find(m => m.role === 'tool');
    expect(toolResult?.content).toContain('Tool error: EWS timeout');
  });
});
