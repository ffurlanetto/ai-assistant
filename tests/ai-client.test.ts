import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';

vi.mock('../src/taskpane/telemetry', () => ({
  startLlmCallSpan: vi.fn(() => 'FAKE_LLM_SPAN'),
  endLlmCallSpan: vi.fn(),
}));

import {
  sendChat,
  sendChatStream,
  listModels,
  AiError,
  isLoopbackFromHostedOrigin,
} from '../src/taskpane/ai-client';
import { startLlmCallSpan, endLlmCallSpan } from '../src/taskpane/telemetry';

const SETTINGS = {
  baseUrl: 'https://api.openai.com/v1',
  apiKey: 'sk-test',
  model: 'gpt-4o-mini',
};
const MESSAGES = [{ role: 'user' as const, content: 'hello' }];

/** Builds a mock `Response`-like object whose `body` streams the given SSE lines. */
function mockSseResponse(lines: string[]): { ok: boolean; body: ReadableStream<Uint8Array> | { getReader: () => any } } {
  const encoder = new TextEncoder();
  let index = 0;
  return {
    ok: true,
    body: {
      getReader: () => ({
        async read() {
          if (index >= lines.length) {
            return { done: true, value: undefined };
          }
          const chunk = encoder.encode(lines[index] + '\n');
          index += 1;
          return { done: false, value: chunk };
        },
      }),
    },
  };
}

describe('sendChat', () => {
  beforeEach(() => vi.clearAllMocks());

  it('SendChat_WithTextReply_ReturnsContent', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [{ message: { content: 'Hello!' } }] }),
    });
    const result = await sendChat(MESSAGES as any, [], SETTINGS);
    expect(result.content).toBe('Hello!');
    expect(result.tool_calls).toBeNull();
  });

  it('SendChat_WithToolCallReply_ReturnsToolCalls', async () => {
    const toolCall = {
      id: 'call_1',
      type: 'function' as const,
      function: { name: 'list_emails', arguments: '{"filter":"today"}' },
    };
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [{ message: { content: null, tool_calls: [toolCall] } }] }),
    });
    const result = await sendChat(MESSAGES as any, [], SETTINGS);
    expect(result.content).toBeNull();
    expect(result.tool_calls).toEqual([toolCall]);
  });

  it('SendChat_WithMalformedToolCallsShape_ReturnsNullInsteadOfPassingThroughInvalidPayload', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      // Malformed provider payload: not an array of well-formed tool-call
      // objects. This must be filtered out rather than cast through `any`
      // and handed to the agent loop, which trusts tool_calls to drive
      // tool execution.
      json: async () => ({ choices: [{ message: { content: null, tool_calls: 'not-an-array' } }] }),
    });
    const result = await sendChat(MESSAGES as any, [], SETTINGS);
    expect(result.tool_calls).toBeNull();
  });

  it('SendChat_WithPartiallyMalformedToolCallEntries_DropsInvalidEntriesOnly', async () => {
    const validCall = {
      id: 'call_1',
      type: 'function' as const,
      function: { name: 'list_emails', arguments: '{}' },
    };
    const invalidCall = { id: 'call_2', type: 'function', function: { name: 'x' } }; // missing arguments
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        choices: [{ message: { content: null, tool_calls: [validCall, invalidCall] } }],
      }),
    });
    const result = await sendChat(MESSAGES as any, [], SETTINGS);
    expect(result.tool_calls).toEqual([validCall]);
  });

  it('SendChat_WithTools_IncludesToolsAndToolChoiceInRequest', async () => {
    const tools: Array<{type:string;function:{name:string;description:string;parameters:{type:string;properties:Record<string,{type:string}>}}}> = [{
      type: 'function',
      function: { name: 'list_emails', description: 'List emails', parameters: { type: 'object', properties: { filter: { type: 'string' } } } },
    }];
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ choices: [{ message: { content: 'ok' } }] }) });
    await sendChat(MESSAGES as any, tools as any, SETTINGS);
    const body = JSON.parse((global.fetch as any).mock.calls[0][1].body);
    expect(body.tools).toHaveLength(1);
    expect(body.tool_choice).toBe('auto');
  });

  it('SendChat_WithEmptyTools_OmitsToolsFromRequest', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ choices: [{ message: { content: 'ok' } }] }) });
    await sendChat(MESSAGES as any, [], SETTINGS);
    const body = JSON.parse((global.fetch as any).mock.calls[0][1].body);
    expect(body.tools).toBeUndefined();
    expect(body.tool_choice).toBeUndefined();
  });

  it('SendChat_WithEmptyApiKeyAndRemoteHost_ThrowsWithoutFetching', async () => {
    global.fetch = vi.fn();
    await expect(sendChat(MESSAGES as any, [], { ...SETTINGS, apiKey: '' })).rejects.toThrow('API key is not configured');
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it('SendChat_WithEmptyApiKeyAndLoopbackHost_FetchesWithoutAuthHeader', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ choices: [{ message: { content: 'ok' } }] }) });
    await sendChat(MESSAGES as any, [], { baseUrl: 'http://localhost:11434/v1', apiKey: '', model: 'llama3' });
    expect(global.fetch).toHaveBeenCalledWith('http://localhost:11434/v1/chat/completions', expect.anything());
    const headers = (global.fetch as any).mock.calls[0][1].headers;
    expect(headers.Authorization).toBeUndefined();
    expect(headers['Content-Type']).toBe('application/json');
  });

  it('SendChat_WhenProviderReturns401_ThrowsAiError', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 401, statusText: 'Unauthorized' });
    await expect(sendChat(MESSAGES as any, [], SETTINGS)).rejects.toThrow('AI provider error: Unauthorized');
  });

  it('SendChat_WhenResponseHasNoChoices_ThrowsAiError', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [] }),
    });
    await expect(sendChat(MESSAGES as any, [], SETTINGS)).rejects.toThrow('AI provider returned an empty response');
  });

  // These codes are displayed in the task pane and documented in
  // docs/error-codes.md, so they are contract rather than incidental.
  it('SendChat_WhenProviderReturnsHttpError_CarriesProviderHttpErrorCode', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 500, statusText: 'Server Error' });
    await expect(sendChat(MESSAGES as any, [], SETTINGS)).rejects.toMatchObject({
      errorCode: 'PROVIDER_HTTP_ERROR',
      status: 500,
    });
  });

  it('SendChat_WhenResponseHasNoChoices_CarriesProviderEmptyResponseCode', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ choices: [] }) });
    await expect(sendChat(MESSAGES as any, [], SETTINGS)).rejects.toMatchObject({
      errorCode: 'PROVIDER_EMPTY_RESPONSE',
    });
  });

  it('SendChat_WithoutApiKeyOnRemoteEndpoint_CarriesNoApiKeyCode', async () => {
    await expect(
      sendChat(MESSAGES as any, [], { ...SETTINGS, apiKey: '' })
    ).rejects.toMatchObject({ errorCode: 'NO_API_KEY' });
  });

  it('SendChat_WhenNetworkFails_ThrowsNetworkError', async () => {
    const cause = new TypeError('Failed to fetch');
    global.fetch = vi.fn().mockRejectedValue(cause);
    const error = await sendChat(MESSAGES as any, [], SETTINGS).catch((e) => e);
    // The browser's bare "Failed to fetch" is wrapped, not propagated — see the
    // `provider unreachable` suite below for the message contract.
    expect(error).toBeInstanceOf(AiError);
    expect(error.errorCode).toBe('NETWORK_UNREACHABLE');
    expect(error.cause).toBe(cause);
  });

  it('SendChat_WithUsageBlock_ReturnsParsedUsage', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        choices: [{ message: { content: 'Hello!' } }],
        usage: { prompt_tokens: 12, completion_tokens: 34, total_tokens: 46 },
      }),
    });
    const result = await sendChat(MESSAGES as any, [], SETTINGS);
    expect(result.usage).toEqual({ prompt_tokens: 12, completion_tokens: 34, total_tokens: 46 });
  });

  it('SendChat_WithoutUsageBlock_ReturnsUndefinedUsageAndDoesNotThrow', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [{ message: { content: 'Hello!' } }] }),
    });
    const result = await sendChat(MESSAGES as any, [], SETTINGS);
    expect(result.usage).toBeUndefined();
  });

  it('SendChat_WithMalformedUsageBlock_ReturnsUndefinedInsteadOfPassingThroughInvalidPayload', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        choices: [{ message: { content: 'Hello!' } }],
        usage: { prompt_tokens: '12', total_tokens: 46 },
      }),
    });
    const result = await sendChat(MESSAGES as any, [], SETTINGS);
    expect(result.usage).toBeUndefined();
  });
});

describe('provider unreachable', () => {
  const LOOPBACK_SETTINGS = { ...SETTINGS, baseUrl: 'http://localhost:11434/v1', apiKey: '' };
  const originalLocation = globalThis.location;

  beforeEach(() => vi.clearAllMocks());
  afterEach(() => vi.stubGlobal('location', originalLocation));

  /** jsdom serves tests from localhost; a deployed add-in does not. */
  function stubHostedOrigin(): void {
    vi.stubGlobal('location', { hostname: 'ai-assistant.example.dev' });
  }

  it('SendChat_NetworkFailure_NamesTheEndpointThatCouldNotBeReached', async () => {
    global.fetch = vi.fn().mockRejectedValue(new TypeError('Failed to fetch'));
    const error = await sendChat(MESSAGES as any, [], SETTINGS).catch((e) => e);
    expect(error.message).toContain(SETTINGS.baseUrl);
  });

  it('SendChat_LoopbackUrlFromHostedOrigin_ExplainsTheBrowserBlocksLocalServers', async () => {
    stubHostedOrigin();
    global.fetch = vi.fn().mockRejectedValue(new TypeError('Failed to fetch'));
    const error = await sendChat(MESSAGES as any, [], LOOPBACK_SETTINGS).catch((e) => e);
    expect(error).toBeInstanceOf(AiError);
    expect(error.errorCode).toBe('NETWORK_UNREACHABLE');
    expect(error.message).toContain('local model server');
    expect(error.message).toContain('http://localhost:11434/v1');
  });

  it('SendChat_LoopbackUrlFromLoopbackOrigin_UsesTheGenericUnreachableMessage', async () => {
    vi.stubGlobal('location', { hostname: 'localhost' });
    global.fetch = vi.fn().mockRejectedValue(new TypeError('Failed to fetch'));
    const error = await sendChat(MESSAGES as any, [], LOOPBACK_SETTINGS).catch((e) => e);
    expect(error.message).not.toContain('local model server');
  });

  it('SendChatStream_NetworkFailure_ThrowsAiErrorWithNetworkUnreachableCode', async () => {
    global.fetch = vi.fn().mockRejectedValue(new TypeError('Failed to fetch'));
    const error = await sendChatStream(MESSAGES as any, [], SETTINGS, () => {}).catch((e) => e);
    expect(error).toBeInstanceOf(AiError);
    expect(error.errorCode).toBe('NETWORK_UNREACHABLE');
  });

  it('IsLoopbackFromHostedOrigin_HostedOriginWithHttpsEndpoint_ReturnsFalse', () => {
    stubHostedOrigin();
    expect(isLoopbackFromHostedOrigin('https://api.openai.com/v1')).toBe(false);
    expect(isLoopbackFromHostedOrigin('http://127.0.0.1:1234/v1')).toBe(true);
  });
});

describe('sendChat redaction (Axis 6)', () => {
  beforeEach(() => vi.clearAllMocks());

  const sensitiveMessages = [
    { role: 'user' as const, content: 'Email me at jane@example.com about the invoice.' },
  ];

  it('SendChat_WithRedactionEnabled_RedactsMessageContentBeforeSending', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ choices: [{ message: { content: 'ok' } }] }) });
    await sendChat(sensitiveMessages as any, [], { ...SETTINGS, redactionEnabled: true } as any);
    const body = JSON.parse((global.fetch as any).mock.calls[0][1].body);
    expect(body.messages[0].content).toBe('Email me at [REDACTED:EMAIL] about the invoice.');
  });

  it('SendChat_WithRedactionDisabled_SendsOriginalContentUnchanged', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ choices: [{ message: { content: 'ok' } }] }) });
    await sendChat(sensitiveMessages as any, [], { ...SETTINGS, redactionEnabled: false } as any);
    const body = JSON.parse((global.fetch as any).mock.calls[0][1].body);
    expect(body.messages[0].content).toBe('Email me at jane@example.com about the invoice.');
  });

  it('SendChat_WithRedactionFlagOmitted_DefaultsToNoRedaction', async () => {
    // `settings.redactionEnabled` undefined (e.g. an older/partial settings
    // object) must never redact by surprise — only an explicit `true` does.
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ choices: [{ message: { content: 'ok' } }] }) });
    await sendChat(sensitiveMessages as any, [], SETTINGS as any);
    const body = JSON.parse((global.fetch as any).mock.calls[0][1].body);
    expect(body.messages[0].content).toBe('Email me at jane@example.com about the invoice.');
  });

  it('SendChat_WithRedactionEnabled_DoesNotMutateTheCallersMessagesArray', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ choices: [{ message: { content: 'ok' } }] }) });
    const original = [{ role: 'user' as const, content: 'Contact jane@example.com' }];
    await sendChat(original as any, [], { ...SETTINGS, redactionEnabled: true } as any);
    expect(original[0].content).toBe('Contact jane@example.com');
  });
});

describe('sendChatStream redaction (Axis 6)', () => {
  beforeEach(() => vi.clearAllMocks());

  it('SendChatStream_WithRedactionEnabled_RedactsMessageContentBeforeSending', async () => {
    global.fetch = vi.fn().mockResolvedValue(mockSseResponse(['data: [DONE]']));
    const sensitiveMessages = [{ role: 'user' as const, content: 'Call 415-555-0182 to confirm.' }];
    await sendChatStream(sensitiveMessages as any, [], { ...SETTINGS, redactionEnabled: true } as any, vi.fn());
    const body = JSON.parse((global.fetch as any).mock.calls[0][1].body);
    expect(body.messages[0].content).toBe('Call [REDACTED:PHONE] to confirm.');
  });

  it('SendChatStream_WithRedactionDisabled_SendsOriginalContentUnchanged', async () => {
    global.fetch = vi.fn().mockResolvedValue(mockSseResponse(['data: [DONE]']));
    const sensitiveMessages = [{ role: 'user' as const, content: 'Call 415-555-0182 to confirm.' }];
    await sendChatStream(sensitiveMessages as any, [], { ...SETTINGS, redactionEnabled: false } as any, vi.fn());
    const body = JSON.parse((global.fetch as any).mock.calls[0][1].body);
    expect(body.messages[0].content).toBe('Call 415-555-0182 to confirm.');
  });
});

describe('sendChatStream', () => {
  beforeEach(() => vi.clearAllMocks());

  it('SendChatStream_WithContentDeltas_InvokesOnDeltaAndReturnsConcatenatedContent', async () => {
    global.fetch = vi.fn().mockResolvedValue(
      mockSseResponse([
        'data: {"choices":[{"delta":{"content":"Hel"}}]}',
        'data: {"choices":[{"delta":{"content":"lo!"}}]}',
        'data: [DONE]',
      ])
    );

    const chunks: string[] = [];
    const result = await sendChatStream(MESSAGES as any, [], SETTINGS, chunk => chunks.push(chunk));

    expect(chunks).toEqual(['Hel', 'lo!']);
    expect(result.content).toBe('Hello!');
    expect(result.tool_calls).toBeNull();
  });

  it('SendChatStream_WithToolCallDeltas_DoesNotStreamAndReturnsAccumulatedToolCalls', async () => {
    global.fetch = vi.fn().mockResolvedValue(
      mockSseResponse([
        'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"call_1","function":{"name":"list_","arguments":""}}]}}]}',
        'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"name":"emails","arguments":"{\\"filter\\""}}]}}]}',
        'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"arguments":":\\"today\\"}"}}]}}]}',
        'data: [DONE]',
      ])
    );

    const onDelta = vi.fn();
    const result = await sendChatStream(MESSAGES as any, [], SETTINGS, onDelta);

    expect(onDelta).not.toHaveBeenCalled();
    expect(result.content).toBeNull();
    expect(result.tool_calls).toEqual([
      { id: 'call_1', type: 'function', function: { name: 'list_emails', arguments: '{"filter":"today"}' } },
    ]);
  });

  it('SendChatStream_WithEmptyApiKeyAndRemoteHost_ThrowsWithoutFetching', async () => {
    global.fetch = vi.fn();
    await expect(
      sendChatStream(MESSAGES as any, [], { ...SETTINGS, apiKey: '' }, vi.fn())
    ).rejects.toThrow('API key is not configured');
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it('SendChatStream_WhenProviderReturns401_ThrowsAiError', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 401, statusText: 'Unauthorized' });
    await expect(sendChatStream(MESSAGES as any, [], SETTINGS, vi.fn())).rejects.toThrow(
      'AI provider error: Unauthorized'
    );
  });

  it('SendChatStream_SendsStreamTrueInRequestBody', async () => {
    global.fetch = vi.fn().mockResolvedValue(mockSseResponse(['data: [DONE]']));
    await sendChatStream(MESSAGES as any, [], SETTINGS, vi.fn());
    const body = JSON.parse((global.fetch as any).mock.calls[0][1].body);
    expect(body.stream).toBe(true);
  });

  it('SendChatStream_SendsStreamOptionsIncludeUsageInRequestBody', async () => {
    global.fetch = vi.fn().mockResolvedValue(mockSseResponse(['data: [DONE]']));
    await sendChatStream(MESSAGES as any, [], SETTINGS, vi.fn());
    const body = JSON.parse((global.fetch as any).mock.calls[0][1].body);
    expect(body.stream_options).toEqual({ include_usage: true });
  });

  it('SendChatStream_WithUsageOnFinalChunk_ReturnsParsedUsage', async () => {
    global.fetch = vi.fn().mockResolvedValue(
      mockSseResponse([
        'data: {"choices":[{"delta":{"content":"Hi"}}]}',
        'data: {"choices":[],"usage":{"prompt_tokens":10,"completion_tokens":5,"total_tokens":15}}',
        'data: [DONE]',
      ])
    );
    const result = await sendChatStream(MESSAGES as any, [], SETTINGS, vi.fn());
    expect(result.content).toBe('Hi');
    expect(result.usage).toEqual({ prompt_tokens: 10, completion_tokens: 5, total_tokens: 15 });
  });

  it('SendChatStream_WithoutUsageInAnyChunk_ReturnsUndefinedUsageAndDoesNotThrow', async () => {
    global.fetch = vi.fn().mockResolvedValue(
      mockSseResponse(['data: {"choices":[{"delta":{"content":"Hi"}}]}', 'data: [DONE]'])
    );
    const result = await sendChatStream(MESSAGES as any, [], SETTINGS, vi.fn());
    expect(result.usage).toBeUndefined();
  });

  it('SendChatStream_WithUsageAndToolCalls_ReturnsUsageAlongsideToolCalls', async () => {
    global.fetch = vi.fn().mockResolvedValue(
      mockSseResponse([
        'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"call_1","function":{"name":"list_emails","arguments":"{}"}}]}}]}',
        'data: {"choices":[],"usage":{"prompt_tokens":20,"completion_tokens":8,"total_tokens":28}}',
        'data: [DONE]',
      ])
    );
    const result = await sendChatStream(MESSAGES as any, [], SETTINGS, vi.fn());
    expect(result.tool_calls).not.toBeNull();
    expect(result.usage).toEqual({ prompt_tokens: 20, completion_tokens: 8, total_tokens: 28 });
  });
});

describe('listModels', () => {
  beforeEach(() => vi.clearAllMocks());

  it('ListModels_WithModelsResponse_ReturnsSortedIds', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ data: [{ id: 'llama3' }, { id: 'gpt-oss-120b' }] }),
    });
    const result = await listModels(SETTINGS);
    expect(result).toEqual(['gpt-oss-120b', 'llama3']);
  });

  it('ListModels_SendsAuthorizationHeaderWhenApiKeyPresent', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ data: [] }) });
    await listModels(SETTINGS);
    expect(global.fetch).toHaveBeenCalledWith('https://api.openai.com/v1/models', expect.anything());
    const headers = (global.fetch as any).mock.calls[0][1].headers;
    expect(headers.Authorization).toBe('Bearer sk-test');
  });

  it('ListModels_WithLoopbackAndNoApiKey_FetchesWithoutAuthHeader', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ data: [] }) });
    await listModels({ baseUrl: 'http://localhost:11434/v1', apiKey: '', model: 'llama3' });
    const headers = (global.fetch as any).mock.calls[0][1].headers;
    expect(headers.Authorization).toBeUndefined();
  });

  it('ListModels_WhenResponseHasNoDataField_ReturnsEmptyArray', async () => {
    // Some gateways return 200 with a non-standard schema (no `data`). This must
    // yield [] (not crash) — the UI then surfaces the "no models" hint (Bug 5).
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ object: 'list' }) });
    await expect(listModels(SETTINGS)).resolves.toEqual([]);
  });

  it('ListModels_WhenIdsAreNonString_FiltersThemOut', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ data: [{ id: 'gpt-4o' }, { id: null }, { name: 'no-id' }] }),
    });
    await expect(listModels(SETTINGS)).resolves.toEqual(['gpt-4o']);
  });

  it('ListModels_WhenResponseNotOk_ThrowsAiError', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 404, statusText: 'Not Found' });
    await expect(listModels(SETTINGS)).rejects.toThrow(AiError);
  });

  it('ListModels_WhenNetworkFails_ThrowsError', async () => {
    global.fetch = vi.fn().mockRejectedValue(new TypeError('Failed to fetch'));
    // Wrapped like the chat calls — the Settings "load models" button must not
    // surface a bare "Failed to fetch".
    await expect(listModels(SETTINGS)).rejects.toThrow(AiError);
  });
});

describe('sendChat/sendChatStream telemetry integration (ADR-006)', () => {
  beforeEach(() => vi.clearAllMocks());

  it('SendChat_OnSuccess_StartsAndEndsLlmSpanWithUsage', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        choices: [{ message: { content: 'Hello!' } }],
        usage: { prompt_tokens: 10, completion_tokens: 5, total_tokens: 15 },
      }),
    });
    await sendChat(MESSAGES as any, [], SETTINGS);
    expect(startLlmCallSpan).toHaveBeenCalledWith(null, { model: SETTINGS.model, streaming: false });
    expect(endLlmCallSpan).toHaveBeenCalledWith('FAKE_LLM_SPAN', {
      success: true,
      inputTokens: 10,
      outputTokens: 5,
    });
  });

  it('SendChat_WithParentSpan_ThreadsItThrough', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [{ message: { content: 'Hi' } }] }),
    });
    await sendChat(MESSAGES as any, [], SETTINGS, 'PARENT_SPAN' as any);
    expect(startLlmCallSpan).toHaveBeenCalledWith('PARENT_SPAN', expect.any(Object));
  });

  it('SendChat_OnProviderError_EndsLlmSpanWithFailureAndRethrows', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 500, statusText: 'Server Error' });
    await expect(sendChat(MESSAGES as any, [], SETTINGS)).rejects.toThrow(AiError);
    expect(endLlmCallSpan).toHaveBeenCalledWith('FAKE_LLM_SPAN', {
      success: false,
      errorClass: 'PROVIDER_HTTP_ERROR',
    });
  });

  it('SendChat_WithMissingApiKey_EndsLlmSpanWithNoApiKeyErrorClass', async () => {
    await expect(
      sendChat(MESSAGES as any, [], { baseUrl: 'https://api.openai.com/v1', apiKey: '', model: 'm' })
    ).rejects.toThrow(AiError);
    expect(endLlmCallSpan).toHaveBeenCalledWith('FAKE_LLM_SPAN', {
      success: false,
      errorClass: 'NO_API_KEY',
    });
  });

  it('SendChatStream_OnSuccess_StartsSpanWithStreamingTrue', async () => {
    global.fetch = vi.fn().mockResolvedValue(
      mockSseResponse(['data: {"choices":[{"delta":{"content":"Hi"}}]}', 'data: [DONE]'])
    );
    await sendChatStream(MESSAGES as any, [], SETTINGS, vi.fn());
    expect(startLlmCallSpan).toHaveBeenCalledWith(null, { model: SETTINGS.model, streaming: true });
    expect(endLlmCallSpan).toHaveBeenCalledWith('FAKE_LLM_SPAN', {
      success: true,
      inputTokens: undefined,
      outputTokens: undefined,
    });
  });

  it('SendChatStream_OnProviderError_EndsLlmSpanWithFailure', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 500, statusText: 'Server Error' });
    await expect(sendChatStream(MESSAGES as any, [], SETTINGS, vi.fn())).rejects.toThrow(AiError);
    expect(endLlmCallSpan).toHaveBeenCalledWith('FAKE_LLM_SPAN', {
      success: false,
      errorClass: 'PROVIDER_HTTP_ERROR',
    });
  });
});
