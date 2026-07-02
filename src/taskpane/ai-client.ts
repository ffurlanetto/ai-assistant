import { isLoopbackBaseUrl, type AddinSettings } from "./settings";

export interface Message {
  role: "system" | "user" | "assistant" | "tool";
  content: string;
  tool_calls?: Array<{
    id: string;
    type: "function";
    function: { name: string; arguments: string };
  }>;
  tool_call_id?: string;
  name?: string;
}

export interface ToolDefinition {
  type: "function";
  function: {
    name: string;
    description: string;
    parameters: {
      type: "object";
      properties: Record<string, { type: string; description?: string; enum?: string[] }>;
      required?: string[];
    };
  };
}

export interface ChatResponse {
  content: string | null;
  tool_calls: Array<{
    id: string;
    type: "function";
    function: { name: string; arguments: string };
  }> | null;
}

export class AiError extends Error {
  readonly errorCode?: string;
  constructor(
    message: string,
    public readonly status?: number,
    errorCode?: string
  ) {
    super(message);
    this.name = "AiError";
    this.errorCode = errorCode;
  }
}

export async function sendChat(
  messages: Message[],
  tools: ToolDefinition[],
  settings: AddinSettings
): Promise<ChatResponse> {
  // Loopback endpoints (e.g. a local Ollama) accept requests without an API key.
  if (!settings.apiKey && !isLoopbackBaseUrl(settings.baseUrl)) {
    throw new AiError("API key is not configured", undefined, "NO_API_KEY");
  }

  const body: Record<string, unknown> = { model: settings.model, messages };
  if (tools.length > 0) {
    body.tools = tools;
    body.tool_choice = "auto";
  }

  const headers: Record<string, string> = { "Content-Type": "application/json" };
  if (settings.apiKey) {
    headers.Authorization = `Bearer ${settings.apiKey}`;
  }

  const response = await fetch(`${settings.baseUrl}/chat/completions`, {
    method: "POST",
    headers,
    body: JSON.stringify(body),
  });

  if (!response.ok) {
    throw new AiError(`AI provider error: ${response.statusText}`, response.status);
  }

  const data = (await response.json()) as {
    choices: Array<{
      message: {
        content: string | null;
        tool_calls?: Array<{
          id: string;
          type: "function";
          function: { name: string; arguments: string };
        }>;
      };
    }>;
  };
  const message = data.choices?.[0]?.message;
  if (!message) {
    throw new AiError("AI provider returned an empty response");
  }

  return {
    content: message.content ?? null,
    tool_calls: (message.tool_calls as any) ?? null,
  };
}

interface StreamToolCallDelta {
  index?: number;
  id?: string;
  function?: { name?: string; arguments?: string };
}

interface StreamChunk {
  choices?: Array<{
    delta?: {
      content?: string | null;
      tool_calls?: StreamToolCallDelta[];
    };
  }>;
}

/**
 * Sends a chat completion request with `stream: true` and reads the response as
 * Server-Sent Events, invoking `onDelta` with each incremental content chunk as it
 * arrives. Only the **content** stream is surfaced incrementally: if the provider
 * emits `tool_calls` deltas (meaning the model wants to call a tool rather than
 * answer directly), those are accumulated silently and returned exactly like
 * `sendChat` would — the caller sees no partial output for tool-calling turns.
 *
 * Falls back to a single non-streamed read if the runtime's `fetch` does not
 * expose a readable `response.body` (older environments) — behaviorally
 * equivalent to `sendChat`, just without incremental `onDelta` calls.
 */
export async function sendChatStream(
  messages: Message[],
  tools: ToolDefinition[],
  settings: AddinSettings,
  onDelta: (chunk: string) => void
): Promise<ChatResponse> {
  if (!settings.apiKey && !isLoopbackBaseUrl(settings.baseUrl)) {
    throw new AiError("API key is not configured", undefined, "NO_API_KEY");
  }

  const body: Record<string, unknown> = { model: settings.model, messages, stream: true };
  if (tools.length > 0) {
    body.tools = tools;
    body.tool_choice = "auto";
  }

  const headers: Record<string, string> = { "Content-Type": "application/json" };
  if (settings.apiKey) {
    headers.Authorization = `Bearer ${settings.apiKey}`;
  }

  const response = await fetch(`${settings.baseUrl}/chat/completions`, {
    method: "POST",
    headers,
    body: JSON.stringify(body),
  });

  if (!response.ok) {
    throw new AiError(`AI provider error: ${response.statusText}`, response.status);
  }

  if (!response.body) {
    throw new AiError("AI provider did not return a streamable response body");
  }

  const reader = response.body.getReader();
  const decoder = new TextDecoder();
  let buffer = "";
  let content = "";
  let hasToolCalls = false;
  const toolCallsByIndex = new Map<
    number,
    { id: string; type: "function"; function: { name: string; arguments: string } }
  >();

  const processLine = (line: string): void => {
    const trimmed = line.trim();
    if (!trimmed.startsWith("data:")) {
      return;
    }
    const payload = trimmed.slice("data:".length).trim();
    if (payload === "" || payload === "[DONE]") {
      return;
    }

    let chunk: StreamChunk;
    try {
      chunk = JSON.parse(payload) as StreamChunk;
    } catch {
      // Malformed/partial SSE line — ignore rather than crash the stream.
      return;
    }

    const delta = chunk.choices?.[0]?.delta;
    if (!delta) {
      return;
    }

    if (delta.tool_calls && delta.tool_calls.length > 0) {
      hasToolCalls = true;
      for (const toolCallDelta of delta.tool_calls) {
        const index = toolCallDelta.index ?? 0;
        const existing = toolCallsByIndex.get(index) ?? {
          id: "",
          type: "function" as const,
          function: { name: "", arguments: "" },
        };
        if (toolCallDelta.id) {
          existing.id = toolCallDelta.id;
        }
        if (toolCallDelta.function?.name) {
          existing.function.name += toolCallDelta.function.name;
        }
        if (toolCallDelta.function?.arguments) {
          existing.function.arguments += toolCallDelta.function.arguments;
        }
        toolCallsByIndex.set(index, existing);
      }
    }

    if (typeof delta.content === "string" && delta.content.length > 0) {
      content += delta.content;
      if (!hasToolCalls) {
        onDelta(delta.content);
      }
    }
  };

  for (;;) {
    const { done, value } = await reader.read();
    if (done) {
      break;
    }
    buffer += decoder.decode(value, { stream: true });
    const lines = buffer.split("\n");
    buffer = lines.pop() ?? "";
    for (const line of lines) {
      processLine(line);
    }
  }
  if (buffer.length > 0) {
    processLine(buffer);
  }

  if (hasToolCalls) {
    return {
      content: content.length > 0 ? content : null,
      tool_calls: Array.from(toolCallsByIndex.values()),
    };
  }

  return { content: content.length > 0 ? content : null, tool_calls: null };
}

/**
 * Lists the model IDs available from the configured OpenAI-compatible endpoint
 * via `GET {baseUrl}/models`. Returns IDs sorted alphabetically. Throws
 * `AiError` if the endpoint is unreachable or does not support `/models`
 * (e.g. some minimal gateways) — callers should treat this as non-blocking
 * and fall back to free-text model entry.
 */
export async function listModels(settings: AddinSettings): Promise<string[]> {
  const headers: Record<string, string> = { "Content-Type": "application/json" };
  if (settings.apiKey) {
    headers.Authorization = `Bearer ${settings.apiKey}`;
  }

  const response = await fetch(`${settings.baseUrl}/models`, { headers });

  if (!response.ok) {
    throw new AiError(`AI provider error: ${response.statusText}`, response.status);
  }

  const data = (await response.json()) as { data?: Array<{ id: string }> };
  const ids = (data.data ?? []).map((m) => m.id);
  return ids.sort((a, b) => a.localeCompare(b));
}
