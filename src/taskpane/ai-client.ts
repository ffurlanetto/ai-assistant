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
