import { loadSettings } from "./settings";

export interface ChatMessage {
  role: "system" | "user" | "assistant";
  content: string;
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

export async function chatCompletion(messages: ChatMessage[]): Promise<string> {
  const { baseUrl, apiKey, model } = loadSettings();

  if (!apiKey) {
    throw new AiError("API key is not configured", undefined, "NO_API_KEY");
  }

  const response = await fetch(`${baseUrl}/chat/completions`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${apiKey}`,
    },
    body: JSON.stringify({ model, messages }),
  });

  if (!response.ok) {
    throw new AiError(`AI provider error: ${response.statusText}`, response.status);
  }

  const data = (await response.json()) as { choices: { message: { content: string } }[] };
  const choice = data.choices?.[0];
  if (!choice?.message?.content) {
    throw new AiError("AI provider returned an empty response");
  }
  return choice.message.content;
}
