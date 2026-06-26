import { loadSettings } from './settings';

export interface ChatMessage {
  role: 'system' | 'user' | 'assistant';
  content: string;
}

export interface AiError extends Error {
  status?: number;
}

export async function chatCompletion(messages: ChatMessage[]): Promise<string> {
  const { baseUrl, apiKey, model } = loadSettings();

  if (!apiKey) {
    throw Object.assign(new Error('API key is not configured'), { status: undefined } as AiError);
  }

  const response = await fetch(`${baseUrl}/chat/completions`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${apiKey}`,
    },
    body: JSON.stringify({ model, messages }),
  });

  if (!response.ok) {
    const err: AiError = new Error(`AI provider error: ${response.statusText}`);
    err.status = response.status;
    throw err;
  }

  const data = (await response.json()) as { choices: { message: { content: string } }[] };
  return data.choices[0].message.content;
}
