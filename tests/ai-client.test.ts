import { describe, it, expect, vi, beforeEach } from 'vitest';
import { chatCompletion } from '../src/taskpane/ai-client';

vi.mock('../src/taskpane/settings', () => ({
  loadSettings: vi.fn(() => ({
    baseUrl: 'https://api.openai.com/v1',
    apiKey: 'sk-test',
    model: 'gpt-4o-mini',
  })),
}));

describe('chatCompletion', () => {
  beforeEach(async () => {
    vi.clearAllMocks();
    // Reset loadSettings to default implementation
    const { loadSettings } = await import('../src/taskpane/settings');
    vi.mocked(loadSettings).mockImplementation(() => ({
      baseUrl: 'https://api.openai.com/v1',
      apiKey: 'sk-test',
      model: 'gpt-4o-mini',
    }));
  });

  it('ChatCompletion_WithValidSettings_PostsToEndpointAndReturnsContent', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [{ message: { content: 'Summary text' } }] }),
    });

    const result = await chatCompletion([{ role: 'user', content: 'Summarize this' }]);

    expect(result).toBe('Summary text');
    expect(global.fetch).toHaveBeenCalledWith(
      'https://api.openai.com/v1/chat/completions',
      expect.objectContaining({
        method: 'POST',
        headers: expect.objectContaining({
          'Content-Type': 'application/json',
          Authorization: 'Bearer sk-test',
        }),
        body: expect.stringContaining('"model":"gpt-4o-mini"'),
      })
    );
  });

  it('ChatCompletion_WhenApiKeyIsEmpty_ThrowsWithoutFetching', async () => {
    const { loadSettings } = await import('../src/taskpane/settings');
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: 'https://api.openai.com/v1', apiKey: '', model: 'gpt-4o-mini' });
    global.fetch = vi.fn();

    await expect(chatCompletion([{ role: 'user', content: 'test' }])).rejects.toThrow('API key is not configured');
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it('ChatCompletion_WhenProviderReturnsNon2xx_ThrowsAiError', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: false,
      status: 401,
      statusText: 'Unauthorized',
    });

    await expect(chatCompletion([{ role: 'user', content: 'test' }])).rejects.toThrow('AI provider error: Unauthorized');
  });

  it('ChatCompletion_WhenNetworkFails_ThrowsNetworkError', async () => {
    global.fetch = vi.fn().mockRejectedValue(new TypeError('Failed to fetch'));

    await expect(chatCompletion([{ role: 'user', content: 'test' }])).rejects.toThrow('Failed to fetch');
  });

  it('ChatCompletion_WhenProviderReturnsEmptyChoices_ThrowsAiError', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [] }),
    });

    await expect(chatCompletion([{ role: 'user', content: 'test' }])).rejects.toThrow('AI provider returned an empty response');
  });

  it('ChatCompletion_WhenProviderReturnsMissingContent_ThrowsAiError', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [{ message: { content: '' } }] }),
    });

    await expect(chatCompletion([{ role: 'user', content: 'test' }])).rejects.toThrow('AI provider returned an empty response');
  });
});
