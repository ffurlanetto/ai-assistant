export interface AddinSettings {
  baseUrl: string;
  apiKey: string;
  model: string;
}

const DEFAULTS: AddinSettings = {
  baseUrl: 'https://api.openai.com/v1',
  apiKey: '',
  model: 'gpt-4o-mini',
};

export function loadSettings(): AddinSettings {
  const rs = Office.context.roamingSettings;
  return {
    baseUrl: (rs.get('baseUrl') as string | undefined) ?? DEFAULTS.baseUrl,
    apiKey: (rs.get('apiKey') as string | undefined) ?? DEFAULTS.apiKey,
    model: (rs.get('model') as string | undefined) ?? DEFAULTS.model,
  };
}

export async function saveSettings(settings: AddinSettings): Promise<void> {
  const rs = Office.context.roamingSettings;
  rs.set('baseUrl', settings.baseUrl);
  rs.set('apiKey', settings.apiKey);
  rs.set('model', settings.model);
  return new Promise((resolve, reject) => {
    rs.saveAsync((result: { status: string; error?: { message: string } }) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
      } else {
        reject(new Error(`Failed to save settings: ${result.error?.message ?? 'unknown error'}`));
      }
    });
  });
}
