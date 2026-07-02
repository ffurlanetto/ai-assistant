import React, { useState } from 'react';
import {
  Button,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Spinner,
} from '@fluentui/react-components';
import { AddinSettings, isValidBaseUrl, loadSettings, saveSettings } from '../settings';

export interface SettingsPanelProps {
  onSave: () => void;
  onClose: () => void;
}

export function SettingsPanel({ onSave, onClose }: SettingsPanelProps) {
  const [settings, setSettings] = useState<AddinSettings>(loadSettings());
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleSave = async () => {
    setSaving(true);
    setError(null);
    if (!isValidBaseUrl(settings.baseUrl)) {
      setError('Base URL must use HTTPS (HTTP allowed only for localhost)');
      setSaving(false);
      return;
    }
    try {
      await saveSettings(settings);
      onSave();
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Failed to save settings');
    } finally {
      setSaving(false);
    }
  };

  return (
    <div style={{ padding: '16px' }}>
      <h2>Settings</h2>
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      <Field label="Base URL">
        <Input
          value={settings.baseUrl}
          onChange={(_, d) => setSettings((s) => ({ ...s, baseUrl: d.value }))}
        />
      </Field>
      <Field label="API Key">
        <Input
          type="password"
          value={settings.apiKey}
          onChange={(_, d) => setSettings((s) => ({ ...s, apiKey: d.value }))}
        />
      </Field>
      <Field label="Model">
        <Input
          value={settings.model}
          onChange={(_, d) => setSettings((s) => ({ ...s, model: d.value }))}
        />
      </Field>
      <Field
        label="Graph client ID (optional)"
        hint="Overrides the built-in Entra app registration. Leave empty to use the default."
      >
        <Input
          value={settings.graphClientId}
          onChange={(_, d) => setSettings((s) => ({ ...s, graphClientId: d.value }))}
        />
      </Field>
      <div style={{ marginTop: '12px', display: 'flex', gap: '8px' }}>
        {saving ? (
          <Spinner size="small" />
        ) : (
          <>
            <Button appearance="primary" onClick={handleSave}>Save</Button>
            <Button onClick={onClose}>Cancel</Button>
          </>
        )}
      </div>
    </div>
  );
}
