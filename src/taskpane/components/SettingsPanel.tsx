import React, { useEffect, useState } from 'react';
import {
  Button,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Spinner,
} from '@fluentui/react-components';
import { AddinSettings, isValidBaseUrl, loadSettings, saveSettings } from '../settings';
import {
  OrgPolicy,
  PolicyField,
  applyPolicy,
  getHiddenFields,
  getLockedFields,
  isPolicyActive,
  loadPolicy,
} from '../policy';

export interface SettingsPanelProps {
  onSave: () => void;
  onClose: () => void;
}

export function SettingsPanel({ onSave, onClose }: SettingsPanelProps) {
  const [settings, setSettings] = useState<AddinSettings>(loadSettings());
  const [policy, setPolicy] = useState<OrgPolicy>({});
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    let cancelled = false;
    loadPolicy().then((orgPolicy) => {
      if (cancelled) return;
      setPolicy(orgPolicy);
      setSettings((current) => applyPolicy(current, orgPolicy));
    });
    return () => {
      cancelled = true;
    };
  }, []);

  const lockedFields = getLockedFields(policy);
  const hiddenFields = getHiddenFields(policy);
  const isLocked = (field: PolicyField) => lockedFields.includes(field);
  const isHidden = (field: PolicyField) => hiddenFields.includes(field);

  const handleSave = async () => {
    setSaving(true);
    setError(null);
    // Re-apply the policy so a locked field's imposed value is always what
    // gets persisted, regardless of the (disabled) input's transient state.
    const toSave = applyPolicy(settings, policy);
    if (!isValidBaseUrl(toSave.baseUrl)) {
      setError('Base URL must use HTTPS (HTTP allowed only for localhost)');
      setSaving(false);
      return;
    }
    try {
      await saveSettings(toSave);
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
      {isPolicyActive(policy) && (
        <MessageBar intent="info">
          <MessageBarBody>Some settings are managed by your organization</MessageBarBody>
        </MessageBar>
      )}
      {!isHidden('baseUrl') && (
        <Field label="Base URL">
          <Input
            value={settings.baseUrl}
            disabled={isLocked('baseUrl')}
            onChange={(_, d) => setSettings((s) => ({ ...s, baseUrl: d.value }))}
          />
        </Field>
      )}
      {!isHidden('apiKey') && (
        <Field label="API Key">
          <Input
            type="password"
            value={settings.apiKey}
            disabled={isLocked('apiKey')}
            onChange={(_, d) => setSettings((s) => ({ ...s, apiKey: d.value }))}
          />
        </Field>
      )}
      {!isHidden('model') && (
        <Field label="Model">
          <Input
            value={settings.model}
            disabled={isLocked('model')}
            onChange={(_, d) => setSettings((s) => ({ ...s, model: d.value }))}
          />
        </Field>
      )}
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
