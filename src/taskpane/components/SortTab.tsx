import React, { useState } from 'react';
import { Button, MessageBar, MessageBarBody, Spinner } from '@fluentui/react-components';
import { readCurrentEmail } from '../office-mail';
import { chatCompletion } from '../ai-client';

export interface SortTabProps {
  onNeedSettings: () => void;
}

export function SortTab({ onNeedSettings }: SortTabProps) {
  const [suggestion, setSuggestion] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [copied, setCopied] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleSuggest = async () => {
    setLoading(true);
    setError(null);
    setSuggestion(null);
    try {
      const email = await readCurrentEmail();
      const result = await chatCompletion([
        { role: 'system', content: 'You are an email organizer. Suggest a single folder name (or path like Parent/Child) to file this email in. Respond with only the folder name — no explanation, no punctuation.' },
        { role: 'user', content: `Subject: ${email.subject}\nFrom: ${email.from}\n\n${email.body.slice(0, 500)}` },
      ]);
      setSuggestion(result.trim());
    } catch (e) {
      if (e instanceof Error && e.message === 'API key is not configured') {
        onNeedSettings();
        return;
      }
      setError(e instanceof Error ? e.message : 'An unexpected error occurred');
    } finally {
      setLoading(false);
    }
  };

  const handleCopy = async () => {
    if (!suggestion) return;
    try {
      await navigator.clipboard.writeText(suggestion);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Failed to copy to clipboard');
    }
  };

  return (
    <div style={{ padding: '16px' }}>
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      {loading ? (
        <Spinner label="Analyzing..." />
      ) : (
        <Button appearance="primary" onClick={handleSuggest}>Suggest Folder</Button>
      )}
      {suggestion && (
        <div style={{ marginTop: '12px' }}>
          <p><strong>Suggested folder:</strong></p>
          <p style={{ fontFamily: 'monospace', fontSize: '1rem' }}>{suggestion}</p>
          <Button onClick={handleCopy}>{copied ? 'Copied!' : 'Copy folder name'}</Button>
          <MessageBar intent="info" style={{ marginTop: '8px' }}>
            <MessageBarBody>Move this email to the folder manually in Outlook.</MessageBarBody>
          </MessageBar>
        </div>
      )}
    </div>
  );
}
