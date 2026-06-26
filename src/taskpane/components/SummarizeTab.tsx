import React, { useState } from 'react';
import { Button, MessageBar, MessageBarBody, Spinner } from '@fluentui/react-components';
import { readCurrentEmail } from '../office-mail';
import { chatCompletion } from '../ai-client';

export interface SummarizeTabProps {
  onNeedSettings: () => void;
}

export function SummarizeTab({ onNeedSettings }: SummarizeTabProps) {
  const [summary, setSummary] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleSummarize = async () => {
    setLoading(true);
    setError(null);
    try {
      const email = await readCurrentEmail();
      const result = await chatCompletion([
        { role: 'system', content: 'You are an email assistant. Summarize the email in 3-5 concise sentences.' },
        { role: 'user', content: `Subject: ${email.subject}\nFrom: ${email.from}\n\n${email.body}` },
      ]);
      setSummary(result);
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

  return (
    <div style={{ padding: '16px' }}>
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      {loading ? (
        <Spinner label="Summarizing..." />
      ) : (
        <Button appearance="primary" onClick={handleSummarize}>Summarize Email</Button>
      )}
      {summary && <p style={{ marginTop: '12px' }}>{summary}</p>}
    </div>
  );
}
