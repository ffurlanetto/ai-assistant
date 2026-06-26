import React, { useState } from 'react';
import {
  Button,
  Field,
  MessageBar,
  MessageBarBody,
  Spinner,
  Textarea,
} from '@fluentui/react-components';
import { readCurrentEmail, insertReplyBody } from '../office-mail';
import { chatCompletion } from '../ai-client';

export interface DraftTabProps {
  onNeedSettings: () => void;
}

export function DraftTab({ onNeedSettings }: DraftTabProps) {
  const [instruction, setInstruction] = useState('');
  const [draft, setDraft] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [inserting, setInserting] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleDraft = async () => {
    setLoading(true);
    setError(null);
    try {
      const email = await readCurrentEmail();
      const userContent = [
        `Subject: ${email.subject}`,
        `From: ${email.from}`,
        '',
        email.body,
        instruction ? `\nInstruction: ${instruction}` : '',
      ].join('\n');
      const result = await chatCompletion([
        { role: 'system', content: 'You are an email assistant. Write a reply. Output only the reply body text — no subject line, no greeting header.' },
        { role: 'user', content: userContent },
      ]);
      setDraft(result);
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

  const handleInsert = async () => {
    if (!draft) return;
    setInserting(true);
    try {
      await insertReplyBody(draft);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Failed to insert reply');
    } finally {
      setInserting(false);
    }
  };

  return (
    <div style={{ padding: '16px' }}>
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      <Field label="Instruction (optional)">
        <Textarea
          placeholder='e.g. "decline politely" or "ask for more details"'
          value={instruction}
          onChange={(_, d) => setInstruction(d.value)}
        />
      </Field>
      {loading ? (
        <Spinner label="Drafting..." />
      ) : (
        <Button appearance="primary" onClick={handleDraft} style={{ marginTop: '8px' }}>Generate Draft</Button>
      )}
      {draft !== null && (
        <div style={{ marginTop: '12px' }}>
          <Textarea
            value={draft}
            onChange={(_, d) => setDraft(d.value)}
            rows={8}
          />
          {inserting ? (
            <Spinner size="small" />
          ) : (
            <Button appearance="primary" onClick={handleInsert} style={{ marginTop: '8px' }}>Insert into Reply</Button>
          )}
        </div>
      )}
    </div>
  );
}
