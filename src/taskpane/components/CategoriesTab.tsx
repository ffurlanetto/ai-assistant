import React, { useState } from 'react';
import { Button, Checkbox, MessageBar, MessageBarBody, Spinner } from '@fluentui/react-components';
import { applyCategories, readCurrentEmail } from '../office-mail';
import { chatCompletion } from '../ai-client';

export interface CategoriesTabProps {
  onNeedSettings: () => void;
}

export function CategoriesTab({ onNeedSettings }: CategoriesTabProps) {
  const [suggestions, setSuggestions] = useState<string[]>([]);
  const [selected, setSelected] = useState<Set<string>>(new Set());
  const [loading, setLoading] = useState(false);
  const [applying, setApplying] = useState(false);
  const [applied, setApplied] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleSuggest = async () => {
    setLoading(true);
    setError(null);
    setSuggestions([]);
    setSelected(new Set());
    setApplied(false);
    try {
      const email = await readCurrentEmail();
      const result = await chatCompletion([
        { role: 'system', content: 'You are an email organizer. Suggest 1-3 Outlook category labels for this email. Respond with a JSON array of strings only, e.g. ["Work", "Urgent"]. No explanation.' },
        { role: 'user', content: `Subject: ${email.subject}\nFrom: ${email.from}\n\n${email.body.slice(0, 500)}` },
      ]);
      let parsed: string[];
      try {
        parsed = JSON.parse(result.trim()) as string[];
      } catch {
        throw new Error('Failed to parse AI response as category list');
      }
      setSuggestions(parsed);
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

  const toggleCategory = (cat: string) => {
    setSelected((prev) => {
      const next = new Set(prev);
      if (next.has(cat)) next.delete(cat);
      else next.add(cat);
      return next;
    });
  };

  const handleApply = async () => {
    setApplying(true);
    try {
      await applyCategories(Array.from(selected));
      setApplied(true);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Failed to apply categories');
    } finally {
      setApplying(false);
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
        <Button appearance="primary" onClick={handleSuggest}>Suggest Categories</Button>
      )}
      {suggestions.length > 0 && (
        <div style={{ marginTop: '12px' }}>
          <p>Select categories to apply:</p>
          {suggestions.map((cat) => (
            <div key={cat}>
              <Checkbox label={cat} checked={selected.has(cat)} onChange={() => toggleCategory(cat)} />
            </div>
          ))}
          {applying ? (
            <Spinner size="small" />
          ) : (
            <Button
              appearance="primary"
              onClick={handleApply}
              disabled={selected.size === 0}
              style={{ marginTop: '8px' }}
            >
              Apply Selected
            </Button>
          )}
          {applied && (
            <MessageBar intent="success" style={{ marginTop: '8px' }}>
              <MessageBarBody>Categories applied successfully.</MessageBarBody>
            </MessageBar>
          )}
        </div>
      )}
    </div>
  );
}
