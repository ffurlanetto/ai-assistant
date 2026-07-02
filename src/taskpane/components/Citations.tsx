import React from "react";
import { Text, tokens } from "@fluentui/react-components";

export interface CitationSource {
  id: string;
  subject: string;
  from: string;
}

interface CitationsProps {
  sources: CitationSource[];
}

/**
 * Renders the "Sources" list under an assistant answer: the emails actually read
 * (via `get_email_body`) while producing that answer, deterministically traced by
 * `runAgentLoop` — see `docs/superpowers/plans/2026-07-02-gap-3-streaming-citations-richtext.md`.
 * Renders nothing when there are no sources, so turns that didn't read any email
 * don't grow an empty block.
 */
export function Citations({ sources }: CitationsProps) {
  if (sources.length === 0) {
    return null;
  }

  return (
    <div
      style={{
        maxWidth: "85%",
        alignSelf: "flex-start",
        padding: "2px 12px",
        display: "flex",
        flexDirection: "column",
        gap: 2,
      }}
    >
      <Text size={100} weight="semibold" style={{ color: tokens.colorNeutralForeground3 }}>
        Sources
      </Text>
      {sources.map(source => (
        <Text key={source.id} size={100} style={{ color: tokens.colorNeutralForeground3 }}>
          {source.from ? `${source.subject} — ${source.from}` : source.subject}
        </Text>
      ))}
    </div>
  );
}
