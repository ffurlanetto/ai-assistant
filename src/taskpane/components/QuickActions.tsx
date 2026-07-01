import React from "react";
import { Button, Tooltip } from "@fluentui/react-components";
import type { EmailContext } from "../office-mail";

interface QuickActionsProps {
  emailContext: EmailContext | null;
  onAction: (prompt: string) => void;
  disabled: boolean;
}

const ACTIONS = [
  {
    label: "Summarize",
    prompt: "Please summarize the current email in concise bullet points.",
  },
  {
    label: "Draft Reply",
    prompt: "Please draft a professional reply to this email.",
  },
  {
    label: "Suggest Folder",
    prompt: "Based on this email, which folder should it be filed in and why?",
  },
  {
    label: "Suggest Tags",
    prompt: "What categories or tags would be appropriate for this email?",
  },
];

export function QuickActions({ emailContext, onAction, disabled }: QuickActionsProps) {
  const hasContext = emailContext !== null;
  const isDisabled = disabled || !hasContext;

  return (
    <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
      {ACTIONS.map(({ label, prompt }) => (
        <Tooltip
          key={label}
          content={hasContext ? label : "Open an email first"}
          relationship="label"
        >
          <Button
            appearance="outline"
            size="small"
            disabled={isDisabled}
            onClick={() => onAction(prompt)}
          >
            {label}
          </Button>
        </Tooltip>
      ))}
    </div>
  );
}
