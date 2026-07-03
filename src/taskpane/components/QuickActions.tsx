import React from "react";
import { Tooltip, makeStyles, shorthands, tokens } from "@fluentui/react-components";
import {
  TextBulletListSquare24Regular,
  MailEdit24Regular,
  Folder24Regular,
  Tag24Regular,
} from "@fluentui/react-icons";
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
    Icon: TextBulletListSquare24Regular,
  },
  {
    label: "Draft Reply",
    prompt: "Please draft a professional reply to this email.",
    Icon: MailEdit24Regular,
  },
  {
    label: "Suggest Folder",
    prompt: "Based on this email, which folder should it be filed in and why?",
    Icon: Folder24Regular,
  },
  {
    label: "Suggest Tags",
    prompt: "What categories or tags would be appropriate for this email?",
    Icon: Tag24Regular,
  },
] as const;

const useStyles = makeStyles({
  grid: {
    display: "grid",
    gridTemplateColumns: "1fr 1fr",
    ...shorthands.gap("6px"),
  },
  card: {
    display: "flex",
    flexDirection: "column",
    alignItems: "flex-start",
    justifyContent: "center",
    rowGap: "4px",
    minHeight: "52px",
    ...shorthands.padding("8px", "10px"),
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
    ...shorthands.border("1px", "solid", tokens.colorNeutralStroke2),
    backgroundColor: tokens.colorNeutralBackground1,
    cursor: "pointer",
    transitionProperty: "box-shadow, transform, border-color",
    transitionDuration: tokens.durationNormal,
    ":hover": {
      transform: "translateY(-1px)",
      boxShadow: tokens.shadow8,
      ...shorthands.borderColor(tokens.colorBrandStroke1),
    },
    ":disabled": {
      cursor: "not-allowed",
      transform: "none",
      boxShadow: "none",
      opacity: 0.5,
    },
  },
  icon: {
    color: tokens.colorBrandForeground1,
    fontSize: "20px",
  },
  label: {
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
});

export function QuickActions({ emailContext, onAction, disabled }: QuickActionsProps) {
  const styles = useStyles();
  const hasContext = emailContext !== null;
  const isDisabled = disabled || !hasContext;

  return (
    <div className={styles.grid}>
      {ACTIONS.map(({ label, prompt, Icon }) => (
        <Tooltip
          key={label}
          content={hasContext ? label : "Open an email first"}
          relationship="label"
        >
          <button
            type="button"
            className={styles.card}
            disabled={isDisabled}
            onClick={() => onAction(prompt)}
          >
            <Icon className={styles.icon} aria-hidden />
            <span className={styles.label}>{label}</span>
          </button>
        </Tooltip>
      ))}
    </div>
  );
}
