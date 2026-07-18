import type { CitationSource } from "./components/Citations";

/**
 * A single message as rendered in the chat UI (user/assistant only, plus
 * transient tool-status / typing markers and optional citation sources).
 * Distinct from `ai-client`'s `Message`, which is the LLM-facing wire shape.
 * Lives here (not in ChatPanel.tsx) so non-React modules like `history.ts`
 * can reference it without importing React.
 */
export interface DisplayMessage {
  role: "user" | "assistant";
  content: string;
  isToolStatus?: boolean;
  isTyping?: boolean;
  sources?: CitationSource[];
  /** Emails surfaced by list_emails/search_emails during this turn — renders
   * as a clickable, multi-selectable EmailList below the message. */
  listedEmails?: CitationSource[];
}
