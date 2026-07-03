import React, { useState, useEffect, useRef } from "react";
import {
  Button,
  Text,
  Tooltip,
  Badge,
  MessageBar,
  MessageBarBody,
  Spinner,
  Dropdown,
  Option,
  Menu,
  MenuTrigger,
  MenuPopover,
  MenuList,
  MenuItem,
  MenuGroupHeader,
  tokens,
} from "@fluentui/react-components";
import type { OptionOnSelectData, SelectionEvents } from "@fluentui/react-components";
import { Settings24Regular, TextBulletListSquare24Regular, Dismiss24Regular } from "@fluentui/react-icons";
import { ChatMessage } from "./ChatMessage";
import { Citations } from "./Citations";
import type { CitationSource } from "./Citations";
import { QuickActions } from "./QuickActions";
import { RulesPanel } from "./RulesPanel";
import {
  getEmailContext,
  hasActiveMailItem,
  addItemChangedHandler,
  removeItemChangedHandler,
} from "../office-mail";
import {
  detectAdapter,
  connectGraphAdapter,
  elevateGraphAdapter,
  reconnectGraphAdapter,
  disconnectGraphAdapter,
  getConnectedAccountName,
  isGraphConsentError,
  getConsentScopes,
} from "../mailbox-adapter";
import { runAgentLoop, buildSystemPrompt, distillStyleProfile } from "../agent-loop";
import { resolveSettings, isLoopbackBaseUrl, loadStyleProfile, saveStyleProfile } from "../settings";
import { AiError } from "../ai-client";
import { DEFAULT_APP_NAME } from "../config";
import type { EmailContext } from "../office-mail";
import type { MailboxAdapter, ReconnectIntent } from "../mailbox-adapter";
import type { Message } from "../ai-client";
import type { StyleProfile } from "../settings";
import type { OrgPolicy } from "../policy";

const TONE_OPTIONS: Array<{ value: string; label: string }> = [
  { value: "neutral", label: "Neutral" },
  { value: "formal", label: "More formal" },
  { value: "friendly", label: "Friendly" },
];

const LENGTH_OPTIONS: Array<{ value: string; label: string }> = [
  { value: "short", label: "Short" },
  { value: "medium", label: "Medium" },
  { value: "detailed", label: "Detailed" },
];

interface ChatPanelProps {
  onSettings: () => void;
  /** Resolved via config.json's appName, defaulting to DEFAULT_APP_NAME (see policy.ts). */
  appName?: string;
  /**
   * Org policy loaded once by `App` (`loadPolicy`). Every live AI call point
   * (chat, style distillation, triage) resolves effective settings via
   * `resolveSettings(policy)` rather than reading `roamingSettings` directly,
   * so an imposed/locked baseUrl, apiKey, or model always wins over a stored
   * user override — see CLAUDE.md B6/B7 and the governance (gap-5) plan.
   */
  policy?: OrgPolicy;
}

interface DisplayMessage {
  role: "user" | "assistant";
  content: string;
  isToolStatus?: boolean;
  isTyping?: boolean;
  sources?: CitationSource[];
}

export function ChatPanel({ onSettings, appName = DEFAULT_APP_NAME, policy = {} }: ChatPanelProps) {
  const [messages, setMessages] = useState<Message[]>([]);
  const [displayMessages, setDisplayMessages] = useState<DisplayMessage[]>([]);
  const [input, setInput] = useState("");
  const [isLoading, setIsLoading] = useState(false);
  const [emailContext, setEmailContext] = useState<EmailContext | null>(null);
  const [hasItem, setHasItem] = useState<boolean>(false);
  const [adapter, setAdapter] = useState<MailboxAdapter | null>(null);
  const [toolStatus, setToolStatus] = useState<string | null>(null);
  const [streamingContent, setStreamingContent] = useState<string | null>(null);
  const [connecting, setConnecting] = useState(false);
  const [reconnecting, setReconnecting] = useState(false);
  const [accountName, setAccountName] = useState<string | null>(null);
  const [reconnectFeedback, setReconnectFeedback] = useState<{
    intent: "success" | "error";
    text: string;
  } | null>(null);
  const [connectError, setConnectError] = useState<string | null>(null);
  const [needsConsent, setNeedsConsent] = useState(false);
  const [consentScopes, setConsentScopes] = useState<string[]>([]);
  const [elevating, setElevating] = useState(false);
  const [styleProfile, setStyleProfile] = useState<StyleProfile | null>(() => loadStyleProfile());
  const [isRemembering, setIsRemembering] = useState(false);
  const [styleFeedback, setStyleFeedback] = useState<{ intent: "success" | "error"; text: string } | null>(
    null
  );
  const [showRules, setShowRules] = useState(false);
  const messagesEndRef = useRef<HTMLDivElement>(null);
  const hasDraft = messages.some(m => m.role === "assistant");

  useEffect(() => {
    setHasItem(hasActiveMailItem());
    void Promise.all([detectAdapter(resolveSettings(policy)), getEmailContext()]).then(
      ([det, ctx]) => {
        setAdapter(det);
        setEmailContext(ctx);
        if (det.type === "graph") {
          void getConnectedAccountName(resolveSettings(policy)).then(setAccountName);
        }
      }
    );

    const refreshContext = () => {
      // Item presence is what gates the quick actions — read it synchronously so
      // a flaky/slow body read never leaves the actions stuck disabled.
      setHasItem(hasActiveMailItem());
      void getEmailContext().then(ctx => setEmailContext(ctx));
    };
    addItemChangedHandler(refreshContext);
    return () => removeItemChangedHandler();
  }, []);

  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [displayMessages, isLoading]);

  async function handleSend(userText: string) {
    if (!userText.trim() || isLoading || !adapter) return;

    const settings = resolveSettings(policy);
    if (!settings.apiKey && !isLoopbackBaseUrl(settings.baseUrl)) {
      onSettings();
      return;
    }

    const userMessage: Message = { role: "user", content: userText };
    const systemMessage: Message = {
      role: "system",
      content: buildSystemPrompt(adapter, emailContext, styleProfile),
    };

    setMessages(prev => [...prev, userMessage]);
    setDisplayMessages(prev => [...prev, { role: "user", content: userText }]);
    setInput("");
    setIsLoading(true);
    setToolStatus(null);
    setStreamingContent(null);

    try {
      const history: Message[] = [systemMessage, ...messages, userMessage];
      const reply = await runAgentLoop(
        history,
        adapter,
        settings,
        label => {
          setToolStatus(label);
        },
        chunk => {
          // The final answer is streaming in — clear any stale tool status so the
          // incremental text (not the tool label) is what the user sees updating.
          setToolStatus(null);
          setStreamingContent(prev => (prev ?? "") + chunk);
        }
      );
      setMessages(prev => [...prev, { role: "assistant", content: reply.text }]);
      setDisplayMessages(prev => [
        ...prev,
        { role: "assistant", content: reply.text, sources: reply.sources },
      ]);
    } catch (error) {
      if (isGraphConsentError(error)) {
        // A tool needed an elevated scope that hasn't been consented to yet.
        // Surface an actionable re-consent affordance (MessageBar below) rather
        // than a generic failure the user can't act on. Remember exactly which
        // scope(s) this tool needed (I1) so "Grant permission" requests only
        // that, not the full feature-scope bundle (which can include an
        // admin-consent-only scope unrelated to what failed).
        setNeedsConsent(true);
        setConsentScopes(getConsentScopes(error));
        const consentText =
          "This action needs additional mailbox permission. Grant it below to continue.";
        setMessages(prev => [...prev, { role: "assistant", content: consentText }]);
        setDisplayMessages(prev => [...prev, { role: "assistant", content: consentText }]);
      } else {
        const errorText =
          error instanceof AiError
            ? `Something went wrong: ${error.message}`
            : "Something went wrong. Please try again.";
        setMessages(prev => [...prev, { role: "assistant", content: errorText }]);
        setDisplayMessages(prev => [...prev, { role: "assistant", content: errorText }]);
      }
    } finally {
      setIsLoading(false);
      setToolStatus(null);
      setStreamingContent(null);
    }
  }

  function clearChat() {
    setMessages([]);
    setDisplayMessages([]);
    setToolStatus(null);
  }

  async function handleConnect() {
    setConnecting(true);
    setConnectError(null);
    try {
      const next = await connectGraphAdapter(resolveSettings(policy));
      setAdapter(next);
      if (next.type === "graph") {
        // Refresh the email context now that the mailbox is connected — without
        // this, the panel could keep showing stale/no context until the next
        // ItemChanged event, even though the badge already reads "Full access".
        const ctx = await getEmailContext();
        setEmailContext(ctx);
      } else {
        setConnectError("Connection failed. Please try again.");
      }
    } catch {
      // connectGraphAdapter degrades to Unavailable rather than throwing today;
      // guard defensively so an unexpected rejection can't leave a stuck spinner.
      setConnectError("Connection failed. Please try again.");
    } finally {
      setConnecting(false);
    }
  }

  /**
   * Proactive reconnection from the header account menu. `switch_account` opens
   * the account picker; `expand_permissions` re-consents for Mail.ReadWrite.
   * Runs from the menu-item click (a user gesture), as MSAL requires. Degrades
   * to an error message rather than a stuck spinner.
   */
  async function handleReconnect(intent: ReconnectIntent) {
    setReconnecting(true);
    setConnectError(null);
    setReconnectFeedback(null);
    try {
      const next = await reconnectGraphAdapter(resolveSettings(policy), intent);
      setAdapter(next);
      if (next.type === "graph") {
        setNeedsConsent(false);
        const [ctx, name] = await Promise.all([
          getEmailContext(),
          getConnectedAccountName(resolveSettings(policy)),
        ]);
        setEmailContext(ctx);
        setAccountName(name);
        // Under NAA the token often comes back silently (no popup) — always give
        // explicit confirmation so the action never feels like it did nothing.
        setReconnectFeedback({
          intent: "success",
          text:
            intent === "expand_permissions"
              ? `Mailbox permissions granted${name ? ` for ${name}` : ""}.`
              : `Reconnected${name ? ` as ${name}` : ""}.`,
        });
      } else {
        setReconnectFeedback({ intent: "error", text: "Reconnection failed. Please try again." });
      }
    } catch {
      setReconnectFeedback({ intent: "error", text: "Reconnection failed. Please try again." });
    } finally {
      setReconnecting(false);
    }
  }

  /**
   * Local sign-out: clears the mailbox connection so the app returns to the
   * "Not connected" state. Under NAA this is a local disconnect (the host may
   * re-establish SSO on a later connect); we still confirm it explicitly.
   */
  async function handleDisconnect() {
    setReconnecting(true);
    setReconnectFeedback(null);
    try {
      const next = await disconnectGraphAdapter(resolveSettings(policy));
      setAdapter(next);
      setAccountName(null);
      setNeedsConsent(false);
      setReconnectFeedback({ intent: "success", text: "Disconnected." });
    } finally {
      setReconnecting(false);
    }
  }

  /**
   * Interactively grants the elevated Graph scope a tool asked for, from the
   * user gesture (button click) required by MSAL. Requests ONLY the specific
   * scope(s) carried on the `GraphConsentRequiredError` that triggered the
   * banner (`consentScopes`) — never the full feature-scope bundle — so
   * elevating for e.g. a label/delete action never drags in an unrelated
   * admin-consent-only scope (I1). On success the fresh adapter replaces the
   * current one and the re-consent banner clears. Degrades quietly (banner
   * stays) if consent is declined.
   */
  async function handleGrantConsent() {
    setElevating(true);
    try {
      const next = await elevateGraphAdapter(resolveSettings(policy), consentScopes);
      setAdapter(next);
      if (next.type === "graph") {
        setNeedsConsent(false);
        const ctx = await getEmailContext();
        setEmailContext(ctx);
      }
    } catch {
      // elevateGraphAdapter degrades to Unavailable rather than throwing; guard
      // defensively so an unexpected rejection can't leave a stuck spinner.
    } finally {
      setElevating(false);
    }
  }

  /**
   * Distills the current session's writing-style feedback into a compact,
   * persistent `StyleProfile` and saves it to roamingSettings — the "remember
   * this style" action from the coaching-memory plan. The agent stays
   * stateless: this externalizes memory rather than growing conversation state.
   */
  async function handleRememberStyle() {
    if (messages.length === 0 || isRemembering) return;

    setIsRemembering(true);
    setStyleFeedback(null);
    try {
      const settings = resolveSettings(policy);
      const distilled = await distillStyleProfile(messages, settings);
      await saveStyleProfile(distilled);
      setStyleProfile(distilled);
      setStyleFeedback({ intent: "success", text: "Writing style saved." });
    } catch {
      setStyleFeedback({
        intent: "error",
        text: "Couldn't save your writing style. Please try again.",
      });
    } finally {
      setIsRemembering(false);
    }
  }

  function handleToneSelect(_event: SelectionEvents, data: OptionOnSelectData) {
    const option = TONE_OPTIONS.find(o => o.value === data.optionValue);
    if (option) {
      void handleSend(`Rewrite your last draft with a ${option.label.toLowerCase()} tone.`);
    }
  }

  function handleLengthSelect(_event: SelectionEvents, data: OptionOnSelectData) {
    const option = LENGTH_OPTIONS.find(o => o.value === data.optionValue);
    if (option) {
      void handleSend(`Rewrite your last draft to be ${option.label.toLowerCase()} in length.`);
    }
  }

  if (showRules) {
    return <RulesPanel adapter={adapter} onClose={() => setShowRules(false)} policy={policy} />;
  }

  return (
    <div style={{ display: "flex", flexDirection: "column", height: "100vh", fontFamily: "Segoe UI, sans-serif" }}>
      {/* Header */}
      <div
        style={{
          display: "flex",
          alignItems: "center",
          justifyContent: "space-between",
          gap: 8,
          padding: "10px 12px",
          borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
          flexShrink: 0,
        }}
      >
        <Text
          weight="semibold"
          size={400}
          style={{
            minWidth: 0,
            flex: "1 1 auto",
            overflow: "hidden",
            textOverflow: "ellipsis",
            whiteSpace: "nowrap",
          }}
        >
          {appName}
        </Text>
        <div style={{ display: "flex", alignItems: "center", gap: 8, flexShrink: 0 }}>
          {adapter && adapter.type !== "unavailable" && (
            <Menu>
              <MenuTrigger disableButtonEnhancement>
                <button
                  type="button"
                  aria-label="Account menu"
                  style={{ background: "none", border: "none", padding: 0, cursor: "pointer" }}
                >
                  {reconnecting ? (
                    <Spinner size="tiny" />
                  ) : (
                    <Badge
                      color={adapter.type === "graph" ? "success" : "warning"}
                      appearance="tint"
                      size="medium"
                    >
                      {adapter.type === "graph" ? "Full access" : "Limited access"}
                    </Badge>
                  )}
                </button>
              </MenuTrigger>
              <MenuPopover>
                <MenuList>
                  {accountName && <MenuGroupHeader>{accountName}</MenuGroupHeader>}
                  <MenuItem onClick={() => void handleReconnect("switch_account")}>
                    Switch account
                  </MenuItem>
                  <MenuItem onClick={() => void handleReconnect("expand_permissions")}>
                    Grant more permissions
                  </MenuItem>
                  <MenuItem onClick={() => void handleDisconnect()}>Disconnect</MenuItem>
                  <MenuItem onClick={onSettings}>Manage in Settings</MenuItem>
                </MenuList>
              </MenuPopover>
            </Menu>
          )}
          {adapter?.type === "unavailable" && (
            <Badge
              color="danger"
              appearance="tint"
              size="medium"
              role="button"
              tabIndex={0}
              onClick={() => void handleConnect()}
              onKeyDown={(e: React.KeyboardEvent) => {
                if (e.key === "Enter" || e.key === " ") {
                  e.preventDefault();
                  void handleConnect();
                }
              }}
              style={{ cursor: "pointer" }}
              aria-label="Not connected. Click to connect your account."
            >
              Not connected
            </Badge>
          )}
          <Tooltip content="Triage rules" relationship="label">
            <Button
              appearance="subtle"
              icon={<TextBulletListSquare24Regular />}
              onClick={() => setShowRules(true)}
              aria-label="Triage rules"
            />
          </Tooltip>
          <Tooltip content="Settings" relationship="label">
            <Button
              appearance="subtle"
              icon={<Settings24Regular />}
              onClick={onSettings}
              aria-label="Settings"
            />
          </Tooltip>
          <Tooltip content="Clear chat" relationship="label">
            <Button
              appearance="subtle"
              icon={<Dismiss24Regular />}
              onClick={clearChat}
              aria-label="Clear chat"
            />
          </Tooltip>
        </div>
      </div>

      {/* Context pill */}
      {emailContext && (
        <div
          style={{
            padding: "4px 12px",
            background: tokens.colorNeutralBackground3,
            borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
            display: "flex",
            alignItems: "center",
            gap: 6,
            flexShrink: 0,
          }}
        >
          <Text size={100} style={{ opacity: 0.7 }}>📧</Text>
          <Text size={100} truncate style={{ opacity: 0.7 }}>
            {emailContext.subject}
          </Text>
        </div>
      )}

      {/* Connect banner */}
      {adapter?.type === "unavailable" && (
        <div style={{ padding: "8px 12px", flexShrink: 0 }}>
          <MessageBar intent="warning">
            <MessageBarBody>
              Connect your account to search your mailbox.
              {connectError && ` ${connectError}`}
            </MessageBarBody>
            {connecting ? (
              <Spinner size="tiny" />
            ) : (
              <Button size="small" appearance="primary" onClick={() => void handleConnect()}>
                Connect account
              </Button>
            )}
          </MessageBar>
        </div>
      )}

      {/* Reconnect feedback: NAA reconnection completes silently, so confirm it */}
      {reconnectFeedback && (
        <div style={{ padding: "8px 12px", flexShrink: 0 }}>
          <MessageBar intent={reconnectFeedback.intent}>
            <MessageBarBody>{reconnectFeedback.text}</MessageBarBody>
          </MessageBar>
        </div>
      )}

      {/* Re-consent banner: a tool needed an elevated Graph scope not yet granted */}
      {needsConsent && (
        <div style={{ padding: "8px 12px", flexShrink: 0 }}>
          <MessageBar intent="warning">
            <MessageBarBody>This action needs additional mailbox permission.</MessageBarBody>
            {elevating ? (
              <Spinner size="tiny" />
            ) : (
              <Button size="small" appearance="primary" onClick={() => void handleGrantConsent()}>
                Grant permission
              </Button>
            )}
          </MessageBar>
        </div>
      )}

      {/* Message list */}
      <div
        style={{
          flex: 1,
          overflow: "auto",
          padding: "12px",
          display: "flex",
          flexDirection: "column",
          gap: 8,
        }}
      >
        {displayMessages.map((m, i) => (
          <React.Fragment key={i}>
            <ChatMessage role={m.role} content={m.content} isToolStatus={m.isToolStatus} />
            {m.role === "assistant" && m.sources && <Citations sources={m.sources} />}
          </React.Fragment>
        ))}
        {toolStatus && (
          <ChatMessage role="assistant" content={toolStatus} isToolStatus />
        )}
        {isLoading && !toolStatus && streamingContent !== null && (
          <ChatMessage role="assistant" content={streamingContent} />
        )}
        {isLoading && !toolStatus && streamingContent === null && (
          <ChatMessage role="assistant" content="" isTyping />
        )}
        <div ref={messagesEndRef} />
      </div>

      {/* Input area */}
      <div
        style={{
          padding: "8px 12px",
          borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
          flexShrink: 0,
          display: "flex",
          flexDirection: "column",
          gap: 8,
        }}
      >
        {styleFeedback && (
          <MessageBar intent={styleFeedback.intent}>
            <MessageBarBody>{styleFeedback.text}</MessageBarBody>
          </MessageBar>
        )}
        {hasDraft && (
          <div style={{ display: "flex", flexWrap: "wrap", gap: 6, alignItems: "center" }}>
            <Dropdown
              aria-label="Tone"
              placeholder="Tone"
              disabled={isLoading || !adapter}
              onOptionSelect={handleToneSelect}
              style={{ minWidth: 120 }}
            >
              {TONE_OPTIONS.map(o => (
                <Option key={o.value} value={o.value}>
                  {o.label}
                </Option>
              ))}
            </Dropdown>
            <Dropdown
              aria-label="Length"
              placeholder="Length"
              disabled={isLoading || !adapter}
              onOptionSelect={handleLengthSelect}
              style={{ minWidth: 120 }}
            >
              {LENGTH_OPTIONS.map(o => (
                <Option key={o.value} value={o.value}>
                  {o.label}
                </Option>
              ))}
            </Dropdown>
            {isRemembering ? (
              <Spinner size="tiny" label="Saving style…" />
            ) : (
              <Button size="small" appearance="secondary" onClick={() => void handleRememberStyle()}>
                Remember this style
              </Button>
            )}
          </div>
        )}
        <QuickActions
          hasEmail={hasItem}
          onAction={prompt => void handleSend(prompt)}
          disabled={isLoading || !adapter}
        />
        <div style={{ display: "flex", gap: 8 }}>
          <textarea
            role="textbox"
            value={input}
            onChange={e => setInput(e.target.value)}
            onKeyDown={e => {
              if (e.key === "Enter" && !e.shiftKey) {
                e.preventDefault();
                void handleSend(input);
              }
            }}
            placeholder="Ask anything about your emails…"
            disabled={isLoading || !adapter}
            rows={2}
            style={{
              flex: 1,
              resize: "none",
              padding: "6px 8px",
              borderRadius: 4,
              border: `1px solid ${tokens.colorNeutralStroke1}`,
              fontFamily: "inherit",
              fontSize: 14,
            }}
          />
          <Button
            appearance="primary"
            onClick={() => void handleSend(input)}
            disabled={isLoading || !adapter || !input.trim()}
            aria-label="Send"
          >
            Send
          </Button>
        </div>
      </div>
    </div>
  );
}
