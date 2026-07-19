import React from "react";
import { describe, it, expect, vi, beforeEach } from "vitest";
import { render, screen, fireEvent, waitFor } from "@testing-library/react";
import { FluentProvider } from "@fluentui/react-components";
import { ChatPanel } from "../../src/taskpane/components/ChatPanel";
import { bnpLightTheme } from "../../src/taskpane/theme";

// `@fluentui/react-components`'s overflow hooks decide header-action visibility using
// real ResizeObserver + layout geometry, which jsdom does not compute. Mock just those
// two hooks (everything else passes through to the real module) so tests can force the
// "collapsed" (overflowing) state deterministically, independent of Fluent's own
// (separately tested) measurement algorithm.
const overflowMock = vi.hoisted(() => ({ hiddenIds: new Set<string>() }));

vi.mock("@fluentui/react-components", async (importOriginal) => {
  const actual = await importOriginal<typeof import("@fluentui/react-components")>();
  return {
    ...actual,
    useIsOverflowItemVisible: (id: string) => !overflowMock.hiddenIds.has(id),
    useOverflowMenu: () => ({
      ref: { current: null },
      overflowCount: overflowMock.hiddenIds.size,
      isOverflowing: overflowMock.hiddenIds.size > 0,
    }),
  };
});

vi.mock("../../src/taskpane/office-mail", () => ({
  getEmailContext: vi.fn().mockResolvedValue(null),
  hasActiveMailItem: vi.fn(() => false),
  isComposeMode: vi.fn(() => false),
  insertReplyBody: vi.fn().mockResolvedValue(undefined),
  getComposeBodyHtml: vi.fn().mockResolvedValue(""),
  addItemChangedHandler: vi.fn(),
  removeItemChangedHandler: vi.fn(),
}));

vi.mock("../../src/taskpane/mailbox-adapter", () => ({
  detectAdapter: vi.fn().mockResolvedValue({ type: "officejs" }),
  connectGraphAdapter: vi.fn(),
  elevateGraphAdapter: vi.fn(),
  reconnectGraphAdapter: vi.fn().mockResolvedValue({ type: "graph" }),
  disconnectGraphAdapter: vi.fn().mockResolvedValue({ type: "unavailable" }),
  getConnectedAccountName: vi.fn().mockResolvedValue("user@corp.com"),
  isGraphConsentError: vi.fn(() => false),
  getConsentScopes: vi.fn(() => []),
  openEmailForm: vi.fn(),
}));

vi.mock("../../src/taskpane/agent-loop", () => ({
  runAgentLoop: vi.fn().mockResolvedValue({ text: "Here is your answer.", sources: [] }),
  buildSystemPrompt: vi.fn().mockReturnValue("System prompt"),
  distillStyleProfile: vi.fn(),
  EMAIL_TOOLS: [],
  LARGE_DELETION_WARNING_THRESHOLD: 10,
}));

vi.mock("../../src/taskpane/triage", () => ({
  confirmBatchAction: vi.fn().mockResolvedValue(true),
}));

vi.mock("../../src/taskpane/history", () => ({
  listConversations: vi.fn(() => []),
  loadConversation: vi.fn(() => null),
  saveConversation: vi.fn(),
  deleteConversation: vi.fn(),
  newConversationId: vi.fn(() => "conv-1"),
  deriveTitle: vi.fn((t: string) => t.slice(0, 60)),
}));

vi.mock("../../src/taskpane/dashboard", () => ({
  formatTime: (iso: string) => {
    const d = new Date(iso);
    return Number.isNaN(d.getTime())
      ? ""
      : d.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
  },
  loadDashboard: vi.fn().mockResolvedValue({
    unreadCount: 3,
    needsReply: [{ id: "e1", subject: "Follow up", from: "a@corp.com", categories: [] }],
    meetings: [],
    categories: [],
    meetingsUnavailable: false,
  }),
}));

vi.mock("../../src/taskpane/ai-client", async () => {
  const actual = await vi.importActual<typeof import("../../src/taskpane/ai-client")>(
    "../../src/taskpane/ai-client"
  );
  return {
    ...actual,
    sendChat: vi.fn().mockResolvedValue({ content: "Here is your answer.", tool_calls: null }),
  };
});

vi.mock("../../src/taskpane/insights", () => ({ classifyEmail: vi.fn() }));

// Keep the real ensureFolderId/ensureTagsExist (pure orchestration, worth
// exercising end-to-end) but stub the two AI-calling functions.
vi.mock("../../src/taskpane/suggestions", async () => {
  const actual =
    await vi.importActual<typeof import("../../src/taskpane/suggestions")>(
      "../../src/taskpane/suggestions"
    );
  return {
    ...actual,
    suggestFolders: vi.fn(),
    suggestTags: vi.fn(),
  };
});

vi.mock("../../src/taskpane/settings", () => {
  const loadSettings = vi.fn().mockReturnValue({
    baseUrl: "https://api.openai.com/v1",
    apiKey: "sk-test",
    model: "gpt-4o-mini",
  });
  // Mirrors the real resolveSettings/applyPolicy resolution order (imposed
  // policy field > stored/user setting) against whatever `loadSettings` is
  // currently mocked to return, so tests can prove imposed policy values win
  // on the live path without pulling in the real Office roamingSettings I/O.
  const resolveSettings = vi.fn(
    (policy: { baseUrl?: string; apiKey?: string; model?: string } = {}) => {
      const settings = loadSettings();
      return {
        ...settings,
        ...(policy.baseUrl !== undefined ? { baseUrl: policy.baseUrl } : {}),
        ...(policy.apiKey !== undefined ? { apiKey: policy.apiKey } : {}),
        ...(policy.model !== undefined ? { model: policy.model } : {}),
      };
    }
  );
  return {
    loadSettings,
    resolveSettings,
    loadStyleProfile: vi.fn().mockReturnValue(null),
    saveStyleProfile: vi.fn().mockResolvedValue(undefined),
    isLoopbackBaseUrl: (url: string) => {
      try {
        return ["localhost", "127.0.0.1", "[::1]", "::1"].includes(
          new URL(url).hostname.toLowerCase()
        );
      } catch {
        return false;
      }
    },
  };
});

import {
  getEmailContext,
  hasActiveMailItem,
  isComposeMode,
  insertReplyBody,
  getComposeBodyHtml,
  addItemChangedHandler,
  removeItemChangedHandler,
} from "../../src/taskpane/office-mail";
import { runAgentLoop } from "../../src/taskpane/agent-loop";
import { loadSettings, resolveSettings, loadStyleProfile } from "../../src/taskpane/settings";
import {
  detectAdapter,
  connectGraphAdapter,
  elevateGraphAdapter,
  reconnectGraphAdapter,
  disconnectGraphAdapter,
  getConnectedAccountName,
  isGraphConsentError,
  getConsentScopes,
  openEmailForm,
} from "../../src/taskpane/mailbox-adapter";
import { loadDashboard } from "../../src/taskpane/dashboard";
import { AiError, sendChat } from "../../src/taskpane/ai-client";
import { classifyEmail } from "../../src/taskpane/insights";
import { suggestFolders, suggestTags } from "../../src/taskpane/suggestions";
import { BlockedByClassificationError } from "../../src/taskpane/data-classification";
import { confirmBatchAction } from "../../src/taskpane/triage";

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={bnpLightTheme}>{ui}</FluentProvider>);
}

describe("ChatPanel", () => {
  const onSettings = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(getEmailContext).mockResolvedValue(null);
    vi.mocked(runAgentLoop).mockResolvedValue({ text: "Here is your answer.", sources: [] });
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
    });
    vi.mocked(loadStyleProfile).mockReturnValue(null);
    vi.mocked(isGraphConsentError).mockReturnValue(false);
    vi.mocked(getConsentScopes).mockReturnValue([]);
    vi.mocked(loadDashboard).mockResolvedValue({
      unreadCount: 3,
      needsReply: [
        {
          id: "e1",
          subject: "Follow up",
          from: "a@corp.com",
          receivedAt: "2026-07-06T08:00:00Z",
          isRead: false,
          // Distinctive body preview text — must never leak into the AI digest,
          // which is metadata-only (see buildDaySummaryDigest security invariant).
          preview: "SECRET_BODY_TEXT_SHOULD_NOT_LEAK",
          categories: [],
        },
      ],
      meetings: [
        {
          id: "m1",
          subject: "Team Standup",
          start: "2026-07-06T09:30:00Z",
          end: "2026-07-06T10:00:00Z",
          organizer: "alice@corp.com",
          location: "Room A",
        },
      ],
      categories: [],
      meetingsUnavailable: false,
    });
    vi.mocked(sendChat).mockResolvedValue({ content: "Here is your answer.", tool_calls: null });
  });

  it("ChatPanel_OnMount_ShowsAccessBadge", async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/access/i)).not.toBeNull());
  });

  it("ChatPanel_WithAppNameProp_RendersProvidedName", () => {
    wrap(<ChatPanel onSettings={onSettings} appName="Acme Mail AI" />);
    expect(screen.queryByText("Acme Mail AI")).not.toBeNull();
    expect(screen.queryByText("AI Assistant")).toBeNull();
  });

  it("ChatPanel_WithoutAppNameProp_RendersDefaultName", () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    expect(screen.queryByText("AI Assistant")).not.toBeNull();
  });

  it("ChatPanel_TasksButton_OpensTasksPanel", async () => {
    localStorage.clear();
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /^tasks$/i }));
    expect(screen.getByText(/no tasks yet/i)).not.toBeNull();
  });

  it("ChatPanel_CreateTaskFromBanner_PersistsTask", async () => {
    localStorage.clear();
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
      autoAnalyze: true,
    });
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: "Invoice",
      from: "billing@x.com",
      body: "Pay.",
    });
    vi.mocked(classifyEmail).mockResolvedValue({
      urgency: "high",
      actions: ["reply"],
      asks: [],
      intent: "Wants payment",
    });
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /create task/i }));
    fireEvent.click(await screen.findByRole("button", { name: /^tasks$/i }));
    expect(await screen.findByDisplayValue("Wants payment")).not.toBeNull();
  });

  it("ChatPanel_WhenUserSendsMessage_AppendsUserAndAssistantBubbles", async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Show me today emails" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    await waitFor(() => expect(screen.queryByText("Here is your answer.")).not.toBeNull());
    expect(screen.queryByText("Show me today emails")).not.toBeNull();
  });

  it("ChatPanel_OnMount_ShowsZeroTokenCounterBeforeAnySend", async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    expect(await screen.findByText(/~0 tokens this conversation/i)).not.toBeNull();
  });

  it("ChatPanel_AfterResponseWithUsageData_UpdatesTokenCounter", async () => {
    localStorage.clear();
    vi.mocked(runAgentLoop).mockResolvedValue({
      text: "Here is your answer.",
      sources: [],
      usage: { prompt_tokens: 100, completion_tokens: 34, total_tokens: 134 },
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Show me today emails" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    expect(await screen.findByText(/~134 tokens this conversation/i)).not.toBeNull();
  });

  it("ChatPanel_AfterResponseWithoutUsageData_LeavesTokenCounterAtZero", async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Show me today emails" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    await waitFor(() => expect(screen.queryByText("Here is your answer.")).not.toBeNull());
    expect(screen.queryByText(/~0 tokens this conversation/i)).not.toBeNull();
  });

  it("ChatPanel_WithImposedOrgPolicy_UsesImposedBaseUrlOverStoredSettingsOnLiveAiCall", async () => {
    // roamingSettings holds a user-stored endpoint...
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://stored.example/v1",
      apiKey: "stored-key",
      model: "stored-model",
      graphClientId: "",
    });
    // ...but the org imposes a different one via config.json. The live chat
    // path must resolve through the policy, not the raw stored value.
    wrap(
      <ChatPanel
        onSettings={onSettings}
        policy={{ baseUrl: "https://imposed.example/v1", model: "imposed-model" }}
      />
    );
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Hello" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    await waitFor(() => expect(runAgentLoop).toHaveBeenCalled());
    expect(resolveSettings).toHaveBeenCalledWith({
      baseUrl: "https://imposed.example/v1",
      model: "imposed-model",
    });
    const settingsArg = vi.mocked(runAgentLoop).mock.calls[0][2] as {
      baseUrl: string;
      apiKey: string;
      model: string;
    };
    expect(settingsArg.baseUrl).toBe("https://imposed.example/v1");
    expect(settingsArg.model).toBe("imposed-model");
    // Fields the policy doesn't touch still come from the stored setting.
    expect(settingsArg.apiKey).toBe("stored-key");
  });

  it("ChatPanel_WhenClearButtonClicked_ResetsMessages", async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Hello" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));
    await waitFor(() => screen.queryByText("Here is your answer.") !== null);

    fireEvent.click(screen.getByRole("button", { name: /clear/i }));
    expect(screen.queryByText("Here is your answer.")).toBeNull();
    expect(screen.queryByText("Hello")).toBeNull();
  });

  it("ChatPanel_WhenApiKeyMissing_CallsOnSettings", async () => {
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "",
      apiKey: "",
      model: "",
      graphClientId: "",
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Hello" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    await waitFor(() => expect(onSettings).toHaveBeenCalled());
    expect(runAgentLoop).not.toHaveBeenCalled();
  });

  it("ChatPanel_WhenApiKeyBlankButLoopbackBaseUrl_SendsWithoutOpeningSettings", async () => {
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "http://localhost:11434/v1",
      apiKey: "",
      model: "gpt-oss-120b",
      graphClientId: "",
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Hello" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    await waitFor(() => expect(screen.queryByText("Here is your answer.")).not.toBeNull());
    expect(onSettings).not.toHaveBeenCalled();
  });

  it("ChatPanel_WithEmailContext_ShowsContextPill", async () => {
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: "Q3 Budget Review",
      from: "boss@corp.com",
      body: "Please review.",
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/Q3 Budget Review/)).not.toBeNull());
  });

  it("ChatPanel_WhenAgentLoopStreamsDeltas_ShowsProgressiveTextThenSettlesToFinalReply", async () => {
    vi.mocked(runAgentLoop).mockImplementation(
      async (_history, _adapter, _settings, _onToolStatus, onDelta) => {
        await new Promise((resolve) => setTimeout(resolve, 0));
        onDelta?.("Hel");
        await new Promise((resolve) => setTimeout(resolve, 0));
        onDelta?.("lo!");
        return { text: "Hello!", sources: [] };
      }
    );

    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Hi" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    await waitFor(() => expect(screen.queryByText("Hel")).not.toBeNull());
    await waitFor(() => expect(screen.queryByText("Hello!")).not.toBeNull());
  });

  it("ChatPanel_WhenRunAgentLoopReturnsSources_RendersSourcesUnderTheAnswer", async () => {
    vi.mocked(runAgentLoop).mockResolvedValue({
      text: "Here is your answer.",
      sources: [{ id: "msg1", subject: "Hello", from: "alice@example.com" }],
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Summarize my inbox" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    await waitFor(() => expect(screen.queryByText("Here is your answer.")).not.toBeNull());
    expect(screen.queryByText("Sources")).not.toBeNull();
    expect(screen.queryByText("Hello — alice@example.com")).not.toBeNull();
  });

  it("ChatPanel_WhenRunAgentLoopReturnsNoSources_RendersNoSourcesBlock", async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Hi" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    await waitFor(() => expect(screen.queryByText("Here is your answer.")).not.toBeNull());
    expect(screen.queryByText("Sources")).toBeNull();
  });

  it("ChatPanel_WhenAgentLoopFails_ShowsErrorMessage", async () => {
    vi.mocked(runAgentLoop).mockRejectedValue(new Error("Network error"));
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);

    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Hello" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    await waitFor(() => expect(screen.queryByText(/something went wrong/i)).not.toBeNull());
  });

  it("ChatPanel_WhenItemChanges_RefreshesContextPill", async () => {
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: "First subject",
      from: "a@corp.com",
      body: "First body.",
    });

    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/First subject/)).not.toBeNull());

    // A handler must have been registered on mount.
    expect(addItemChangedHandler).toHaveBeenCalledTimes(1);
    const registeredHandler = vi.mocked(addItemChangedHandler).mock.calls[0][0];

    // Simulate the user selecting a different email.
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: "Second subject",
      from: "b@corp.com",
      body: "Second body.",
    });
    registeredHandler();

    await waitFor(() => expect(screen.queryByText(/Second subject/)).not.toBeNull());
    expect(screen.queryByText(/First subject/)).toBeNull();
  });

  it("ChatPanel_WhenAdapterUnavailable_ShowsConnectButton", async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: "unavailable" } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole("button", { name: /connect account/i })).not.toBeNull()
    );
  });

  it("ChatPanel_WhenConnectSucceeds_ShowsFullAccessBadge", async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: "unavailable" } as never);
    vi.mocked(connectGraphAdapter).mockResolvedValue({ type: "graph" } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole("button", { name: /connect account/i })).not.toBeNull()
    );
    fireEvent.click(screen.getByRole("button", { name: /connect account/i }));
    await waitFor(() => expect(screen.queryByText(/full access/i)).not.toBeNull());
  });

  it("ChatPanel_WhenBadgeClickedWhileUnavailable_TriggersConnect", async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: "unavailable" } as never);
    vi.mocked(connectGraphAdapter).mockResolvedValue({ type: "graph" } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/not connected/i)).not.toBeNull());

    fireEvent.click(screen.getByText(/not connected/i));

    await waitFor(() => expect(connectGraphAdapter).toHaveBeenCalled());
    await waitFor(() => expect(screen.queryByText(/full access/i)).not.toBeNull());
  });

  it(
    "ChatPanel_WhenToolNeedsConsent_ShowsGrantPermissionButtonThenElevates",
    async () => {
      vi.mocked(isGraphConsentError).mockReturnValue(true);
      vi.mocked(runAgentLoop).mockRejectedValue(new Error("needs consent"));
      vi.mocked(elevateGraphAdapter).mockResolvedValue({ type: "graph" } as never);
      wrap(<ChatPanel onSettings={onSettings} />);
      await waitFor(() => screen.queryByRole("textbox") !== null);

      fireEvent.change(screen.getByRole("textbox"), { target: { value: "Label this email" } });
      fireEvent.click(screen.getByRole("button", { name: /send/i }));

      await waitFor(() =>
        expect(screen.queryByRole("button", { name: /grant permission/i })).not.toBeNull()
      );

      fireEvent.click(screen.getByRole("button", { name: /grant permission/i }));

      await waitFor(() => expect(elevateGraphAdapter).toHaveBeenCalled());
      await waitFor(() =>
        expect(screen.queryByRole("button", { name: /grant permission/i })).toBeNull()
      );
    },
    // This test's full render + two waitFor cycles sits right at the default
    // 5000ms vitest timeout under CI load (observed 5503ms/5692ms on a
    // shared runner vs. ~1.6s locally) — give it headroom rather than chase
    // a flake that doesn't reproduce locally.
    15000
  );

  it(
    "ChatPanel_WhenToolNeedsConsent_ElevatesOnlyTheSpecificScopeTheToolNeeded",
    async () => {
      // I1: a label/delete tool only needs MailboxSettings.ReadWrite — the
      // re-consent popup must request only that, never the full feature-scope
      // bundle (which would drag in the admin-consent-only
      // RecordsManagement.ReadWrite.All and break "Grant permission" for a
      // non-admin user).
      vi.mocked(isGraphConsentError).mockReturnValue(true);
      vi.mocked(getConsentScopes).mockReturnValue(["MailboxSettings.ReadWrite"]);
      vi.mocked(runAgentLoop).mockRejectedValue(new Error("needs consent"));
      vi.mocked(elevateGraphAdapter).mockResolvedValue({ type: "graph" } as never);
      wrap(<ChatPanel onSettings={onSettings} />);
      await waitFor(() => screen.queryByRole("textbox") !== null);

      fireEvent.change(screen.getByRole("textbox"), { target: { value: "Label this email" } });
      fireEvent.click(screen.getByRole("button", { name: /send/i }));

      await waitFor(() =>
        expect(screen.queryByRole("button", { name: /grant permission/i })).not.toBeNull()
      );

      fireEvent.click(screen.getByRole("button", { name: /grant permission/i }));

      await waitFor(() =>
        expect(elevateGraphAdapter).toHaveBeenCalledWith(expect.anything(), [
          "MailboxSettings.ReadWrite",
        ])
      );
    },
    // Same CI-load headroom as the sibling test above (observed 4660-4975ms,
    // right at the default 5000ms edge).
    15000
  );

  it("ChatPanel_WhenConnectFails_ShowsError", async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: "unavailable" } as never);
    vi.mocked(connectGraphAdapter).mockResolvedValue({ type: "unavailable" } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole("button", { name: /connect account/i })).not.toBeNull()
    );
    fireEvent.click(screen.getByRole("button", { name: /connect account/i }));
    await waitFor(() => expect(screen.queryByText(/connection failed/i)).not.toBeNull());
  });

  describe("style coaching and memory", () => {
    async function sendAndAwaitReply() {
      await waitFor(() => screen.queryByRole("textbox") !== null);
      fireEvent.change(screen.getByRole("textbox"), { target: { value: "Draft a reply" } });
      fireEvent.click(screen.getByRole("button", { name: /send/i }));
      await waitFor(() => expect(screen.queryByText("Here is your answer.")).not.toBeNull());
    }

    it("ChatPanel_BeforeAnyReply_DoesNotShowRememberStyleButton", async () => {
      wrap(<ChatPanel onSettings={onSettings} />);
      await waitFor(() => screen.queryByRole("textbox") !== null);
      expect(screen.queryByRole("button", { name: /remember this style/i })).toBeNull();
    });

    it("ChatPanel_AfterAssistantReplies_NeverShowsRememberStyleButton", async () => {
      wrap(<ChatPanel onSettings={onSettings} />);
      await sendAndAwaitReply();
      expect(screen.queryByRole("button", { name: /remember this style/i })).toBeNull();
    });

    it("ChatPanel_AfterADraftExists_DoesNotShowInlineToneOrLengthControls", async () => {
      // Tone/length now live in Preferences (StyleProfileEditor); the chat footer
      // no longer surfaces the intermittent inline dropdowns.
      wrap(<ChatPanel onSettings={onSettings} />);
      await sendAndAwaitReply();
      expect(screen.queryByRole("combobox", { name: /tone/i })).toBeNull();
      expect(screen.queryByRole("combobox", { name: /length/i })).toBeNull();
    });

    it("ChatPanel_AfterAssistantReplies_PersistsConversation", async () => {
      const { saveConversation } = await import("../../src/taskpane/history");
      wrap(<ChatPanel onSettings={onSettings} />);
      await sendAndAwaitReply();
      await waitFor(() => expect(saveConversation).toHaveBeenCalled());
    });

    it("ChatPanel_WhenHistoryIconClicked_OpensHistoryPanel", async () => {
      wrap(<ChatPanel onSettings={onSettings} />);
      await waitFor(() => screen.queryByRole("textbox") !== null);
      fireEvent.click(screen.getByRole("button", { name: /conversation history/i }));
      expect(await screen.findByText(/new conversation/i)).not.toBeNull();
    });

    it("ChatPanel_WhenResumeSelected_RestoresMessages", async () => {
      const { listConversations, loadConversation } = await import("../../src/taskpane/history");
      vi.mocked(listConversations).mockReturnValue([
        {
          id: "x",
          title: "Prior",
          createdAt: 1,
          updatedAt: 2,
          messages: [],
          displayMessages: [{ role: "assistant", content: "Restored reply" }],
        },
      ]);
      vi.mocked(loadConversation).mockReturnValue({
        id: "x",
        title: "Prior",
        createdAt: 1,
        updatedAt: 2,
        messages: [],
        displayMessages: [{ role: "assistant", content: "Restored reply" }],
      });
      wrap(<ChatPanel onSettings={onSettings} />);
      await waitFor(() => screen.queryByRole("textbox") !== null);
      fireEvent.click(screen.getByRole("button", { name: /conversation history/i }));
      fireEvent.click(await screen.findByText("Prior"));
      expect(await screen.findByText("Restored reply")).not.toBeNull();
    });

    it("ChatPanel_WhenNonActiveConversationDeleted_RemovesItFromTheList", async () => {
      const { listConversations, deleteConversation } = await import("../../src/taskpane/history");
      const recordA = {
        id: "a",
        title: "Conversation A",
        createdAt: 1,
        updatedAt: 2,
        messages: [],
        displayMessages: [],
      };
      const recordB = {
        id: "b",
        title: "Conversation B",
        createdAt: 3,
        updatedAt: 4,
        messages: [],
        displayMessages: [],
      };
      vi.mocked(listConversations).mockReturnValue([recordA, recordB]);
      vi.mocked(deleteConversation).mockImplementation(() => {
        vi.mocked(listConversations).mockReturnValue([recordB]);
      });

      wrap(<ChatPanel onSettings={onSettings} />);
      await waitFor(() => screen.queryByRole("textbox") !== null);
      fireEvent.click(screen.getByRole("button", { name: /conversation history/i }));

      expect(await screen.findByText("Conversation A")).not.toBeNull();
      expect(screen.getByText("Conversation B")).not.toBeNull();

      fireEvent.click(screen.getByRole("button", { name: /delete conversation a/i }));

      expect(deleteConversation).toHaveBeenCalledWith("a");
      await waitFor(() => expect(screen.queryByText("Conversation A")).toBeNull());
      // Panel stays open and the surviving conversation is still visible.
      expect(screen.getByText("Conversation B")).not.toBeNull();
      expect(screen.queryByText(/new conversation/i)).not.toBeNull();
    });

    it("ChatPanel_DashboardIconClicked_OpensDashboardAndLoads", async () => {
      wrap(<ChatPanel onSettings={onSettings} />);
      await waitFor(() => screen.queryByRole("textbox") !== null);
      fireEvent.click(screen.getByRole("button", { name: /dashboard/i }));
      await waitFor(() => expect(loadDashboard).toHaveBeenCalled());
      expect(await screen.findByText("Dashboard")).not.toBeNull();
    });

    it("ChatPanel_SummarizeMyDay_CallsAiWithDigest", async () => {
      wrap(<ChatPanel onSettings={onSettings} />);
      await waitFor(() => screen.queryByRole("textbox") !== null);
      fireEvent.click(screen.getByRole("button", { name: /dashboard/i }));
      await waitFor(() => expect(loadDashboard).toHaveBeenCalled());

      fireEvent.click(await screen.findByRole("button", { name: /summarize my day/i }));

      await waitFor(() => expect(sendChat).toHaveBeenCalled());
      expect(await screen.findByText("Here is your answer.")).not.toBeNull();

      // The digest must be built from DashboardData (counts/subjects/senders),
      // never raw mail bodies, and framed as untrusted data in the system prompt.
      const [messages] = vi.mocked(sendChat).mock.calls[0];
      expect(messages[0].role).toBe("system");
      expect(messages[0].content).toMatch(/untrusted/i);
      expect(messages[1].role).toBe("user");
      expect(messages[1].content).toContain("Follow up");
      expect(messages[1].content).toContain("a@corp.com");
      // Meeting digest must include times formatted as HH:MM (AM/PM optional depending on locale) and subject
      expect(messages[1].content).toMatch(/\d{1,2}:\d{2}.*Team Standup/);
      // Regression guard: the digest must never carry raw email body/preview
      // content, only metadata (subject/sender/counts/times).
      expect(messages[1].content).not.toContain("SECRET_BODY_TEXT_SHOULD_NOT_LEAK");
    });

    it("ChatPanel_SummarizeMyDayWithoutApiKey_CallsOnSettingsInsteadOfAi", async () => {
      vi.mocked(loadSettings).mockReturnValue({
        baseUrl: "",
        apiKey: "",
        model: "",
        graphClientId: "",
      });
      wrap(<ChatPanel onSettings={onSettings} />);
      await waitFor(() => screen.queryByRole("textbox") !== null);
      fireEvent.click(screen.getByRole("button", { name: /dashboard/i }));
      await waitFor(() => expect(loadDashboard).toHaveBeenCalled());

      fireEvent.click(await screen.findByRole("button", { name: /summarize my day/i }));

      await waitFor(() => expect(onSettings).toHaveBeenCalled());
      expect(sendChat).not.toHaveBeenCalled();
    });
  });
});

describe("ChatPanel account menu", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(getEmailContext).mockResolvedValue(null);
    vi.mocked(detectAdapter).mockResolvedValue({ type: "graph" } as never);
    vi.mocked(reconnectGraphAdapter).mockResolvedValue({ type: "graph" } as never);
    vi.mocked(disconnectGraphAdapter).mockResolvedValue({ type: "unavailable" } as never);
    vi.mocked(getConnectedAccountName).mockResolvedValue("user@corp.com");
    vi.mocked(loadStyleProfile).mockReturnValue(null);
  });

  it("ChatPanel_WhenConnected_BadgeMenuOffersSwitchAndExpand", async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    const trigger = await screen.findByRole("button", { name: /account menu/i });
    fireEvent.click(trigger);
    expect(await screen.findByRole("menuitem", { name: /switch account/i })).not.toBeNull();
    expect(screen.getByRole("menuitem", { name: /grant more permissions/i })).not.toBeNull();
    expect(screen.getByRole("menuitem", { name: /manage in settings/i })).not.toBeNull();
  });

  it("ChatPanel_WhenSwitchAccountClicked_CallsReconnectWithSwitchIntent", async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /account menu/i }));
    fireEvent.click(await screen.findByRole("menuitem", { name: /switch account/i }));
    await waitFor(() =>
      expect(reconnectGraphAdapter).toHaveBeenCalledWith(expect.anything(), "switch_account")
    );
  });

  it("ChatPanel_WhenGrantMoreClicked_CallsReconnectWithExpandIntent", async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /account menu/i }));
    fireEvent.click(await screen.findByRole("menuitem", { name: /grant more permissions/i }));
    await waitFor(() =>
      expect(reconnectGraphAdapter).toHaveBeenCalledWith(expect.anything(), "expand_permissions")
    );
  });

  it("ChatPanel_WhenManageInSettingsClicked_CallsOnSettings", async () => {
    const onSettings = vi.fn();
    wrap(<ChatPanel onSettings={onSettings} />);
    fireEvent.click(await screen.findByRole("button", { name: /account menu/i }));
    fireEvent.click(await screen.findByRole("menuitem", { name: /manage in settings/i }));
    expect(onSettings).toHaveBeenCalled();
  });

  it("ChatPanel_WhenReconnectSucceeds_ShowsConfirmationFeedback", async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /account menu/i }));
    fireEvent.click(await screen.findByRole("menuitem", { name: /switch account/i }));
    expect(await screen.findByText(/reconnected/i)).not.toBeNull();
  });

  it("ChatPanel_WhenReconnectFails_ShowsErrorFeedback", async () => {
    vi.mocked(reconnectGraphAdapter).mockResolvedValue({ type: "unavailable" } as never);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /account menu/i }));
    fireEvent.click(await screen.findByRole("menuitem", { name: /switch account/i }));
    expect(await screen.findByText(/reconnection failed/i)).not.toBeNull();
  });

  it("ChatPanel_WhenDisconnectClicked_DropsToNotConnected", async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /account menu/i }));
    fireEvent.click(await screen.findByRole("menuitem", { name: /disconnect/i }));
    await waitFor(() => expect(disconnectGraphAdapter).toHaveBeenCalled());
    expect(await screen.findByText(/^disconnected\.?$/i)).not.toBeNull();
  });
});

describe("ChatPanel quick actions gating", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(getEmailContext).mockResolvedValue(null);
    vi.mocked(detectAdapter).mockResolvedValue({ type: "graph" } as never);
    vi.mocked(loadStyleProfile).mockReturnValue(null);
  });

  it("ChatPanel_WhenMailItemPresent_EnablesQuickActions", async () => {
    vi.mocked(hasActiveMailItem).mockReturnValue(true);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    // Even though getEmailContext resolves null (flaky body read), item presence
    // alone must enable the quick actions. The button's accessible name comes
    // from the tooltip; query by the visible label text instead.
    await waitFor(() => expect(screen.getByText("Summarize").closest("button")).not.toBeDisabled());
  });

  it("ChatPanel_WhenNoMailItem_DisablesQuickActions", async () => {
    vi.mocked(hasActiveMailItem).mockReturnValue(false);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await waitFor(() => expect(screen.getByText("Summarize").closest("button")).toBeDisabled());
  });

  it("ChatPanel_AutoAnalyzeOnWithContext_TriggersClassification", async () => {
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
      autoAnalyze: true,
    });
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: "Invoice",
      from: "billing@x.com",
      body: "Pay soon.",
    });
    vi.mocked(classifyEmail).mockResolvedValue({
      urgency: "high",
      actions: ["reply"],
      asks: [],
      intent: "Wants payment now",
    });
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await waitFor(() => expect(screen.getByText("Wants payment now")).not.toBeNull());
  });

  it("ChatPanel_ManualAnalyzeNoApiKey_RoutesToSettings", async () => {
    const onSettings = vi.fn();
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "",
      model: "gpt-4o-mini",
      graphClientId: "",
      autoAnalyze: false,
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    fireEvent.click(await screen.findByRole("button", { name: /analyze this email/i }));
    expect(onSettings).toHaveBeenCalled();
  });
});

describe("ChatPanel compose mode", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(hasActiveMailItem).mockReturnValue(true);
    vi.mocked(isComposeMode).mockReturnValue(true);
    vi.mocked(detectAdapter).mockResolvedValue({ type: "graph" } as never);
    vi.mocked(loadStyleProfile).mockReturnValue(null);
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: "Draft subject",
      from: "",
      body: "Hi there, I wanted to reach out about...",
    });
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
      autoAnalyze: true,
    });
  });

  it("ChatPanel_ComposeMode_HidesAnalysisBanner", async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await screen.findByText("Proofread");
    expect(classifyEmail).not.toHaveBeenCalled();
    expect(screen.queryByText(/analyzing/i)).toBeNull();
    expect(screen.queryByRole("button", { name: /analyze this email/i })).toBeNull();
  });

  it("ChatPanel_ComposeMode_ShowsWritingActionsInsteadOfReadActions", async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    expect(await screen.findByText("Proofread")).not.toBeNull();
    expect(screen.getByText("Improve")).not.toBeNull();
    expect(screen.queryByText("Summarize")).toBeNull();
    expect(screen.queryByText("Draft Reply")).toBeNull();
    expect(screen.queryByText("Suggest Folder")).toBeNull();
    expect(screen.queryByText("Suggest Tags")).toBeNull();
  });

  it("ChatPanel_ComposeMode_UpdatesInputPlaceholder", async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    expect(
      await screen.findByPlaceholderText(/help write, proofread, or improve this email/i)
    ).not.toBeNull();
  });

  it("ChatPanel_ReadMode_KeepsReadActionsAndAnalysisBanner", async () => {
    vi.mocked(isComposeMode).mockReturnValue(false);
    vi.mocked(classifyEmail).mockResolvedValue({
      urgency: "high",
      actions: ["reply"],
      asks: [],
      intent: "Wants payment now",
    });
    wrap(<ChatPanel onSettings={vi.fn()} />);
    expect(await screen.findByText("Summarize")).not.toBeNull();
    expect(screen.getByText("Draft Reply")).not.toBeNull();
    expect(screen.queryByText("Proofread")).toBeNull();
    await waitFor(() => expect(classifyEmail).toHaveBeenCalled());
  });
});

describe("ChatPanel insert into draft (compose mode)", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(hasActiveMailItem).mockReturnValue(true);
    vi.mocked(isComposeMode).mockReturnValue(true);
    vi.mocked(detectAdapter).mockResolvedValue({ type: "graph" } as never);
    vi.mocked(loadStyleProfile).mockReturnValue(null);
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: "Draft subject",
      from: "",
      body: "Hi there, I wanted to reach out about...",
    });
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
      autoAnalyze: true,
    });
    vi.mocked(insertReplyBody).mockResolvedValue(undefined);
    vi.mocked(getComposeBodyHtml).mockResolvedValue("");
  });

  async function sendMessageAndGetInsertButton() {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);
    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Proofread this" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));
    await screen.findByText("Here is your answer.");
    return screen.findByRole("button", { name: /insert into email/i });
  }

  it("ChatPanel_ComposeMode_ShowsInsertButtonOnAssistantMessage", async () => {
    expect(await sendMessageAndGetInsertButton()).not.toBeNull();
  });

  it("ChatPanel_InsertIntoEmail_WhenClicked_CallsInsertReplyBodyImmediatelyAndShowsToast", async () => {
    const insertButton = await sendMessageAndGetInsertButton();
    fireEvent.click(insertButton);

    // No confirmation dialog: clicking the button IS the user's confirmation.
    // No signature was captured (getComposeBodyHtml resolves "" in this
    // test), so the second argument is the default empty tail.
    await waitFor(() => expect(insertReplyBody).toHaveBeenCalledWith("Here is your answer.", ""));
    expect(await screen.findByText("Draft updated.")).not.toBeNull();
  });

  it("ChatPanel_InsertIntoEmail_WithCapturedSignature_AppendsItAsTheSecondArgument", async () => {
    vi.mocked(getComposeBodyHtml).mockResolvedValue('<div id="Signature">Best, Alex</div>');
    const insertButton = await sendMessageAndGetInsertButton();
    fireEvent.click(insertButton);

    await waitFor(() =>
      expect(insertReplyBody).toHaveBeenCalledWith(
        "Here is your answer.",
        '<div id="Signature">Best, Alex</div>'
      )
    );
  });

  it("ChatPanel_InsertIntoEmail_WithFencedCodeBlockReply_InsertsOnlyBlockContent", async () => {
    vi.mocked(runAgentLoop).mockResolvedValueOnce({
      text:
        "Here's a tightened version, I fixed the greeting:\n\n" +
        "```\nHi Sam,\n\nThanks for the update.\n\nBest,\nAlex\n```\n\n" +
        "Let me know if you'd like it shorter.",
      sources: [],
    });
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);
    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Proofread this" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));
    fireEvent.click(await screen.findByRole("button", { name: /insert into email/i }));

    await waitFor(() =>
      expect(insertReplyBody).toHaveBeenCalledWith(
        "Hi Sam,\n\nThanks for the update.\n\nBest,\nAlex",
        ""
      )
    );
  });

  it("ChatPanel_InsertIntoEmail_WhenInsertRejects_ShowsErrorToastWithDetail", async () => {
    vi.mocked(insertReplyBody).mockRejectedValue(new Error("Compose not active"));
    const insertButton = await sendMessageAndGetInsertButton();
    fireEvent.click(insertButton);

    expect(
      await screen.findByText(/couldn't update the draft: compose not active/i)
    ).not.toBeNull();
  });

  it("ChatPanel_ReadMode_DoesNotShowInsertButton", async () => {
    vi.mocked(isComposeMode).mockReturnValue(false);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);
    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Hello" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));
    await screen.findByText("Here is your answer.");
    expect(screen.queryByRole("button", { name: /insert into email/i })).toBeNull();
  });
});

describe("ChatPanel folder/tag suggestions", () => {
  const FOLDERS = [
    { id: "f1", displayName: "Finance" },
    { id: "f2", displayName: "Personal" },
  ];
  const TAGS = [{ id: "c1", displayName: "Urgent", color: "preset0" }];

  function makeAdapter(overrides: Record<string, unknown> = {}) {
    return {
      type: "graph",
      listFolders: vi.fn().mockResolvedValue(FOLDERS),
      createFolder: vi.fn().mockResolvedValue({ id: "f3", displayName: "Archive" }),
      moveEmail: vi.fn().mockResolvedValue(undefined),
      listLabels: vi.fn().mockResolvedValue(TAGS),
      createLabel: vi.fn().mockResolvedValue({ id: "c2", displayName: "New Tag", color: "preset1" }),
      applyLabel: vi.fn().mockResolvedValue(undefined),
      getSensitivityLabel: vi.fn().mockResolvedValue(null),
      ...overrides,
    };
  }

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(hasActiveMailItem).mockReturnValue(true);
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: "Invoice",
      from: "billing@x.com",
      body: "Pay soon.",
      id: "msg1",
    });
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
      autoAnalyze: false,
      purviewFilterEnabled: false,
    });
    vi.mocked(loadStyleProfile).mockReturnValue(null);
  });

  it("ChatPanel_SuggestFolderExistingName_MovesWithoutCreating", async () => {
    const adapter = makeAdapter();
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    vi.mocked(suggestFolders).mockResolvedValue([{ name: "Finance", reason: "invoice" }]);

    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /suggest folder/i }));
    fireEvent.click(await screen.findByText("Finance"));

    await waitFor(() => expect(adapter.moveEmail).toHaveBeenCalledWith("msg1", "f1"));
    expect(adapter.createFolder).not.toHaveBeenCalled();
    expect(await screen.findByText(/moved to "finance"/i)).not.toBeNull();
  });

  it("ChatPanel_SuggestFolderNewName_CreatesThenMoves", async () => {
    const adapter = makeAdapter();
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    vi.mocked(suggestFolders).mockResolvedValue([{ name: "Archive", reason: "old" }]);

    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /suggest folder/i }));
    fireEvent.click(await screen.findByText("Archive"));

    await waitFor(() => expect(adapter.createFolder).toHaveBeenCalledWith("Archive"));
    expect(adapter.moveEmail).toHaveBeenCalledWith("msg1", "f3");
  });

  it("ChatPanel_SuggestTagsMixedSelection_CreatesMissingThenAppliesAll", async () => {
    const adapter = makeAdapter();
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    vi.mocked(suggestTags).mockResolvedValue([{ name: "New Tag", reason: "new" }]);

    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /suggest tags/i }));
    fireEvent.click(await screen.findByRole("checkbox", { name: /new tag/i }));
    fireEvent.click(screen.getByRole("checkbox", { name: /urgent/i }));
    fireEvent.click(screen.getByRole("button", { name: /apply \(2\)/i }));

    await waitFor(() => expect(adapter.createLabel).toHaveBeenCalledWith("New Tag"));
    expect(adapter.createLabel).not.toHaveBeenCalledWith("Urgent");
    expect(adapter.applyLabel).toHaveBeenCalledWith(
      "msg1",
      expect.arrayContaining(["New Tag", "Urgent"])
    );
    expect(await screen.findByText(/applied 2 tags/i)).not.toBeNull();
  });

  it("ChatPanel_SuggestFolderBlockedByClassification_ShowsGenericMessage", async () => {
    const adapter = makeAdapter();
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    vi.mocked(suggestFolders).mockRejectedValue(
      new BlockedByClassificationError("label", "Secret")
    );

    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /suggest folder/i }));

    expect(await screen.findByText(/classified/i)).not.toBeNull();
  });

  it("ChatPanel_WhenNotGraphConnected_SuggestFolderButtonDisabled", async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: "officejs" } as never);

    wrap(<ChatPanel onSettings={vi.fn()} />);
    await waitFor(() =>
      expect(screen.getByRole("button", { name: /suggest folder/i })).toBeDisabled()
    );
  });

  // Regression: listFolders/listLabels used to be called outside the
  // try/catch in handleSuggestFolder/handleSuggestTags, so a rejection there
  // (most commonly GraphConsentRequiredError, since MailboxSettings.ReadWrite
  // is rarely pre-consented) never resolved the button's loading state and
  // the menu/popover spun forever with no feedback.
  describe("listFolders/listLabels failure (infinite-spinner regression)", () => {
    it("ChatPanel_SuggestTagsListLabelsRejects_ShowsErrorInsteadOfHanging", async () => {
      const adapter = makeAdapter({
        listLabels: vi.fn().mockRejectedValue(new Error("network down")),
      });
      vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
      vi.mocked(isGraphConsentError).mockReturnValue(false);

      wrap(<ChatPanel onSettings={vi.fn()} />);
      fireEvent.click(await screen.findByRole("button", { name: /suggest tags/i }));

      expect(await screen.findByText(/couldn't get tag suggestions/i)).not.toBeNull();
      // The popover must not be stuck showing its loading spinner.
      expect(screen.queryByText(/thinking/i)).toBeNull();
    });

    it("ChatPanel_SuggestTagsListLabelsNeedsConsent_ShowsGrantPermissionBanner", async () => {
      const adapter = makeAdapter({
        listLabels: vi.fn().mockRejectedValue(new Error("needs consent")),
      });
      vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
      vi.mocked(isGraphConsentError).mockReturnValue(true);
      vi.mocked(getConsentScopes).mockReturnValue(["MailboxSettings.ReadWrite"]);

      wrap(<ChatPanel onSettings={vi.fn()} />);
      fireEvent.click(await screen.findByRole("button", { name: /suggest tags/i }));

      expect(await screen.findByRole("button", { name: /grant permission/i })).not.toBeNull();
      expect(screen.queryByText(/thinking/i)).toBeNull();
    });

    it("ChatPanel_SuggestFolderListFoldersRejects_ShowsErrorInsteadOfHanging", async () => {
      const adapter = makeAdapter({
        listFolders: vi.fn().mockRejectedValue(new Error("network down")),
      });
      vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
      vi.mocked(isGraphConsentError).mockReturnValue(false);

      wrap(<ChatPanel onSettings={vi.fn()} />);
      fireEvent.click(await screen.findByRole("button", { name: /suggest folder/i }));

      expect(await screen.findByText(/couldn't get folder suggestions/i)).not.toBeNull();
      expect(screen.queryByText(/thinking/i)).toBeNull();
    });
  });

  // Regression: the generic toast used to discard the real error, making it
  // impossible to tell a Graph API failure apart from an AI parsing failure
  // without devtools access. The toast must now include the original
  // error.message so the failure is self-diagnosing.
  describe("quick action toasts surface the real error detail", () => {
    it("ChatPanel_SuggestTagsGraphApiErrorRejects_ToastIncludesStatusDetail", async () => {
      const adapter = makeAdapter({
        listLabels: vi.fn().mockRejectedValue(new Error("Graph API error: Forbidden")),
      });
      vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
      vi.mocked(isGraphConsentError).mockReturnValue(false);

      wrap(<ChatPanel onSettings={vi.fn()} />);
      fireEvent.click(await screen.findByRole("button", { name: /suggest tags/i }));

      expect(
        await screen.findByText(/couldn't get tag suggestions: graph api error: forbidden/i)
      ).not.toBeNull();
    });

    it("ChatPanel_SuggestTagsJsonParseFailureRejects_ToastIncludesDetail", async () => {
      const adapter = makeAdapter();
      vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
      vi.mocked(suggestTags).mockRejectedValue(new Error("Could not suggest a tag."));

      wrap(<ChatPanel onSettings={vi.fn()} />);
      fireEvent.click(await screen.findByRole("button", { name: /suggest tags/i }));

      expect(
        await screen.findByText(/couldn't get tag suggestions: could not suggest a tag\./i)
      ).not.toBeNull();
    });

    it("ChatPanel_SuggestFolderAiErrorRejects_ToastIncludesDetail", async () => {
      const adapter = makeAdapter();
      vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
      vi.mocked(suggestFolders).mockRejectedValue(new AiError("Invalid API key", 401));

      wrap(<ChatPanel onSettings={vi.fn()} />);
      fireEvent.click(await screen.findByRole("button", { name: /suggest folder/i }));

      expect(
        await screen.findByText(/couldn't get folder suggestions: invalid api key/i)
      ).not.toBeNull();
    });

    it("ChatPanel_MoveToFolderRejects_ToastIncludesDetail", async () => {
      const adapter = makeAdapter({
        moveEmail: vi.fn().mockRejectedValue(new Error("Graph API error: Not Found")),
      });
      vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
      vi.mocked(suggestFolders).mockResolvedValue([{ name: "Finance", reason: "invoice" }]);

      wrap(<ChatPanel onSettings={vi.fn()} />);
      fireEvent.click(await screen.findByRole("button", { name: /suggest folder/i }));
      fireEvent.click(await screen.findByText("Finance"));

      expect(
        await screen.findByText(/couldn't move the email: graph api error: not found/i)
      ).not.toBeNull();
    });

    it("ChatPanel_ApplyTagsRejects_ToastIncludesDetail", async () => {
      const adapter = makeAdapter({
        applyLabel: vi.fn().mockRejectedValue(new Error("Graph API error: Bad Request")),
      });
      vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
      vi.mocked(suggestTags).mockResolvedValue([{ name: "Urgent", reason: "billing" }]);

      wrap(<ChatPanel onSettings={vi.fn()} />);
      fireEvent.click(await screen.findByRole("button", { name: /suggest tags/i }));
      fireEvent.click(await screen.findByRole("checkbox", { name: /urgent/i }));
      fireEvent.click(screen.getByRole("button", { name: /apply \(1\)/i }));

      expect(
        await screen.findByText(/couldn't apply tags: graph api error: bad request/i)
      ).not.toBeNull();
    });
  });
});

describe("ChatPanel header actions overflow", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    overflowMock.hiddenIds = new Set();
    vi.mocked(getEmailContext).mockResolvedValue(null);
    vi.mocked(detectAdapter).mockResolvedValue({ type: "officejs" } as never);
    vi.mocked(loadStyleProfile).mockReturnValue(null);
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
    });
    vi.mocked(loadDashboard).mockResolvedValue({
      unreadCount: 0,
      needsReply: [],
      meetings: [],
      categories: [],
      meetingsUnavailable: false,
    });
  });

  it("ChatPanel_HeaderActionsFit_ShowsIndividualButtonsAndNoMoreActionsMenu", async () => {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await screen.findByRole("button", { name: /dashboard/i });
    expect(screen.queryByRole("button", { name: /more actions/i })).toBeNull();
  });

  it("ChatPanel_HeaderActionsOverflow_ShowsMoreActionsMenuWithOverflowCount", async () => {
    overflowMock.hiddenIds = new Set(["dashboard", "tasks", "history", "rules", "settings", "clear"]);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    expect(await screen.findByRole("button", { name: /6 more actions/i })).not.toBeNull();
  });

  it("ChatPanel_HeaderActionsOverflow_MenuListsEachCollapsedActionByLabel", async () => {
    overflowMock.hiddenIds = new Set(["dashboard", "tasks", "history", "rules", "settings", "clear"]);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /more actions/i }));

    expect(await screen.findByRole("menuitem", { name: /^dashboard$/i })).not.toBeNull();
    expect(screen.getByRole("menuitem", { name: /^tasks$/i })).not.toBeNull();
    expect(screen.getByRole("menuitem", { name: /conversation history/i })).not.toBeNull();
    expect(screen.getByRole("menuitem", { name: /triage rules/i })).not.toBeNull();
    expect(screen.getByRole("menuitem", { name: /^settings$/i })).not.toBeNull();
    expect(screen.getByRole("menuitem", { name: /clear chat/i })).not.toBeNull();
  });

  it("ChatPanel_HeaderActionsOverflow_ClickingSettingsMenuItemCallsOnSettings", async () => {
    overflowMock.hiddenIds = new Set(["settings"]);
    const onSettings = vi.fn();
    wrap(<ChatPanel onSettings={onSettings} />);
    fireEvent.click(await screen.findByRole("button", { name: /1 more actions/i }));

    fireEvent.click(await screen.findByRole("menuitem", { name: /^settings$/i }));
    expect(onSettings).toHaveBeenCalled();
  });

  it("ChatPanel_HeaderActionsOverflow_ClickingDashboardMenuItemOpensDashboard", async () => {
    overflowMock.hiddenIds = new Set(["dashboard"]);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /1 more actions/i }));

    fireEvent.click(await screen.findByRole("menuitem", { name: /^dashboard$/i }));
    await waitFor(() => expect(loadDashboard).toHaveBeenCalled());
  });
});

describe("ChatPanel email list (open + bulk actions)", () => {
  const LISTED_EMAILS = [
    { id: "msg1", subject: "Hello", from: "alice@example.com" },
    { id: "msg2", subject: "Budget", from: "bob@example.com" },
  ];
  const FOLDERS = [{ id: "f1", displayName: "Archive" }];
  const TAGS = [{ id: "t1", displayName: "Urgent", color: "preset0" }];

  function makeAdapter(overrides: Record<string, unknown> = {}) {
    return {
      type: "graph",
      listFolders: vi.fn().mockResolvedValue(FOLDERS),
      listLabels: vi.fn().mockResolvedValue(TAGS),
      createFolder: vi.fn().mockResolvedValue({ id: "f2", displayName: "New" }),
      createLabel: vi.fn().mockResolvedValue({ id: "t2", displayName: "New Tag" }),
      moveEmail: vi.fn().mockResolvedValue(undefined),
      applyLabel: vi.fn().mockResolvedValue(undefined),
      deleteEmail: vi.fn().mockResolvedValue(undefined),
      getSensitivityLabel: vi.fn().mockResolvedValue(null),
      ...overrides,
    };
  }

  async function sendMessageAndGetEmailList() {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);
    fireEvent.change(screen.getByRole("textbox"), { target: { value: "List today's emails" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));
    return screen.findByRole("checkbox", { name: "Select Hello" });
  }

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(hasActiveMailItem).mockReturnValue(true);
    vi.mocked(isComposeMode).mockReturnValue(false);
    vi.mocked(getEmailContext).mockResolvedValue(null);
    vi.mocked(loadStyleProfile).mockReturnValue(null);
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
    });
    vi.mocked(confirmBatchAction).mockResolvedValue(true);
    vi.mocked(runAgentLoop).mockResolvedValue({
      text: "Here are your emails.",
      sources: [],
      listedEmails: LISTED_EMAILS,
    });
  });

  it("ChatPanel_AssistantMessageWithListedEmails_RendersEmailList", async () => {
    vi.mocked(detectAdapter).mockResolvedValue(makeAdapter() as never);
    await sendMessageAndGetEmailList();
    expect(screen.getByRole("checkbox", { name: "Select Budget" })).not.toBeNull();
  });

  it("ChatPanel_ComposeMode_NeverRendersEmailListEvenWithListedEmails", async () => {
    vi.mocked(detectAdapter).mockResolvedValue(makeAdapter() as never);
    vi.mocked(isComposeMode).mockReturnValue(true);
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);
    fireEvent.change(screen.getByRole("textbox"), { target: { value: "List today's emails" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));
    await screen.findByText("Here are your emails.");
    expect(screen.queryByRole("checkbox", { name: "Select Hello" })).toBeNull();
  });

  it("ChatPanel_EmailListOpenClicked_CallsOpenEmailFormWithAdapterType", async () => {
    vi.mocked(detectAdapter).mockResolvedValue(makeAdapter() as never);
    await sendMessageAndGetEmailList();
    fireEvent.click(screen.getByRole("button", { name: "Hello — alice@example.com" }));
    expect(openEmailForm).toHaveBeenCalledWith("msg1", "graph");
  });

  it("ChatPanel_CitationsSourceClicked_CallsOpenEmailForm", async () => {
    vi.mocked(detectAdapter).mockResolvedValue(makeAdapter() as never);
    vi.mocked(runAgentLoop).mockResolvedValue({
      text: "Summarized.",
      sources: [{ id: "msg1", subject: "Hello", from: "alice@example.com" }],
      listedEmails: [],
    });
    wrap(<ChatPanel onSettings={vi.fn()} />);
    await waitFor(() => screen.queryByRole("textbox") !== null);
    fireEvent.change(screen.getByRole("textbox"), { target: { value: "Summarize" } });
    fireEvent.click(screen.getByRole("button", { name: /send/i }));

    fireEvent.click(await screen.findByRole("button", { name: "Hello — alice@example.com" }));
    expect(openEmailForm).toHaveBeenCalledWith("msg1", "graph");
  });

  it("ChatPanel_BulkMove_MovesAllSelectedAndShowsSummaryToast", async () => {
    const adapter = makeAdapter();
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    await sendMessageAndGetEmailList();
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Hello" }));
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Budget" }));
    fireEvent.click(screen.getByRole("button", { name: /move to/i }));
    fireEvent.click(await screen.findByText("Archive"));

    await waitFor(() => expect(adapter.moveEmail).toHaveBeenCalledTimes(2));
    expect(adapter.moveEmail).toHaveBeenCalledWith("msg1", "f1");
    expect(adapter.moveEmail).toHaveBeenCalledWith("msg2", "f1");
    expect(await screen.findByText('Moved 2 emails to "Archive".')).not.toBeNull();
  });

  // Occasionally slow under full-suite CPU contention (same class of flake as
  // SettingsPanel_WhenModelOptionSelected_UpdatesSettingsModel) — raise the
  // timeout rather than the default 5000ms.
  it(
    "ChatPanel_BulkApplyTags_AppliesToAllSelectedAndShowsSummaryToast",
    async () => {
      const adapter = makeAdapter();
      vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
      await sendMessageAndGetEmailList();
      fireEvent.click(screen.getByRole("checkbox", { name: "Select Hello" }));
      fireEvent.click(screen.getByRole("button", { name: /apply tags/i }));
      fireEvent.click(await screen.findByRole("checkbox", { name: "Urgent" }));
      fireEvent.click(screen.getByRole("button", { name: /apply \(1\)/i }));

      await waitFor(() => expect(adapter.applyLabel).toHaveBeenCalledWith("msg1", ["Urgent"]));
      expect(await screen.findByText("Applied 1 tag to 1 email.")).not.toBeNull();
    },
    15000
  );

  it("ChatPanel_BulkDelete_PromptsConfirmationThenDeletesAllSelected", async () => {
    const adapter = makeAdapter();
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    vi.mocked(confirmBatchAction).mockResolvedValue(true);
    await sendMessageAndGetEmailList();
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Hello" }));
    fireEvent.click(screen.getByRole("button", { name: /delete/i }));

    await waitFor(() => expect(confirmBatchAction).toHaveBeenCalled());
    expect(confirmBatchAction).toHaveBeenCalledWith(expect.stringContaining("Hello"));
    await waitFor(() => expect(adapter.deleteEmail).toHaveBeenCalledWith("msg1"));
    expect(await screen.findByText("Deleted 1 email.")).not.toBeNull();
  });

  it("ChatPanel_BulkDelete_WhenDeclined_DeletesNothing", async () => {
    const adapter = makeAdapter();
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    vi.mocked(confirmBatchAction).mockResolvedValue(false);
    await sendMessageAndGetEmailList();
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Hello" }));
    fireEvent.click(screen.getByRole("button", { name: /delete/i }));

    await waitFor(() => expect(confirmBatchAction).toHaveBeenCalled());
    expect(adapter.deleteEmail).not.toHaveBeenCalled();
  });

  it("ChatPanel_BulkActionPartialFailure_ShowsErrorToastWithDetail", async () => {
    const adapter = makeAdapter({
      moveEmail: vi.fn().mockRejectedValue(new Error("Graph API error: Not Found")),
    });
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    await sendMessageAndGetEmailList();
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Hello" }));
    fireEvent.click(screen.getByRole("button", { name: /move to/i }));
    fireEvent.click(await screen.findByText("Archive"));

    expect(
      await screen.findByText(/couldn't move all emails: graph api error: not found/i)
    ).not.toBeNull();
  });
});

describe("ChatPanel task sync (Microsoft To Do)", () => {
  function makeAdapter(overrides: Record<string, unknown> = {}) {
    return {
      type: "graph",
      createRemoteTask: vi.fn().mockResolvedValue("todo-1"),
      updateRemoteTask: vi.fn().mockResolvedValue(undefined),
      deleteRemoteTask: vi.fn().mockResolvedValue(undefined),
      getSensitivityLabel: vi.fn().mockResolvedValue(null),
      ...overrides,
    };
  }

  beforeEach(() => {
    vi.clearAllMocks();
    localStorage.clear();
    vi.mocked(hasActiveMailItem).mockReturnValue(true);
    vi.mocked(isComposeMode).mockReturnValue(false);
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: "Invoice",
      from: "billing@x.com",
      body: "Pay soon.",
    });
    vi.mocked(loadStyleProfile).mockReturnValue(null);
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
    });
  });

  async function openTasksAndAdd() {
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /^tasks$/i }));
    fireEvent.click(screen.getByRole("button", { name: /add task/i }));
  }

  it("ChatPanel_AddTaskWithGraphConnected_CreatesRemoteTaskAndPersistsGraphTaskId", async () => {
    const adapter = makeAdapter();
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    await openTasksAndAdd();

    await waitFor(() =>
      expect(adapter.createRemoteTask).toHaveBeenCalledWith("Re: Invoice", undefined)
    );
    await waitFor(() => expect(screen.queryByText(/not synced/i)).toBeNull());
  });

  it("ChatPanel_ToggleTaskDoneWithGraphTaskId_CallsUpdateRemoteTaskWithStatus", async () => {
    const adapter = makeAdapter();
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    await openTasksAndAdd();
    await waitFor(() => expect(adapter.createRemoteTask).toHaveBeenCalled());

    fireEvent.click(screen.getByRole("checkbox"));

    await waitFor(() =>
      expect(adapter.updateRemoteTask).toHaveBeenCalledWith("todo-1", {
        title: "Re: Invoice",
        dueDate: undefined,
        done: true,
      })
    );
  });

  it("ChatPanel_DeleteTaskWithGraphTaskId_CallsDeleteRemoteTask", async () => {
    const adapter = makeAdapter();
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    await openTasksAndAdd();
    await waitFor(() => expect(adapter.createRemoteTask).toHaveBeenCalled());

    fireEvent.click(await screen.findByRole("button", { name: /delete re: invoice/i }));

    await waitFor(() => expect(adapter.deleteRemoteTask).toHaveBeenCalledWith("todo-1"));
  });

  it("ChatPanel_AddTaskWithOfficejsAdapter_StaysLocalOnlyNoErrorShown", async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: "officejs" } as never);
    await openTasksAndAdd();

    expect(await screen.findByRole("checkbox", { name: "Mark Re: Invoice done" })).not.toBeNull();
    expect(screen.queryByText(/couldn't/i)).toBeNull();
    expect(screen.queryByText(/not synced/i)).toBeNull();
  });

  it("ChatPanel_AddTaskWhenScopeNotConsented_ShowsConsentBannerButTaskStillCreatedLocally", async () => {
    const adapter = makeAdapter({
      createRemoteTask: vi.fn().mockRejectedValue(new Error("needs consent")),
    });
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    vi.mocked(isGraphConsentError).mockReturnValue(true);
    vi.mocked(getConsentScopes).mockReturnValue(["Tasks.ReadWrite"]);
    await openTasksAndAdd();

    expect(await screen.findByRole("checkbox", { name: "Mark Re: Invoice done" })).not.toBeNull();
    await waitFor(() => expect(adapter.createRemoteTask).toHaveBeenCalled());

    // The consent banner lives in the main chat view, not the Tasks panel
    // (which is a separate full-screen sub-view) — it becomes visible once
    // the user navigates back, since `needsConsent` state persists across
    // that toggle.
    fireEvent.click(screen.getByRole("button", { name: /close tasks/i }));
    await waitFor(() =>
      expect(screen.queryByRole("button", { name: /grant permission/i })).not.toBeNull()
    );
  });

  it("ChatPanel_SyncNetworkFailure_TaskStaysLocalWithoutBlockingUI", async () => {
    const adapter = makeAdapter({
      createRemoteTask: vi.fn().mockRejectedValue(new Error("network down")),
    });
    vi.mocked(detectAdapter).mockResolvedValue(adapter as never);
    vi.mocked(isGraphConsentError).mockReturnValue(false);
    await openTasksAndAdd();

    expect(await screen.findByRole("checkbox", { name: "Mark Re: Invoice done" })).not.toBeNull();
    await waitFor(() => expect(adapter.createRemoteTask).toHaveBeenCalled());
    expect(screen.queryByRole("button", { name: /grant permission/i })).toBeNull();
    expect(await screen.findByText(/not synced/i)).not.toBeNull();
  });
});
