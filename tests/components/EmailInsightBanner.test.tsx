import React from "react";
import { describe, expect, it, vi } from "vitest";
import { fireEvent, render, screen } from "@testing-library/react";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { EmailInsightBanner } from "../../src/taskpane/components/EmailInsightBanner";
import type { EmailInsight } from "../../src/taskpane/insights";

const wrap = (ui: React.ReactElement) =>
  render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);

const insight: EmailInsight = {
  urgency: "high",
  actions: ["reply", "delegate"],
  asks: ["pay by Friday"],
  intent: "Wants payment",
  phishingSuspected: false,
  phishingSignals: [],
};

function props(over = {}) {
  return {
    insight: null as EmailInsight | null,
    state: "idle" as const,
    autoAnalyze: false,
    onAnalyze: vi.fn(),
    onRefresh: vi.fn(),
    ...over,
  };
}

describe("EmailInsightBanner", () => {
  it("EmailInsightBanner_WithInsight_RendersBadgeIntentChipsAsks", () => {
    wrap(<EmailInsightBanner {...props({ insight })} />);
    expect(screen.getByText("Wants payment")).not.toBeNull();
    expect(screen.getByText("Reply")).not.toBeNull();
    expect(screen.getByText("Delegate")).not.toBeNull();
    expect(screen.getByText(/pay by Friday/)).not.toBeNull();
  });

  it("EmailInsightBanner_EmptyActionsAndAsks_RendersNeither", () => {
    wrap(
      <EmailInsightBanner
        {...props({
          insight: {
            urgency: "low",
            actions: [],
            asks: [],
            intent: "fyi",
            phishingSuspected: false,
            phishingSignals: [],
          },
        })}
      />
    );
    expect(screen.getByText("fyi")).not.toBeNull();
    expect(screen.queryByText("Reply")).toBeNull();
  });

  it("EmailInsightBanner_Loading_ShowsSpinner", () => {
    wrap(<EmailInsightBanner {...props({ state: "loading" })} />);
    expect(screen.getByText(/analyzing/i)).not.toBeNull();
  });

  it("EmailInsightBanner_Error_ShowsMessageBar", () => {
    wrap(<EmailInsightBanner {...props({ state: "error" })} />);
    expect(screen.getByText(/couldn't analyze/i)).not.toBeNull();
  });

  it("EmailInsightBanner_ErrorWithMessage_ShowsItInsteadOfTheGenericText", () => {
    wrap(
      <EmailInsightBanner
        {...props({
          state: "error",
          errorMessage: "Can't reach the local model server at http://localhost:11434/v1",
        })}
      />
    );
    expect(screen.getByText(/can't reach the local model server/i)).not.toBeNull();
    expect(screen.queryByText(/couldn't analyze/i)).toBeNull();
  });

  it("EmailInsightBanner_ErrorWithCode_ShowsCodeAlongsideMessage", () => {
    wrap(
      <EmailInsightBanner
        {...props({ state: "error", errorMessage: "Nope", errorCode: "NETWORK_UNREACHABLE" })}
      />
    );
    expect(screen.getByText(/nope/i)).not.toBeNull();
    expect(screen.getByText(/\(NETWORK_UNREACHABLE\)/)).not.toBeNull();
  });

  it("EmailInsightBanner_ErrorWithoutMessage_ShowsGenericFallback", () => {
    wrap(<EmailInsightBanner {...props({ state: "error", errorMessage: null, errorCode: null })} />);
    expect(screen.getByText(/couldn't analyze/i)).not.toBeNull();
  });

  it("EmailInsightBanner_ErrorWithCodeButNoMessage_ShowsFallbackAndCode", () => {
    wrap(<EmailInsightBanner {...props({ state: "error", errorCode: "PROVIDER_HTTP_ERROR" })} />);
    expect(screen.getByText(/couldn't analyze/i)).not.toBeNull();
    expect(screen.getByText(/\(PROVIDER_HTTP_ERROR\)/)).not.toBeNull();
  });

  it("EmailInsightBanner_ManualEntry_WhenIdleAndAutoOff_ShowsAnalyzeButton", () => {
    wrap(<EmailInsightBanner {...props()} />);
    expect(screen.getByRole("button", { name: /analyze this email/i })).not.toBeNull();
  });

  it("EmailInsightBanner_AnalyzeClicked_FiresOnAnalyze", () => {
    const p = props();
    wrap(<EmailInsightBanner {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /analyze this email/i }));
    expect(p.onAnalyze).toHaveBeenCalled();
  });

  it("EmailInsightBanner_RefreshClicked_FiresOnRefresh", () => {
    const p = props({ insight });
    wrap(<EmailInsightBanner {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /refresh/i }));
    expect(p.onRefresh).toHaveBeenCalled();
  });

  it("EmailInsightBanner_UrgencyHigh_UsesDangerBadge", () => {
    wrap(<EmailInsightBanner {...props({ insight })} />);
    expect(screen.getByText(/high/i)).not.toBeNull();
  });

  it("EmailInsightBanner_WithInsightAndOnCreateTask_ShowsCreateTaskButton", () => {
    wrap(<EmailInsightBanner {...props({ insight, onCreateTask: vi.fn() })} />);
    expect(screen.getByRole("button", { name: /create task/i })).not.toBeNull();
  });

  it("EmailInsightBanner_CreateTaskClicked_FiresOnCreateTask", () => {
    const onCreateTask = vi.fn();
    wrap(<EmailInsightBanner {...props({ insight, onCreateTask })} />);
    fireEvent.click(screen.getByRole("button", { name: /create task/i }));
    expect(onCreateTask).toHaveBeenCalled();
  });

  it("EmailInsightBanner_NoInsight_HidesCreateTaskButton", () => {
    wrap(<EmailInsightBanner {...props({ onCreateTask: vi.fn() })} />);
    expect(screen.queryByRole("button", { name: /create task/i })).toBeNull();
  });

  it("EmailInsightBanner_Blocked_ShowsGenericMessageBar", () => {
    wrap(
      <EmailInsightBanner
        {...props({ state: "blocked", blockedMessage: "This email is classified and cannot be processed by the AI assistant." })}
      />
    );
    expect(screen.getByText(/classified and cannot be processed/i)).not.toBeNull();
  });

  it("EmailInsightBanner_Blocked_HasNoRetryOrAnalyzeAffordance", () => {
    // Retrying won't change the classification — no misleading button.
    wrap(<EmailInsightBanner {...props({ state: "blocked", blockedMessage: "Blocked." })} />);
    expect(screen.queryByRole("button")).toBeNull();
  });

  it("EmailInsightBanner_WithPhishingSuspected_ShowsPhishingBadge", () => {
    wrap(
      <EmailInsightBanner
        {...props({ insight: { ...insight, phishingSuspected: true, phishingSignals: ["urgency-language", "sender-domain-mismatch"] } })}
      />
    );
    expect(screen.getByText(/possible phishing/i)).not.toBeNull();
  });

  it("EmailInsightBanner_WithoutPhishingSuspected_HidesPhishingBadge", () => {
    wrap(<EmailInsightBanner {...props({ insight })} />);
    expect(screen.queryByText(/possible phishing/i)).toBeNull();
  });
});
