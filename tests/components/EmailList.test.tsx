import React from "react";
import { describe, it, expect, vi } from "vitest";
import { render, screen, fireEvent, waitFor } from "@testing-library/react";
import { FluentProvider } from "@fluentui/react-components";
import { EmailList } from "../../src/taskpane/components/EmailList";
import { bnpLightTheme } from "../../src/taskpane/theme";

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={bnpLightTheme}>{ui}</FluentProvider>);
}

const EMAILS = [
  { id: "msg1", subject: "Hello", from: "alice@example.com" },
  { id: "msg2", subject: "Budget", from: "bob@example.com" },
];

const FOLDERS = [{ id: "f1", displayName: "Archive" }];
const TAGS = [{ id: "t1", displayName: "Urgent", color: "preset0" }];

function makeProps(overrides: Partial<React.ComponentProps<typeof EmailList>> = {}) {
  return {
    emails: EMAILS,
    disabled: false,
    onOpen: vi.fn(),
    onLoadFolders: vi.fn().mockResolvedValue(FOLDERS),
    onLoadTags: vi.fn().mockResolvedValue(TAGS),
    onMove: vi.fn().mockResolvedValue(undefined),
    onApplyTags: vi.fn().mockResolvedValue(undefined),
    onDelete: vi.fn().mockResolvedValue(undefined),
    ...overrides,
  };
}

describe("EmailList", () => {
  it("EmailList_WithNoSelection_HidesActionBar", () => {
    wrap(<EmailList {...makeProps()} />);
    expect(screen.queryByRole("button", { name: /move to/i })).toBeNull();
    expect(screen.queryByRole("button", { name: /apply tags/i })).toBeNull();
    expect(screen.queryByRole("button", { name: /delete/i })).toBeNull();
  });

  it("EmailList_WhenCheckboxToggled_ShowsActionBarWithCount", () => {
    wrap(<EmailList {...makeProps()} />);
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Hello" }));
    expect(screen.getByText("1 selected")).not.toBeNull();
    expect(screen.getByRole("button", { name: /move to/i })).not.toBeNull();
  });

  it("EmailList_ClickingSubject_CallsOnOpenWithId", () => {
    const props = makeProps();
    wrap(<EmailList {...props} />);
    fireEvent.click(screen.getByRole("button", { name: "Hello — alice@example.com" }));
    expect(props.onOpen).toHaveBeenCalledWith("msg1");
  });

  it("EmailList_MoveTo_LoadsFoldersAndCallsOnMoveWithSelectedIdsAndFolderName", async () => {
    const props = makeProps();
    wrap(<EmailList {...props} />);
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Hello" }));
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Budget" }));
    fireEvent.click(screen.getByRole("button", { name: /move to/i }));

    fireEvent.click(await screen.findByText("Archive"));

    await waitFor(() => expect(props.onMove).toHaveBeenCalledWith(["msg1", "msg2"], "Archive"));
  });

  it("EmailList_ApplyTags_LoadsTagsAndCallsOnApplyTagsWithSelectedIdsAndCheckedTags", async () => {
    const props = makeProps();
    wrap(<EmailList {...props} />);
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Hello" }));
    fireEvent.click(screen.getByRole("button", { name: /apply tags/i }));

    fireEvent.click(await screen.findByRole("checkbox", { name: "Urgent" }));
    fireEvent.click(screen.getByRole("button", { name: /apply \(1\)/i }));

    await waitFor(() => expect(props.onApplyTags).toHaveBeenCalledWith(["msg1"], ["Urgent"]));
  });

  it("EmailList_Delete_CallsOnDeleteWithSelectedIds", async () => {
    const props = makeProps();
    wrap(<EmailList {...props} />);
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Hello" }));
    fireEvent.click(screen.getByRole("button", { name: /delete/i }));

    await waitFor(() => expect(props.onDelete).toHaveBeenCalledWith(["msg1"]));
  });

  it("EmailList_WhenDisabled_ActionBarControlsAreDisabledWithReason", () => {
    wrap(<EmailList {...makeProps({ disabled: true, disabledReason: "Connect your account first" })} />);
    fireEvent.click(screen.getByRole("checkbox", { name: "Select Hello" }));

    const moveButton = screen.getByRole("button", { name: /move to/i });
    const tagsButton = screen.getByRole("button", { name: /apply tags/i });
    const deleteButton = screen.getByRole("button", { name: /delete/i });
    expect(moveButton).toBeDisabled();
    expect(tagsButton).toBeDisabled();
    expect(deleteButton).toBeDisabled();
    expect(moveButton).toHaveAttribute("title", "Connect your account first");
  });
});
