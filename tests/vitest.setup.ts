import { vi } from "vitest";
import "@testing-library/jest-dom/vitest";

// jsdom does not implement ResizeObserver; stub it so Fluent UI components can load
vi.stubGlobal(
  "ResizeObserver",
  class ResizeObserver {
    observe() {}
    unobserve() {}
    disconnect() {}
  }
);

// jsdom does not implement scrollIntoView; stub it for components that auto-scroll
Element.prototype.scrollIntoView = vi.fn();

vi.stubGlobal("Office", {
  onReady: (cb: (info: { host: string; platform: string }) => void) =>
    cb({ host: "Outlook", platform: "PC" }),
  HostType: { Outlook: "Outlook", Excel: "Excel", Word: "Word" },
  EventType: {
    ItemChanged: "olkItemSelectedChanged",
    DialogMessageReceived: "olkDialogMessageReceived",
    DialogEventReceived: "olkDialogEventReceived",
  },
  CoercionType: { Text: "text", Html: "html" },
  AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
  MailboxEnums: {
    AttachmentContentFormat: { Base64: "base64", Url: "url", Eml: "eml", ICalendar: "iCalendar" },
  },
  context: {
    requirements: {
      isSetSupported: vi.fn(() => true),
    },
    ui: {
      displayDialogAsync: vi.fn(),
    },
    mailbox: {
      item: {
        body: {
          getAsync: vi.fn(),
          setAsync: vi.fn(),
        },
        subject: { getAsync: vi.fn() },
        from: { emailAddress: "sender@example.com", displayName: "Sender" },
        sender: { emailAddress: "sender@example.com", displayName: "Sender" },
        categories: {
          addAsync: vi.fn(),
        },
        displayReplyForm: vi.fn(),
        attachments: [],
        getAttachmentContentAsync: vi.fn(),
      },
      userProfile: { emailAddress: "user@example.com" },
      makeEwsRequestAsync: vi.fn(),
      getCallbackTokenAsync: vi.fn(),
      displayNewMessageForm: vi.fn(),
      addHandlerAsync: vi.fn(),
      removeHandlerAsync: vi.fn(),
    },
    roamingSettings: {
      get: vi.fn(),
      set: vi.fn(),
      remove: vi.fn(),
      saveAsync: vi.fn((callback?: (result: { status: string }) => void) => {
        callback?.({ status: "succeeded" });
      }),
    },
  },
});
