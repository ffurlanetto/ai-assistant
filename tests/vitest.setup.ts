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
    RestVersion: { v1_0: "v1.0", v2_0: "v2.0", Beta: "beta" },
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
      displayNewMessageForm: vi.fn(),
      addHandlerAsync: vi.fn(),
      removeHandlerAsync: vi.fn(),
      // Default: identity-ish passthrough so tests that don't care about the
      // REST id still get a defined `EmailContext.id`. Tests exercising the
      // conversion itself override this per-case.
      convertToRestId: vi.fn((id: string) => `rest-${id}`),
      convertToEwsId: vi.fn((id: string) => `ews-${id}`),
      displayMessageForm: vi.fn(),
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
