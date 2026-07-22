import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  ARCHIVE_SCHEMA_VERSION,
  buildHistoryExport,
  exportHistoryAsJson,
} from "../src/taskpane/archive";
import { saveConversation, type ConversationRecord } from "../src/taskpane/history";

function record(id: string, updatedAt: number, title = "t"): ConversationRecord {
  return {
    id,
    title,
    createdAt: updatedAt,
    updatedAt,
    messages: [{ role: "user", content: "hello" }],
    displayMessages: [{ role: "user", content: "hello" }],
  };
}

const FIXED_NOW = new Date("2026-07-20T12:00:00.000Z");
const fixedNow = () => FIXED_NOW;

describe("buildHistoryExport", () => {
  beforeEach(() => localStorage.clear());
  afterEach(() => vi.restoreAllMocks());

  it("BuildHistoryExport_WithNoHistory_ReturnsEmptyConversationsArray", () => {
    const result = buildHistoryExport(fixedNow);
    expect(result.conversations).toEqual([]);
    expect(result.schemaVersion).toBe(ARCHIVE_SCHEMA_VERSION);
    expect(result.exportedAt).toBe(FIXED_NOW.toISOString());
  });

  it("BuildHistoryExport_WithSeededHistory_ReusesHistoryReadAndReturnsNewestFirst", () => {
    saveConversation(record("old", 100));
    saveConversation(record("new", 300));
    const result = buildHistoryExport(fixedNow);
    expect(result.conversations.map((c) => c.id)).toEqual(["new", "old"]);
    expect(result.conversations[0].messages).toEqual([{ role: "user", content: "hello" }]);
  });
});

describe("exportHistoryAsJson", () => {
  beforeEach(() => localStorage.clear());
  afterEach(() => vi.restoreAllMocks());

  it("ExportHistoryAsJson_WhenCalled_CreatesBlobUrlAndTriggersAnchorDownload", () => {
    saveConversation(record("a", 100, "Hello"));

    const createObjectURL = vi.fn(() => "blob:mock-url");
    const revokeObjectURL = vi.fn();
    vi.stubGlobal("URL", { ...URL, createObjectURL, revokeObjectURL });

    const clickSpy = vi.fn();
    const realCreateElement = document.createElement.bind(document);
    const createElementSpy = vi
      .spyOn(document, "createElement")
      .mockImplementation((tag: string) => {
        const el = realCreateElement(tag);
        if (tag === "a") {
          el.click = clickSpy;
        }
        return el;
      });

    let capturedBlob: Blob | undefined;
    createObjectURL.mockImplementation((blob: Blob) => {
      capturedBlob = blob;
      return "blob:mock-url";
    });

    exportHistoryAsJson(fixedNow);

    expect(createElementSpy).toHaveBeenCalledWith("a");
    expect(clickSpy).toHaveBeenCalledTimes(1);
    expect(createObjectURL).toHaveBeenCalledTimes(1);
    expect(revokeObjectURL).toHaveBeenCalledWith("blob:mock-url");
    expect(capturedBlob?.type).toBe("application/json");
  });

  it("ExportHistoryAsJson_WhenCalled_SetsFilenameWithIsoDateStamp", () => {
    const createObjectURL = vi.fn(() => "blob:mock-url");
    const revokeObjectURL = vi.fn();
    vi.stubGlobal("URL", { ...URL, createObjectURL, revokeObjectURL });

    let downloadName = "";
    const realCreateElement = document.createElement.bind(document);
    vi.spyOn(document, "createElement").mockImplementation((tag: string) => {
      const el = realCreateElement(tag);
      if (tag === "a") {
        el.click = vi.fn();
        Object.defineProperty(el, "download", {
          get: () => downloadName,
          set: (v: string) => {
            downloadName = v;
          },
        });
      }
      return el;
    });

    exportHistoryAsJson(fixedNow);

    expect(downloadName).toBe("ai-assistant-history-export-2026-07-20.json");
  });

  it("ExportHistoryAsJson_SerializedBlob_MatchesSeededHistoryShape", () => {
    saveConversation(record("a", 100, "Hello"));

    vi.stubGlobal("URL", {
      ...URL,
      createObjectURL: vi.fn(() => "blob:mock-url"),
      revokeObjectURL: vi.fn(),
    });

    // Capture the raw parts passed into the Blob constructor rather than
    // relying on Blob.prototype.text() (not implemented by every jsdom/undici
    // combination in CI) — this is the actual serialized payload either way.
    let capturedParts: BlobPart[] | undefined;
    const RealBlob = Blob;
    vi.stubGlobal(
      "Blob",
      class extends RealBlob {
        constructor(parts: BlobPart[], options?: BlobPropertyBag) {
          super(parts, options);
          capturedParts = parts;
        }
      }
    );

    const realCreateElement = document.createElement.bind(document);
    vi.spyOn(document, "createElement").mockImplementation((tag: string) => {
      const el = realCreateElement(tag);
      if (tag === "a") el.click = vi.fn();
      return el;
    });

    exportHistoryAsJson(fixedNow);

    const parsed = JSON.parse(String(capturedParts?.[0]));
    expect(parsed).toEqual({
      schemaVersion: ARCHIVE_SCHEMA_VERSION,
      exportedAt: FIXED_NOW.toISOString(),
      conversations: [record("a", 100, "Hello")],
    });
  });

  it("ExportHistoryAsJson_WhenBlobCreationThrows_SwallowsErrorAndDoesNotThrow", () => {
    vi.stubGlobal("URL", {
      ...URL,
      createObjectURL: vi.fn(() => {
        throw new Error("no Blob support");
      }),
      revokeObjectURL: vi.fn(),
    });

    expect(() => exportHistoryAsJson(fixedNow)).not.toThrow();
  });
});
