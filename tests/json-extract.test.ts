import { describe, expect, it } from "vitest";
import { stripCodeFence } from "../src/taskpane/json-extract";

describe("stripCodeFence", () => {
  it("stripCodeFence_JsonFence_UnwrapsContent", () => {
    expect(stripCodeFence('```json\n{"a":1}\n```')).toBe('{"a":1}');
  });

  it("stripCodeFence_PlainFence_UnwrapsContent", () => {
    expect(stripCodeFence('```\n{"a":1}\n```')).toBe('{"a":1}');
  });

  it("stripCodeFence_NoFence_ReturnsTrimmed", () => {
    expect(stripCodeFence('  {"a":1}  ')).toBe('{"a":1}');
  });
});
