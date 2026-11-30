import { describe, expect, it } from "vitest";
import { ensureToolResult } from "../src/tool-result";

describe("tool result fallback", () => {
  it.each([
    undefined,
    { content: [], details: undefined },
    { content: [{ type: "text" as const, text: "  " }], details: undefined },
  ])("turns missing results into explicit errors", (result) => {
    const guarded = ensureToolResult(result, "read", "call-1", true);
    expect(
      JSON.stringify(JSON.parse((guarded.content[0] as any).text)),
    ).toContain('"retryable":true');
    expect(
      JSON.stringify(JSON.parse((guarded.content[0] as any).text)),
    ).toContain("TOOL_RESULT_MISSING");
  });
  it("does not authorize replay of a write with no receipt", () => {
    const result = JSON.stringify(
      JSON.parse(
        (
          ensureToolResult(undefined, "write", "call-2", false)
            .content[0] as any
        ).text,
      ),
    );
    expect(result).toContain('"mutationState":"uncertain"');
    expect(result).toContain('"retryable":false');
  });
  it("preserves image-only and successful results", () => {
    const result = {
      content: [
        { type: "image" as const, data: "AA==", mimeType: "image/png" },
      ],
      details: undefined,
    };
    expect(ensureToolResult(result, "screenshot", "call-3", true)).toBe(result);
  });
});
