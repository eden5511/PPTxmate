import { describe, expect, it } from "vitest";
import {
  compactPowerPointConversation,
  compactPowerPointContext,
  type CompactContextMessage,
} from "../src/lib/request-router";
import {
  routePowerPointMessage,
  powerPointToolAllowlist,
} from "../src/lib/tool-router";

const text = (value: string) => [{ type: "text", text: value }];
describe("task continuity and delivery evidence", () => {
  it("preserves prior task and assistant offer after a large turn is evicted", () => {
    const messages: CompactContextMessage[] = [
      {
        role: "user",
        content:
          "Fill charts from Excel on pages 3-7; leave pages 1-2 unchanged.",
      },
      {
        role: "assistant",
        content: [
          {
            type: "toolCall",
            id: "write-1",
            name: "edit_slide_chart",
            arguments: { code: "x".repeat(30000) },
          },
        ],
      },
      {
        role: "toolResult",
        toolCallId: "write-1",
        content: text(
          JSON.stringify({
            success: false,
            code: "WRITE_FAILED",
            mutationState: "uncertain",
            slideId: "slide-3",
          }),
        ),
      },
      {
        role: "assistant",
        content: text(
          "I finished the edits. Please use Save As to save the presentation.",
        ),
      },
      { role: "user", content: "Save as" },
    ];
    const before = JSON.stringify(messages);
    const compacted = compactPowerPointConversation(messages, {
      maxChars: 6000,
      recentMessageCount: 2,
    });
    const output = JSON.stringify(compacted);
    expect(output).toContain("task_handoff");
    expect(output).toContain("pages 1-2 unchanged");
    expect(output).toContain("Please use Save As");
    expect(output).toContain("priorAssistantClaimUnverified");
    expect(output).toContain("WRITE_FAILED");
    expect(output.length).toBeLessThanOrEqual(6000);
    expect(JSON.stringify(messages)).toBe(before);
  });
  it("retains failure receipts when old tool data is compressed", () => {
    const result = compactPowerPointContext(
      [
        {
          role: "assistant",
          content: [
            {
              type: "toolCall",
              id: "bad",
              name: "edit_slide_chart",
              arguments: {},
            },
          ],
        },
        {
          role: "toolResult",
          toolCallId: "bad",
          content: text(
            JSON.stringify({
              success: false,
              error: "write rejected",
              debug: "x".repeat(5000),
            }),
          ),
        },
        { role: "user", content: "continue" },
      ],
      { recentMessageCount: 1 },
    );
    const receipt = JSON.parse(
      (result[1].content as { text: string }[])[0].text,
    );
    expect(receipt.success).toBe(false);
    expect(receipt.error).toBe("write rejected");
    expect(receipt.toolName).toBe("edit_slide_chart");
  });
  it("keeps delivery follow-ups on the active task and enables visibility checks", () => {
    const info = {
      priorUserMessages: ["Modify chart colors using Excel data", "save as"],
    };
    expect(routePowerPointMessage("save as", info)).toBe("layout");
    expect(routePowerPointMessage("I can't see your result", info)).toBe(
      "verify",
    );
    expect(powerPointToolAllowlist("I can't see your result", info)).toBeNull();
  });
});
