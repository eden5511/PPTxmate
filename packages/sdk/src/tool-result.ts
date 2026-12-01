import type { AgentTool, AgentToolResult } from "@earendil-works/pi-agent-core";

export function ensureToolResult(
  result: AgentToolResult<unknown> | undefined,
  toolName: string,
  toolCallId: string,
  readOnly: boolean,
): AgentToolResult<unknown> {
  if (
    Array.isArray(result?.content) &&
    result.content.some(
      (block) =>
        (block.type === "text" &&
          typeof block.text === "string" &&
          block.text.trim().length > 0) ||
        (block.type === "image" &&
          typeof block.data === "string" &&
          block.data.length > 0),
    )
  )
    return result;
  return {
    content: [
      {
        type: "text",
        text: JSON.stringify({
          success: false,
          code: "TOOL_RESULT_MISSING",
          toolName,
          toolCallId,
          retryable: readOnly,
          mutationState: readOnly ? "not_applicable" : "uncertain",
          error:
            "Execution returned no usable content. This is not a success receipt.",
          nextAction: readOnly
            ? "Retry the read once with a smaller scope."
            : "Inspect current state before retrying any write.",
        }),
      },
    ],
    details: undefined,
  };
}

export function guardToolResult(
  tool: AgentTool,
  isReadOnly: (args: unknown) => boolean,
): AgentTool {
  return {
    ...tool,
    execute: async (...args) =>
      ensureToolResult(
        await tool.execute(...args),
        tool.name,
        args[0],
        isReadOnly(args[1]),
      ),
  };
}
