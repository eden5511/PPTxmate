import type { AgentContext } from "@office-agents/core";
import { safeRun } from "./pptx/slide-zip";
import { createExecuteOfficeJsTool } from "./tools/execute-office-js";

export const WRITE_CHECK_MARKER = "PPTXMate write check";

export async function runWriteSelfCheck(
  ctx: AgentContext,
): Promise<{ slideId: string; position: number; text: string }> {
  const tool = createExecuteOfficeJsTool(ctx);
  const marker = `${WRITE_CHECK_MARKER} ${Date.now()}`;
  const result = await tool.execute("manual-write-self-check", {
    code: `
    const slides = context.presentation.slides;
    slides.load("items/id");
    await context.sync();
    const before = new Set(slides.items.map(s => s.id));
    slides.add();
    await context.sync();
    slides.load("items/id");
    await context.sync();
    const added = slides.items.filter(s => !before.has(s.id));
    if (added.length !== 1) throw new Error("Cannot uniquely identify the new test slide");
    const slide = slides.getItem(added[0].id);
    const box = slide.shapes.addTextBox(${JSON.stringify(marker)}, {left: 40, top: 60, width: 580, height: 100});
    box.name = "PPTXMateWriteCheck";
    box.textFrame.textRange.font.size = 28;
    box.load("id");
    await context.sync();
    context.presentation.setSelectedSlides([added[0].id]);
    await context.sync();
    return {slideId: added[0].id, shapeId: box.id};
  `,
    explanation: "Create a visible test page through the Agent writing tool",
  });
  const first = result.content.find((block) => block.type === "text");
  if (!first || first.type !== "text")
    throw new Error(
      "No write receipt; a test page may already exist. Do not retry blindly.",
    );
  const receipt = JSON.parse(first.text);
  if (
    !receipt.success ||
    !receipt.result?.slideId ||
    !receipt.result?.shapeId
  ) {
    throw new Error(
      `${receipt.error || "Write receipt lacks target IDs"}. A partial test page may exist; inspect the PPT before retrying.`,
    );
  }
  // Independent host read: tool success alone is not proof that the text landed.
  return safeRun(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id");
    const shape = slides
      .getItem(receipt.result.slideId)
      .shapes.getItem(receipt.result.shapeId);
    shape.textFrame.textRange.load("text");
    await context.sync();
    if (shape.textFrame.textRange.text !== marker)
      throw new Error(
        "Write acknowledged, but independent PPT read-back did not match. Result unverified.",
      );
    const position =
      slides.items.findIndex((slide) => slide.id === receipt.result.slideId) +
      1;
    if (!position) throw new Error("Test slide is absent from the current PPT");
    return { slideId: receipt.result.slideId, position, text: marker };
  });
}
