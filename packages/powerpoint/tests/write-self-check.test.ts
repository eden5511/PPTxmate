import { beforeEach, describe, expect, it, vi } from "vitest";
const host = vi.hoisted(() => ({
  context: null as any,
  runs: 0,
  corruptRead: false,
}));
vi.mock("@office-agents/core", async () => ({
  sandboxedEval: (await import("../../sdk/src/sandbox")).sandboxedEval,
  resizeImage: vi.fn(),
}));
vi.mock("../src/lib/pptx/slide-zip", () => ({
  safeRun: async (callback: (context: any) => unknown) => {
    host.runs++;
    if (host.corruptRead && host.runs === 2)
      host.context.box.textFrame.textRange.text = "wrong";
    return callback(host.context);
  },
}));
import {
  runWriteSelfCheck,
  WRITE_CHECK_MARKER,
} from "../src/lib/write-self-check";
beforeEach(() => {
  host.runs = 0;
  host.corruptRead = false;
  vi.stubGlobal("PowerPoint", {});
  vi.stubGlobal("Office", {});
  const box = {
    id: "shape-check",
    name: "",
    load: vi.fn(),
    textFrame: { textRange: { text: "", font: { size: 12 }, load: vi.fn() } },
  };
  const slides: any = { items: [{ id: "original" }], load: vi.fn() };
  slides.add = vi.fn(() => {
    slides.items.push({ id: "test-slide" });
  });
  slides.getItem = vi.fn(() => ({
    shapes: {
      addTextBox: vi.fn((text: string) => {
        box.textFrame.textRange.text = text;
        return box;
      }),
      getItem: vi.fn(() => box),
    },
  }));
  host.context = {
    box,
    presentation: { slides, setSelectedSlides: vi.fn() },
    sync: vi.fn(async () => {}),
  };
});
describe("live write self-check", () => {
  it("executes the real tool and sandbox, syncs, then reads independently", async () => {
    const result = await runWriteSelfCheck({} as never);
    expect(result.slideId).toBe("test-slide");
    expect(result.position).toBe(2);
    expect(result.text).toContain(WRITE_CHECK_MARKER);
    expect(host.context.presentation.slides.items[0].id).toBe("original");
    expect(host.context.presentation.setSelectedSlides).toHaveBeenCalledWith([
      "test-slide",
    ]);
    expect(host.context.sync).toHaveBeenCalled();
    expect(host.runs).toBe(2);
  });
  it("does not report success when the independent read differs", async () => {
    host.corruptRead = true;
    await expect(runWriteSelfCheck({} as never)).rejects.toThrow(
      "did not match",
    );
  });
  it("surfaces host write failure rather than pretending it completed", async () => {
    host.context.presentation.slides.add.mockImplementation(() => {
      throw new Error("host write denied");
    });
    await expect(runWriteSelfCheck({} as never)).rejects.toThrow(
      "host write denied",
    );
    expect(host.runs).toBe(1);
  });
});
