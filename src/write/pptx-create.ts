import PptxGenJS from "pptxgenjs";
import { resolve } from "node:path";

export type PptxSlideBlock =
  | { type: "title"; title: string; subtitle?: string }
  | { type: "bullets"; title: string; items: string[] }
  | { type: "content"; title: string; body: string };

type PptxCtor = new () => {
  title: string;
  addSlide: () => {
    addText: (text: unknown, opts: Record<string, unknown>) => void;
  };
  writeFile: (opts: { fileName: string }) => Promise<unknown>;
};

export async function createPptx(options: {
  path: string;
  title?: string;
  slides: PptxSlideBlock[];
}): Promise<{ path: string; slideCount: number }> {
  const pptx = new (PptxGenJS as unknown as PptxCtor)();
  if (options.title) pptx.title = options.title;

  for (const block of options.slides) {
    const slide = pptx.addSlide();
    if (block.type === "title") {
      slide.addText(block.title, { x: 0.5, y: 2.2, w: 9, h: 1, fontSize: 36, bold: true });
      if (block.subtitle) {
        slide.addText(block.subtitle, { x: 0.5, y: 3.3, w: 9, h: 0.6, fontSize: 18 });
      }
    } else if (block.type === "bullets") {
      slide.addText(block.title, { x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true });
      slide.addText(
        block.items.map((t) => ({ text: t, options: { bullet: true } })),
        { x: 0.7, y: 1.2, w: 8.5, h: 4, fontSize: 18 },
      );
    } else {
      slide.addText(block.title, { x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true });
      slide.addText(block.body, { x: 0.5, y: 1.2, w: 9, h: 4, fontSize: 16 });
    }
  }

  const path = resolve(options.path);
  await pptx.writeFile({ fileName: path });
  return { path, slideCount: options.slides.length };
}
