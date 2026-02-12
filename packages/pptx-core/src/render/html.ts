import type { HtmlRenderer, PresentationModel, RenderHtmlOptions, SlideElement, SlideModel } from "../types.js";
import { escapeHtml } from "../utils.js";

function renderElement(el: SlideElement): string {
  const base = `position:absolute;left:${el.x}px;top:${el.y}px;width:${el.width}px;height:${el.height}px;`;
  if (el.kind === "text") {
    return `<div data-kind="text" style="${base}white-space:pre-wrap;overflow:hidden;">${escapeHtml(el.text)}</div>`;
  }

  if (el.kind === "image") {
    if (el.dataUrl) {
      return `<img data-kind="image" alt="" src="${el.dataUrl}" style="${base}object-fit:contain;" />`;
    }
    return `<div data-kind="image-placeholder" style="${base}display:flex;align-items:center;justify-content:center;border:1px dashed #bbb;color:#666;font-size:12px;">image</div>`;
  }

  return `<div data-kind="shape" style="${base}border:1px solid #888;"></div>`;
}

export function createHtmlRenderer(): HtmlRenderer {
  return {
    render(slide: SlideModel, presentation: PresentationModel, options: RenderHtmlOptions = {}) {
      const scale = options.scale ?? 1;
      const className = options.className ?? "";

      const width = presentation.size.width;
      const height = presentation.size.height;

      const inner = slide.elements.map(renderElement).join("");

      return `
<div class="${className}" data-slide-id="${slide.id}" style="position:relative;width:${width}px;height:${height}px;transform:scale(${scale});transform-origin:top left;background:#fff;overflow:hidden;">
  ${inner}
</div>`.trim();
    },
  };
}
