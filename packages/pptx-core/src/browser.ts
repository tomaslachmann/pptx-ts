import { createPptxEngine } from "./factory.js";
import { createBrowserParserDeps } from "./adapters/browser.js";
import { createHtmlRenderer } from "./render/html.js";
import { createBrowserImageLoader, createCanvasRenderer } from "./render/canvas.js";

export function createBrowserPptxEngine() {
  return createPptxEngine({
    parserDeps: createBrowserParserDeps(),
    htmlRenderer: createHtmlRenderer(),
    canvasRenderer: createCanvasRenderer({
      loadImage: createBrowserImageLoader(),
    }),
  });
}
