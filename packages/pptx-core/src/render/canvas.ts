import { PptxRenderError } from "../errors.js";
import type {
  Canvas2DContextLike,
  CanvasRenderer,
  PresentationModel,
  RenderCanvasOptions,
  SlideModel,
} from "../types.js";

export interface CanvasRendererDeps {
  /**
   * Převod dataURL -> drawable image objekt.
   * Browser impl může vracet HTMLImageElement.
   */
  loadImage(dataUrl: string): Promise<unknown>;
}

export function createCanvasRenderer(deps: CanvasRendererDeps): CanvasRenderer {
  return {
    async render(
      slide: SlideModel,
      presentation: PresentationModel,
      ctx: Canvas2DContextLike,
      options: RenderCanvasOptions = {}
    ) {
      const scale = options.scale ?? 1;
      const bg = options.background ?? "#ffffff";

      const targetW = Math.round(presentation.size.width * scale);
      const targetH = Math.round(presentation.size.height * scale);

      ctx.canvas.width = targetW;
      ctx.canvas.height = targetH;

      ctx.save();
      ctx.clearRect(0, 0, targetW, targetH);
      ctx.fillStyle = bg;
      ctx.fillRect(0, 0, targetW, targetH);
      ctx.restore();

      for (const el of slide.elements) {
        const x = el.x * scale;
        const y = el.y * scale;
        const w = el.width * scale;
        const h = el.height * scale;

        if (el.kind === "text") {
          ctx.save();
          ctx.fillStyle = "#111111";
          ctx.font = `${Math.max(12 * scale, 10)}px system-ui, sans-serif`;
          ctx.textBaseline = "top";

          const lines = el.text.split(/\r?\n/);
          const lh = Math.max(16 * scale, 12);
          lines.forEach((line, i) => {
            ctx.fillText(line, x, y + i * lh, w);
          });

          ctx.restore();
          continue;
        }

        if (el.kind === "image") {
          if (!el.dataUrl) continue;
          const img = await deps.loadImage(el.dataUrl);
          ctx.drawImage(img, x, y, w, h);
          continue;
        }

        // shape fallback
        ctx.save();
        ctx.fillStyle = "rgba(0,0,0,0.05)";
        ctx.fillRect(x, y, w, h);
        ctx.restore();
      }
    },
  };
}

export function createBrowserImageLoader(): CanvasRendererDeps["loadImage"] {
  return async (dataUrl: string) => {
    if (typeof Image === "undefined") {
      throw new PptxRenderError("Image constructor is not available in this runtime.");
    }

    return await new Promise<HTMLImageElement>((resolve, reject) => {
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => reject(new PptxRenderError("Failed to load image data URL."));
      img.src = dataUrl;
    });
  };
}
