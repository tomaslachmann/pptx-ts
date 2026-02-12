import { PptxRenderError } from "./errors.js";
import { parsePresentation } from "./parser/presentation.js";
import type {
  Canvas2DContextLike,
  ParseOptions,
  PptxEngine,
  PptxEngineConfig,
  PptxInput,
  PresentationModel,
  RenderCanvasOptions,
  RenderHtmlOptions,
  SlideModel,
} from "./types.js";

export function createPptxEngine(config: PptxEngineConfig): PptxEngine {
  let lastParsed: PresentationModel | null = null;

  async function parse(input: PptxInput, options: ParseOptions = {}): Promise<PresentationModel> {
    const archive = await config.parserDeps.zipLoader.load(input);
    const parsed = await parsePresentation(archive, config.parserDeps.xmlParser, options);
    lastParsed = parsed;
    return parsed;
  }

  function renderSlideToHtml(
    slide: SlideModel,
    presentation: PresentationModel,
    options?: RenderHtmlOptions
  ): string {
    if (!config.htmlRenderer) {
      throw new PptxRenderError("HTML renderer is not configured. Pass htmlRenderer to createPptxEngine.");
    }
    return config.htmlRenderer.render(slide, presentation, options);
  }

  async function renderSlideToCanvas(
    slide: SlideModel,
    presentation: PresentationModel,
    ctx: Canvas2DContextLike,
    options?: RenderCanvasOptions
  ): Promise<void> {
    if (!config.canvasRenderer) {
      throw new PptxRenderError("Canvas renderer is not configured. Pass canvasRenderer to createPptxEngine.");
    }
    await config.canvasRenderer.render(slide, presentation, ctx, options);
  }

  return {
    parse,
    renderSlideToHtml,
    renderSlideToCanvas,
  };
}

export function getLastParsedPresentationForDebug(engine: ReturnType<typeof createPptxEngine>) {
  // intentionally omitted: keeping surface minimal
  return engine;
}
