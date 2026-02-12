export type PptxInput = ArrayBuffer | Uint8Array;

export interface PresentationSize {
  width: number;
  height: number;
}

export interface PresentationModel {
  size: PresentationSize;
  slides: SlideModel[];
  meta?: {
    title?: string;
    author?: string;
    createdAt?: string;
    modifiedAt?: string;
  };
}

export interface SlideModel {
  id: string;
  sourcePath: string;
  index: number;
  elements: SlideElement[];
}

export type SlideElement = SlideTextElement | SlideImageElement | SlideShapeElement;

export interface SlideElementBase {
  id?: string;
  name?: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface SlideTextElement extends SlideElementBase {
  kind: "text";
  text: string;
  fontSize?: number;
  color?: string;
}

export interface SlideImageElement extends SlideElementBase {
  kind: "image";
  sourcePath: string | null;
  mimeType?: string;
  dataUrl?: string;
}

export interface SlideShapeElement extends SlideElementBase {
  kind: "shape";
  shapeType: string;
  fill?: string;
  stroke?: string;
}

export interface ParseOptions {
  strict?: boolean;
  /**
   * Pokud true, parser načte binary média a uloží dataUrl přímo do modelu.
   * Pro velké soubory můžeš vypnout a řešit média lazy-loadem.
   */
  embedImagesAsDataUrl?: boolean;
}

export interface RenderHtmlOptions {
  scale?: number;
  className?: string;
}

export interface RenderCanvasOptions {
  scale?: number;
  background?: string;
}

export interface Canvas2DContextLike {
  canvas: { width: number; height: number };
  save(): void;
  restore(): void;
  clearRect(x: number, y: number, w: number, h: number): void;
  fillRect(x: number, y: number, w: number, h: number): void;
  fillText(text: string, x: number, y: number, maxWidth?: number): void;
  drawImage(image: unknown, x: number, y: number, w: number, h: number): void;
  beginPath?(): void;
  roundRect?(x: number, y: number, w: number, h: number, radii?: number | number[]): void;
  clip?(): void;
  fillStyle: string | CanvasGradient | CanvasPattern;
  font: string;
  textBaseline: CanvasTextBaseline;
}

export interface ZipArchive {
  exists(path: string): boolean;
  readText(path: string): Promise<string>;
  readBinary(path: string): Promise<Uint8Array>;
  list(): string[];
}

export interface ZipLoader {
  load(input: PptxInput): Promise<ZipArchive>;
}

export interface XmlParserAdapter {
  parse<T = unknown>(xml: string): T;
}

export interface HtmlRenderer {
  render(slide: SlideModel, presentation: PresentationModel, options?: RenderHtmlOptions): string;
}

export interface CanvasRenderer {
  render(
    slide: SlideModel,
    presentation: PresentationModel,
    ctx: Canvas2DContextLike,
    options?: RenderCanvasOptions
  ): Promise<void>;
}

export interface PptxParserDeps {
  zipLoader: ZipLoader;
  xmlParser: XmlParserAdapter;
}

export interface PptxEngineConfig {
  parserDeps: PptxParserDeps;
  htmlRenderer?: HtmlRenderer;
  canvasRenderer?: CanvasRenderer;
}

export interface PptxEngine {
  parse(input: PptxInput, options?: ParseOptions): Promise<PresentationModel>;
  renderSlideToHtml(slide: SlideModel, presentation: PresentationModel, options?: RenderHtmlOptions): string;
  renderSlideToCanvas(
    slide: SlideModel,
    presentation: PresentationModel,
    ctx: Canvas2DContextLike,
    options?: RenderCanvasOptions
  ): Promise<void>;
}
