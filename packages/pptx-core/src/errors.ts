export class PptxParseError extends Error {
  public readonly cause?: unknown;

  constructor(message: string, cause?: unknown) {
    super(message);
    this.name = "PptxParseError";
    this.cause = cause;
  }
}

export class PptxRenderError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "PptxRenderError";
  }
}
