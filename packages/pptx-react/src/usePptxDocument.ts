import { useEffect, useMemo, useState } from "react";
import { createBrowserPptxEngine } from "@pptx-factory/core/browser";
import type { PresentationModel } from "@pptx-factory/core";

type InputFile = File | ArrayBuffer | Uint8Array | null | undefined;

export interface UsePptxDocumentResult {
  engine: ReturnType<typeof createBrowserPptxEngine>;
  presentation: PresentationModel | null;
  isLoading: boolean;
  error: Error | null;
}

async function normalizeToArrayBuffer(input: Exclude<InputFile, null | undefined>): Promise<ArrayBuffer> {
  if (input instanceof ArrayBuffer) return input;
  if (input instanceof Uint8Array) return input.buffer.slice(input.byteOffset, input.byteOffset + input.byteLength);
  return await input.arrayBuffer();
}

export function usePptxDocument(input: InputFile): UsePptxDocumentResult {
  const engine = useMemo(() => createBrowserPptxEngine(), []);
  const [presentation, setPresentation] = useState<PresentationModel | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<Error | null>(null);

  useEffect(() => {
    let cancelled = false;

    async function run() {
      if (!input) {
        setPresentation(null);
        setError(null);
        setIsLoading(false);
        return;
      }

      setIsLoading(true);
      setError(null);

      try {
        const arrayBuffer = await normalizeToArrayBuffer(input);
        const model = await engine.parse(arrayBuffer, { embedImagesAsDataUrl: true });
        if (!cancelled) setPresentation(model);
      } catch (e) {
        if (!cancelled) setError(e instanceof Error ? e : new Error(String(e)));
      } finally {
        if (!cancelled) setIsLoading(false);
      }
    }

    void run();

    return () => {
      cancelled = true;
    };
  }, [engine, input]);

  return { engine, presentation, isLoading, error };
}
