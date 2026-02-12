import React, { useMemo, useState } from "react";
import type { PresentationModel } from "@pptx-factory/core";
import { usePptxDocument } from "./usePptxDocument.js";

type InputFile = File | ArrayBuffer | Uint8Array | null | undefined;

export interface PptxViewerProps {
  file: InputFile;
  className?: string;
  scale?: number;
  slideIndex?: number;
  onSlideIndexChange?: (index: number) => void;
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value));
}

function getCurrentIndex(presentation: PresentationModel | null, controlledIndex?: number): number {
  const max = Math.max((presentation?.slides.length ?? 1) - 1, 0);
  return clamp(controlledIndex ?? 0, 0, max);
}

export function PptxViewer(props: PptxViewerProps) {
  const { file, className, scale = 1, slideIndex, onSlideIndexChange } = props;
  const { engine, presentation, isLoading, error } = usePptxDocument(file);

  const [internalIndex, setInternalIndex] = useState(0);
  const index = getCurrentIndex(presentation, slideIndex ?? internalIndex);
  const currentSlide = presentation?.slides[index] ?? null;

  const html = useMemo(() => {
    if (!presentation || !currentSlide) return "";
    return engine.renderSlideToHtml(currentSlide, presentation, { scale });
  }, [engine, presentation, currentSlide, scale]);

  const total = presentation?.slides.length ?? 0;
  const canPrev = index > 0;
  const canNext = index < total - 1;

  const setIndex = (nextIndex: number) => {
    if (onSlideIndexChange) {
      onSlideIndexChange(nextIndex);
      return;
    }
    setInternalIndex(nextIndex);
  };

  if (isLoading) {
    return <div className={className}>Načítám PPTX…</div>;
  }

  if (error) {
    return <div className={className}>Chyba: {error.message}</div>;
  }

  if (!presentation || !currentSlide) {
    return <div className={className}>Vyber PPTX soubor.</div>;
  }

  return (
    <div className={className} style={{ display: "grid", gap: 12 }}>
      <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
        <button type="button" onClick={() => setIndex(index - 1)} disabled={!canPrev}>
          ◀ Předchozí
        </button>
        <button type="button" onClick={() => setIndex(index + 1)} disabled={!canNext}>
          Další ▶
        </button>
        <span style={{ marginLeft: 8 }}>
          Slide {index + 1} / {total}
        </span>
      </div>

      <div
        style={{
          overflow: "auto",
          border: "1px solid #ddd",
          borderRadius: 10,
          padding: 12,
          background: "#f8f8f8",
        }}
      >
        <div dangerouslySetInnerHTML={{ __html: html }} />
      </div>
    </div>
  );
}
