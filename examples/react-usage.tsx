import React, { useState } from "react";
import { PptxViewer } from "@pptx-factory/react";

export function DemoPage() {
  const [file, setFile] = useState<File | null>(null);

  return (
    <div style={{ padding: 24 }}>
      <h1>PPTX Viewer demo</h1>
      <input
        type="file"
        accept=".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation"
        onChange={(e) => setFile(e.target.files?.[0] ?? null)}
      />
      <div style={{ marginTop: 16 }}>
        <PptxViewer file={file} scale={0.8} />
      </div>
    </div>
  );
}
