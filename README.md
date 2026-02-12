# PPTX TypeScript Factory (core) + React adapter

Modern rewrite bez jQuery.

## Co je uvnitř

- `packages/pptx-core`  
  Čistý TypeScript core (framework-agnostic), použitelný i mimo React.
  - parser `.pptx` (OPC ZIP + PresentationML)
  - factory pattern (`createPptxEngine`)
  - HTML/canvas renderer
  - browser adapter (`createBrowserPptxEngine`)

- `packages/pptx-react`  
  Tenký React wrapper nad core:
  - `usePptxDocument`
  - `PptxViewer`

## Hlavní cíl architektury

- žádné jQuery
- **core logika v čistém TS**
- React je pouze adapter/UI vrstva

## Rychlý start (workspace)

```bash
npm install
npm run build
```

## Použití core mimo React

```ts
import { createBrowserPptxEngine } from "@pptx-factory/core";

const engine = createBrowserPptxEngine();
const model = await engine.parse(arrayBuffer);
const html = engine.renderSlideToHtml(model.slides[0]);
```

## Použití v React

```tsx
import { PptxViewer } from "@pptx-factory/react";

<PptxViewer file={file} />
```

## Poznámky

Parser řeší běžné text/image případy (MVP).  
Pokročilé PowerPoint features (charts/smartart/animace) jsou záměrně mimo scope tohoto skeletonu.
