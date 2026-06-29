# OmniBrain · IAM Console

A Zero Trust IAM control console — federated SSO (OIDC/SAML), JML lifecycle, PAM
checkout, IGA governance, a policy engine with a permission matrix, an access
graph, a RAG "brain" chat, bulk import (CSV/XLSX), and a unified cockpit.

## Run locally

Requires **Node.js 18+**.

```bash
npm install
npm run dev
```

Then open the URL Vite prints (default http://localhost:5173).

### Other commands
```bash
npm run build     # production build → dist/
npm run preview   # serve the production build locally
```

## Stack
- React 18 + Vite
- Tailwind CSS 3 (utilities; a small safelist in `tailwind.config.js` covers
  class names the app builds at runtime)
- recharts (charts), lucide-react (icons), papaparse (CSV/delimited), SheetJS/xlsx

## Notes / known local behavior
- **Brain chat:** unknown questions try a hosted model endpoint that only works
  inside Anthropic's artifact sandbox. Locally that call fails and the app falls
  back to its built-in knowledge base — known prompts answer fully, others return
  the default summary. To wire a real model locally, replace `callBrainLive()` in
  `src/OmniBrainConsole.jsx` with a call to your own backend/proxy (never put a
  provider API key in client-side code).
- **State is in-memory.** Imports, onboarded identities, policy edits, and audit
  logs reset on refresh (no persistence layer).
- **`.sav` files** (SPSS) are intentionally not parsed — export to CSV first.

## Project layout
```
omnibrain-console/
├─ index.html
├─ package.json
├─ vite.config.js
├─ postcss.config.js
├─ tailwind.config.js
└─ src/
   ├─ main.jsx              # React entry
   ├─ index.css             # Tailwind directives
   └─ OmniBrainConsole.jsx  # the entire app (single component)
```
