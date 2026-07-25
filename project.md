# Succession Planning — PPT/PDF Export

## Quick Start

```bash
# Convert TS → JS (after editing .ts files)
node ts-to-js-converter/convert.js
```

## Architecture

```
src/lib/
  types.ts           — Shared types (Session, Position, Nominee, TIERS)
  export-utils.ts    — Barrel/dispatcher (TS)
  export-utils-columns.ts  — 1×4 columns layout (TS)
  export-utils-2x2.ts      — 2×2 grid layout (TS)
  export-utils-1x2.ts      — 1×2 side-by-side (TS)
  export-utils-2x1.ts      — 2×1 tier rows (TS)
  export-js/
    index.js          — Barrel/dispatcher (JS)
    1x4-columns.js    — Columns (JS)
    2x2-grid.js       — 2×2 grid (JS)
    1x2-side-by-side.js — 1×2 (JS)
    2x1-tier-rows.js  — 2×1 (JS)

ts-to-js-converter/
  convert.js          — Auto-converts TS → JS
```

## Layouts

| Layout | Code | Positions/slide | Pagination |
|--------|------|----------------|------------|
| Columns | `"columns"` | 4 | Flat 5 nominees/page |
| 2×2 Grid | `"2x2"` | 4 (grid) | Per-tier height |
| 1×2 Side | `"1x2"` | 2 | Per-tier height |
| 2×1 Tier | `"2x1"` | 2 (stacked) | Flat 5 nominees/page |

## Workflow

1. Edit the `.ts` sources in `src/lib/`
2. Run `node ts-to-js-converter/convert.js`
3. JS files regenerate automatically in `src/lib/export-js/`

## Usage

```js
import { exportToPPTX, exportToPDF } from "./src/lib/export-js/index.js";
await exportToPPTX(data, "2x2");
await exportToPDF(data, "columns");
```

## Rules

- All positions appear on every page (even if empty)
- All skills shown — no truncation
- No `+N more` caps
- Pagination keeps tier boundaries clean (no orphans)
