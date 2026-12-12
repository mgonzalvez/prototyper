# Martin's Card Prototyper — Agent Instructions

## Architecture

Static browser app with no package manager or build step:

- `index.html` — shell, editor markup, CDN imports, dialogs, and tutorial layer.
- `app.js` — browser state, rendering, placement/transforms, inspector, assets, persistence, tutorial, and exports.
- `editor-core.js` — pure templates, migration, geometry, snapping helpers, and history shared by browser code and Node tests.
- `styles.css` — shared PnP-tools visual system and editor/canvas styles.
- `icon-manifest.js` — generated 327-entry Fractal Symbols metadata file.
- `scripts/build-icon-manifest.mjs` — regenerates the icon manifest from the bundled asset folders.
- `tests/editor-core.test.js` — dependency-free Node checks.

Runtime dependencies and Google Fonts load from CDNs. Local browser use normally needs network access for those resources.

## Design standard (adopted 2026-12-11)

- Prototyper adopts the Gonzhome PnP Design Standard (portfolio root
  `DESIGN-STANDARD.md`; reference implementation `card_extractor/`). The
  stylesheet was minified and ran an older token generation (`--text`/`--border`,
  `--accent2` violet, `#1769ff` accent, translucent panel blur, hover-lift,
  weight 800); it is now a readable one-declaration-per-line file carrying the
  canonical denim-blue token block verbatim (light + dark, no site additions).
- **Prettifying the minified CSS was verified pixel-identical** before any
  visual change (headless screenshot diff = 0); keep that habit when touching
  the stylesheet.
- De-glass: editor panels (tool-rail, drawer, workspace, inspector) are
  opaque; blur survives only on the sticky app header (family-allowed).
  The decorative body gradient grid is removed; body background is flat
  `--bg`. Dialog `::backdrop` blur removed.
- The canvas viewport is the functional editing stage: `--stage` background
  with the standard 24px `--stage-grid`. Selection chrome (selection box,
  handles, rotate stem, placement ghost, safe-area dash, contenteditable
  outline, icon badge fallback) uses `--accent` instead of hardcoded
  `#1769ff`, so it themes correctly in dark mode.
- No hover-lift (primary button, component cards, template tiles); gradients
  flattened to `--accent-solid` (primary button, component preview, category
  chip active) or flat content colors (brand mark → `--accent-soft`,
  template-art mockups → flat `#e9eefb`/`#2c4470`/`#f5ead2` — card-paper
  mockup colors, intentionally hardcoded like the white card stage).
- Typography: system `--font` stack for chrome; **Google Fonts (Manrope +
  Cormorant Garamond) stay — they are card-content fonts used by the font
  picker and exported card typography, not chrome** (comment in `index.html`
  marks this). Weights 600/700 only; tracking within −0.025em; mono readouts
  on `.zoom-readout`, `.active-card-title span` (dimensions), `.range-val`,
  `.count-pill`, `#element-kind`, and `#tutorial-progress`.
- Eyebrow sweep: the decorative accent kickers above drawer/dialog headings
  were removed from markup (family pattern: plain headings). Functional
  dynamic labels stay and are styled as mono readouts: `#element-kind`
  (selected element type) and `#tutorial-progress` (step counter) — the
  gonzhome `.section-number` exception applies.
- Stale-CSS resilience: the brand-mark SVG carries intrinsic size +
  fill/stroke attributes; the 327 generated asset thumbnails get
  `width`/`height` 52 in `app.js`. Keep both when editing those templates —
  unsized SVGs/imgs render as huge shapes without CSS.
- Accessibility: skip link → `#main-content` (scroll-margin-top), theme-color
  meta synced in the head bootstrap (was only synced on toggle), forced-colors
  fallback, `touch-action: manipulation`, `pointer: coarse` 44px targets for
  dense editor controls (compact buttons, mini-actions, segmented),
  safe-area header/footer insets. `.status` and `#toast-region` already had
  `aria-live`.
- Asset links are versioned (`?v=20261211`): `styles.css` and `app.js` bump
  together when tokens/markup change; `editor-core.js`/`icon-manifest.js`
  are unversioned and unchanged by the adoption.
- Tests: `node --test tests/editor-core.test.js` (6 tests; note the glob
  form `node --test tests/` misbehaves on this Node version — name the file).

## Running and verification

```bash
python3 -m http.server 8080
node --check app.js
node --check editor-core.js
node --test tests/*.test.js
```

Open `http://localhost:8080`. There is no hot reload.

## State model

- `state.cards[]` stores independent card records.
- `state.design` is the working copy of the active card.
- `state.activeCardId` identifies the active record.
- `state.selectedTileId` identifies the selected element.
- `state.history` stores bounded command snapshots for undo/redo.
- `syncActive()` copies the working design back into its card record.
- Mutations should go through `mutate()` so rendering, history, and draft scheduling stay consistent.

The editor uses inches for design geometry. Screen positions are converted through the rendered card width. New typography uses physical `fontSizePt`; legacy pixel font sizes are migrated by `editor-core.js`.

## Interaction invariants

- Add is a click-or-drag placement workflow. Escape cancels placement.
- Single-click selects/moves. Double-click enters text editing. Escape or blur commits text.
- Pointer transforms update the current DOM element during the gesture and commit one history command on pointer-up.
- Resize handles support Shift aspect-ratio locking. Rotation supports free degrees, Shift 15° snapping, and strong cardinal snapping.
- Smart guides use the printable safe border, card center, and nearby visible elements.
- Selection overlays, handles, guides, and safe-area helpers must never appear in PNG/PDF output.
- Background elements fill the card and stay at the back of the layer stack.

## Templates and components

`PrototyperCore.makeTemplate()` defines Ability, Character, Item, and Blank layouts. Components are Background, Title, Rules, Flavor, Artwork, and Icon/value. Keep new defaults attractive at the physical card scale and prefer contextual presets over exposing every setting immediately.

## Assets and licensing

Fractal Symbols are bundled under `Fractal-Symbols-Complete-Pack/` with selected legacy-only assets under `FractalSymbols Icons Set/`. Regenerate `icon-manifest.js` with:

```bash
node scripts/build-icon-manifest.mjs
```

Selected SVGs are embedded as data URLs and carry `sourceAsset` metadata. Fractal Symbols are CC BY 4.0. Keep the in-app license dialog, suggested attribution, footer attribution for relevant PDF sheets, and source links intact.

Uploaded images remain PNG/JPG only, max 2.5 MB and 3000 × 3000 pixels.

## Persistence and project compatibility

New JSON is version 3 with the existing multi-card structure. Loaders must continue accepting version-2 multi-card projects and legacy single-design files. Do not serialize undo history.

IndexedDB stores one debounced recoverable draft. JSON Save/Load is still the portable persistence path. Local storage is reserved for theme and tutorial preference keys.

## Export

PNG uses html2canvas on `#card-stage`. PDF uses pdf-lib with US Letter/A4, 3×3, 3×2, and Gutterfold layouts plus corner cut guides. All-card PNG exports one file per card; all-card PDF places each card once. PDF sheets containing Fractal artwork include the required attribution line.

## UI system

Preserve the shared PnP-tools blue/violet palette, translucent surfaces, branded sticky header, Related Sites menu, light/dark theme boot, responsive behavior, focus styles, and reduced-motion support. Increment the `styles.css?v=...` query in `index.html` when deployed CSS changes need cache invalidation.

## Manual checks

Exercise placement, move, resize, rotation, snapping, keyboard nudging, double-click text editing, style presets, library search/category selection, PNG/JPG upload, template creation, card switching, undo/redo, IndexedDB restore/discard, JSON migration/round trip, PNG/PDF export, attribution, theme switching, responsive layouts, and tutorial navigation.

## Registry & provenance rule (portfolio-wide)

Personal project — completely separate from Apple work.

- `.npmrc` pins `registry=https://registry.npmjs.org`. Never let the work machine's default npm mirror end up in `package-lock.json`; GitHub Actions can't reach it and CI fails with `ENOTFOUND`.
- Audit before pushing: `../scripts/check-registry.sh` (add `--fix` to normalize).
- No work credentials, internal hostnames, proprietary assets, or confidential material in this repo.
