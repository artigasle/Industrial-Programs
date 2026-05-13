# Safety Program Builder

A wizard-driven, browser-based generator for written safety programs aligned to **29 CFR** and **DAFMAN 91-203**.

Four programs are included:

| Program | Standard |
|---|---|
| Confined Space Program | 29 CFR 1910.146 / DAFMAN 91-203 Ch 23 |
| Master Entry Plan (per-space) | 29 CFR 1910.146 / DAFMAN 91-203 Ch 23 |
| Hazardous Energy Control (LOTO) | 29 CFR 1910.147 / DAFMAN 91-203 Ch 21 |
| Fall Protection Program | 29 CFR 1910 Subpart D, 1926 Subpart M / DAFMAN 91-203 Ch 13 |

Each builder produces a live HTML preview plus a downloadable Microsoft Word `.docx` file. All work happens client-side. No data leaves the browser.

---

## Quick start (GitHub Pages)

1. Create a new repository and push these files to the **`main`** branch.
2. In **Settings → Pages**, set:
   - **Source:** Deploy from a branch
   - **Branch:** `main`, folder `/` (root)
3. Wait a minute and visit `https://<your-username>.github.io/<repo-name>/`.

No build step is required. The site is plain HTML/CSS/JS using an ES-module import for the `docx` library.

The empty `.nojekyll` file prevents GitHub Pages from filtering files through Jekyll, which would otherwise strip files/folders beginning with an underscore.

## Quick start (local)

The app must be served over HTTP for ES-module imports to resolve:

```bash
cd safety-program-builder
python3 -m http.server 8080
# then open http://localhost:8080/
```

Opening `index.html` directly via `file://` will fail in most browsers because of ES-module CORS rules.

---

## File layout

```
safety-program-builder/
├── index.html               Landing page with program cards
├── about.html               About / disclaimer page
├── css/
│   └── styles.css           Navy + gold theme; wizard + preview layout
├── js/
│   ├── wizard.js            Generic step engine, field renderer, persistence
│   ├── docx-builder.js      Shared docx helpers (loads docx@8.5.0 from CDN)
│   └── programs/
│       ├── confined-space.js
│       ├── master-entry-plan.js
│       ├── hazardous-energy.js
│       └── fall-protection.js
├── programs/
│   ├── confined-space.html
│   ├── master-entry-plan.html
│   ├── hazardous-energy.html
│   └── fall-protection.html
└── .nojekyll
```

---

## How it works

Each program module exports four things consumed by the wizard engine:

| Export | Purpose |
|---|---|
| `schema` | Step/field definitions: title, hint, citation, list of fields |
| `renderPreview(state)` | Returns the HTML string shown in the live preview pane |
| `buildDocx(state)` | Async function returning a `Blob` to download |
| `downloadFilename(state)` | Returns the `.docx` filename |

The shared `WizardEngine` in `js/wizard.js` handles step navigation, field rendering (text / textarea / select / checkbox-group / repeater), state persistence (`localStorage`), and dispatch to the preview and download functions.

The shared `docx-builder.js` wraps the `docx` library with helpers tuned for safety documents: navy-blue headings, US Letter sizing, Arial 11pt body, citation blocks, dual-width tables, bullet lists, signature blocks, and a standardized header/footer.

### Supported field types

| Type | Notes |
|---|---|
| `text`, `date`, `email`, `tel`, `number` | Standard inputs |
| `textarea` | Multi-line; defaults are usable regulatory language |
| `select` | Dropdown; options as `string[]` or `{ value, label }[]` |
| `checkbox-group` | Multi-select; stored as an array of selected values |
| `repeater` | Nested array of sub-fields. Used for confined-space inventories, equipment-specific LOTO procedures, fall hazard locations |

---

## Adding a new program

1. Create `js/programs/your-program.js`. Export `schema`, `renderPreview`, `buildDocx`, `downloadFilename`. The Hazardous Energy module is the most full-featured example (parent program plus a repeating equipment section).
2. Create `programs/your-program.html` by copying any existing program HTML page. Update the title, tagline, module import path, and `storageKey`.
3. Add a card to `index.html`.

That's it &mdash; no build, no bundler.

---

## Known limitations

- **CDN dependency.** `docx-builder.js` imports the `docx` library from `cdn.jsdelivr.net`. Offline use requires self-hosting the library. If `jsdelivr` is blocked in your network, swap the import URL to `esm.sh/docx@8.5.0`.
- **Browser support.** Modern Chrome, Firefox, Edge, Safari. Internet Explorer is not supported.
- **No collaboration.** State is per-browser via `localStorage`. Two people editing the same browser session at the same time would conflict.

---

## Disclaimer

These templates are starting points and not legal advice. Verify every paragraph citation against the currently published version of the cited regulation before issuing any program. Site-specific hazards must be assessed by a qualified person. The author and contributors disclaim liability for downstream use.
