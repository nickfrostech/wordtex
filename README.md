# WordTeX — LaTeX Equation Suite for Microsoft Word (`Office.js` Add-in)

> Paste mixed text with LaTeX, scan and batch-convert raw LaTeX (`$...$`, `$$...$$`, `\(...\)`, `\[...\]`, `\begin{equation|align|gather|multline}`) into **real, native, editable Word Equations (OMML)**, auto-number equations by chapter, and insert a clickable **Table of Equations** with live page numbers.

---

## Core Features

- [x] **Paste Tab (Multi-Text + LaTeX):** Paste an entire AI/Markdown response, preview every detected formula, and insert formatted text + native Word equations directly at the cursor (`Ctrl+Enter`).
- [x] **Selection & Whole Document Scan:** Detects all 5 delimiter styles across the document body, headers, footers, and (on Microsoft 365 / WordApi 1.5+) footnotes & endnotes.
- [x] **Smart Guards & Sanitizer:** Ignores currency (`$50`, `$10 to $20`), Excel formulas (`=SUM($A$1:$A$10)`), and stray cross-paragraph `$$`; normalizes Word Shift+Enter (`\u000b`) and AutoCorrect smart quotes/dashes; strips `\label{...}`, `\nonumber`, and `\notag`.
- [x] **Interactive Preview, Filters & Quick-Fix:** Live Temml MathML previews, filter chips (`All`, `Errors`, `Display`, `Inline`, `Code`, `Notes/H&F`), **Go to** navigation in Word, and in-panel LaTeX Quick-Fix editing.
- [x] **Native Chapter Auto-Numbering:** Supports explicit `\tag{...}` and `#(...)` tags plus sequential or `Heading 1` chapter numbering (`(1.1)`, `(2.1)`, …) using native `<m:eqArr>` layout (zero tables).
- [x] **Existing Equations & Table of Equations:** Scan native Word display equations, selectively number/renumber them, preview the table, and insert a clickable **Table of Equations** with real inline `<m:oMath>` equations and live `PAGEREF` page numbers.
- [x] **Native Word Fluent UI & Theme Sync:** Automatically matches Word's **Light / Colorful**, **Dark Gray**, and **Black** themes, with full keyboard navigation, Activity Log (`Copy All`), and built-in Feedback dialog (Google Apps Script / GitHub).

---

## Project Structure

```text
src/
├── latex/
│   ├── scanner.ts          # Delimiters, guards, \label/\tag/#() extraction, sanitizer
│   ├── omml.ts             # Temml -> mathml2omml -> OMML fixes & Flat OPC packaging
│   ├── numbering.ts        # Sequential & chapter-based numbering
│   └── latex.test.ts       # Unit & regression tests (`pnpm test`)
├── word/
│   ├── scan.ts             # Selection, Document, Chapters, Footnotes, Headers/Footers
│   ├── replace.ts          # Word search (^ escaping, anchors), batch replace, Go to
│   └── equations.ts        # Existing native equations, renumbering, Table of Equations
├── ui/
│   ├── theme.ts            # Office theme sync
│   ├── log.ts              # Activity Log state + Copy All / Clear
│   ├── matchList.ts        # Match cards, filter bar, Quick-Fix editor
│   └── equationsList.ts    # Existing equations list
├── main.ts                 # 4-tab task pane orchestrator
└── feedback.ts             # Dedicated feedback dialog page
```

---

## Local Development

```powershell
pnpm install
pnpm certs   # installs trusted local HTTPS dev cert for Word WebView2
pnpm dev     # starts https://localhost:3000
pnpm test    # runs unit & regression tests
pnpm build   # typechecks and builds dist/
```

Sideload [manifest.xml](./manifest.xml) in Microsoft Word:
- **Word Desktop (Windows):** Share the project folder, add its network path in **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs** (check **Show in Menu**), restart Word, then **Insert → My Add-ins → SHARED FOLDER → WordTeX**.
- **Word on the Web:** **Insert → Add-ins → My Add-ins → Upload My Add-in** → select `manifest.xml`.

### Feedback Form Setup (Optional)
Copy `.env.example` to `.env.local` and set `VITE_FEEDBACK_URL` to your deployed Google Apps Script Web App URL (see [scripts/feedback-apps-script.gs](./scripts/feedback-apps-script.gs)).

## Distribution

- Host the static build (`dist/`) free on **Cloudflare Pages** (unlimited static bandwidth + HTTPS), **GitHub Pages**, or **Vercel**.
- Update the URLs in `manifest.xml` to your live HTTPS host and publish on **Microsoft AppSource** or share `manifest.xml` directly.
