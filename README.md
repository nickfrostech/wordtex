<p align="center">
  <img src="./public/assets/icon-80.png" alt="WordTeX Logo" width="72" height="72" />
</p>

<h1 align="center">WordTeX</h1>

<p align="center">
  <strong>LaTeX Equation Suite for Microsoft Word</strong><br />
  Paste mixed text with LaTeX, batch-convert raw LaTeX into native editable Word equations (OMML), auto-number by chapter, and build a clickable Table of Equations with live page numbers.
</p>

---

## Install in Microsoft Word

### Option 1: Microsoft AppSource *(Recommended)*
> **Live Store Link:** *(AppSource review pending — live web app hosted at [wordtex.bensonnicholas206.workers.dev](https://wordtex.bensonnicholas206.workers.dev/))*

1. Open **Microsoft Word** (Windows, macOS, or Word on the Web).
2. Go to **Home → Add-ins** (or **Insert → Get Add-ins**).
3. Search for **WordTeX** and click **Add**.
4. Click the **WordTeX** button on the **Home** tab to open the task pane.

### Option 2: Direct Production Manifest *(Available Now)*
Download [`manifest.prod.xml`](./manifest.prod.xml) (points to the live hosted add-in, no local dev server required) and sideload it in Word Desktop or Word on the Web.

> **Privacy Policy:** [wordtex.bensonnicholas206.workers.dev/privacy.html](https://wordtex.bensonnicholas206.workers.dev/privacy.html)

---

## Why WordTeX?

- Microsoft Word only converts **one equation at a time** manually (`Alt + =`).
- Pasting AI-generated math (ChatGPT, Claude, Gemini) or Markdown drafts into Word leaves dozens of raw `$...$`, `$$...$$`, `\(...\)`, `\[...\]`, and `\begin{equation}` blocks.
- WordTeX outputs **true native Word Equations (`<m:oMath>` / `<m:oMathPara>`)**—100% editable in Word's built-in Equation Editor, crisp in PDF exports, and readable by anyone without needing the add-in installed.
- **100% client-side:** All conversion runs locally inside Microsoft Word. Your documents never leave your device.

---

## Features

- **Paste Tab (Text + LaTeX → Word):** Paste an entire AI or Markdown response, preview every detected formula live, fix or uncheck any match, and insert formatted text + native Word equations directly at the cursor (`Ctrl+Enter`).
- **Selection & Whole Document Scan:** Detects inline `$...$` / `\(...\)`, display `$$...$$` / `\[...\]`, and LaTeX environments (`equation`, `align`, `gather`, `multline`, etc.) across the document body, headers, footers, and (on Microsoft 365) footnotes & endnotes.
- **Smart Currency & Formula Guards:** Automatically ignores prices (`$50`, `$10 to $20`), spreadsheet references (`=SUM($A$1:$A$10)`), and stray `$$` delimiters, while normalizing Word AutoCorrect quotes/dashes and Shift+Enter line breaks.
- **Interactive Preview, Filters & Quick-Fix:** Filter matches by `All`, `Errors`, `Display`, `Inline`, `Code`, or `Notes/H&F`; click **Go to** to jump straight to any equation in Word; edit broken LaTeX inline with live preview.
- **Chapter Auto-Numbering:** Supports explicit `\tag{...}` / `#(...)` tags plus sequential or `Heading 1` chapter numbering (`(1.1)`, `(2.1)`, …) using Word's native `<m:eqArr>` math layout.
- **Existing Equations & Table of Equations:** Scan existing native Word equations, selectively number or renumber them, preview the table, and insert a clickable **Table of Equations** displaying real native Word equations with auto-updating page numbers (`Ctrl+A` → `F9`).
- **Native Word Fluent UI:** Automatically matches Word's **Light / Colorful**, **Dark Gray**, and **Black** themes with full keyboard navigation and a built-in Activity Log.

---

## Local Development

```powershell
pnpm install
pnpm certs   # installs trusted local HTTPS dev cert for Word WebView2
pnpm dev     # starts https://localhost:3000
pnpm test    # runs unit & regression tests
pnpm build   # typechecks and builds dist/
```

### Sideloading for Development
- **Word Desktop (Windows):** Share the project folder, add its network path under **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs** (check **Show in Menu**), restart Word, then go to **Insert → My Add-ins → SHARED FOLDER → WordTeX**.
- **Word on the Web:** Open a document → **Insert → Add-ins → My Add-ins → Upload My Add-in** → select `manifest.xml`.

### Optional: Feedback Form Endpoint
Copy `.env.example` to `.env.local` and set `VITE_FEEDBACK_URL` to your deployed Google Apps Script Web App URL (see `scripts/feedback-apps-script.gs`).

---

## Author & Feedback

Built by **Nicholas Benson (Nick Frost)** — [@nickfrostech](https://github.com/nickfrostech) · [nb.nicholasbenson@gmail.com](mailto:nb.nicholasbenson@gmail.com)

Found a bug or broken LaTeX case? Open an issue or use the **Feedback** link inside the WordTeX task pane.
