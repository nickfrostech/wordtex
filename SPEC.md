# WordTeX — Technical Specification & Handoff

> **Context:** This document captures all verified technical decisions from initial prototyping in Microsoft Word (via Script Lab) so development can continue directly inside `C:\Code\wordtex`.

---

## 1. Current Scaffold Status (Done)

- **Package manager:** `pnpm` (v12+, `allowBuilds: { esbuild: true }` in `pnpm-workspace.yaml`)
- **Stack:** Vite 6 + TypeScript + `Office.js` + `temml` + `mathml2omml` (100% client-side, zero backend)
- **HTTPS Dev Certs:** Already generated & installed via `office-addin-dev-certs` (`C:\Users\USER\.office-addin-dev-certs`)
- **Build status:** `pnpm build` (`tsc --noEmit && vite build`) passes cleanly
- **Stub files ready for implementation:**
  - `src/converter.ts` — scanner, currency guard, LaTeX → MathML → OMML → OOXML
  - `src/word.ts` — `Office.js` selection & whole-document scan/replace helpers
  - `src/main.ts` — task pane UI & `Office.onReady()` wiring
  - `manifest.xml` — Word ribbon button (`WordTeX` on Home tab) pointing to `https://localhost:3000/index.html`

---

## 2. Verified Conversion Pipeline (Tested Live in Word)

All 3 modes (inline `$...$`, display with `\tag{1}`, and Word-style `#(2)`) were tested and confirmed working natively in Microsoft Word:

```text
Raw LaTeX  ──►  temml.renderToString(latex, { displayMode, xml: true })
           ──►  mml2omml(mathml)
           ──►  unwrap inner <m:oMath>...</m:oMath>
           ──►  wrap in native OMML block + minimal Flat OPC <pkg:package>
           ──►  range.insertOoxml(ooxml, Word.InsertLocation.replace)
```

### Exact Native Word Numbered Equation OMML (Zero Tables, Zero Tab Stops)

Inspected directly from Word via `selection.getOoxml()` after converting `E=mc^2#(1)`:

```xml
<m:oMathPara>
  <m:oMath>
    <m:eqArr>
      <m:eqArrPr>
        <m:maxDist m:val="1"/>
      </m:eqArrPr>
      <m:e>
        <!-- innerOmml goes here -->
        <m:r><m:t>#</m:t></m:r>
        <m:d>
          <m:e><m:r><m:t>1</m:t></m:r></m:e>
        </m:d>
      </m:e>
    </m:eqArr>
  </m:oMath>
</m:oMathPara>
```

- **Inline equation:** `<m:oMath>${innerOmml}</m:oMath>`
- **Display equation (unnumbered):** `<m:oMathPara><m:oMath>${innerOmml}</m:oMath></m:oMathPara>`
- **Display equation (numbered):** `<m:oMathPara><m:oMath><m:eqArr><m:eqArrPr><m:maxDist m:val="1"/></m:eqArrPr><m:e>${innerOmml}<m:r><m:t>#</m:t></m:r><m:d><m:e><m:r><m:t>${cleanTag}</m:t></m:r></m:e></m:d></m:e></m:eqArr></m:oMath></m:oMathPara>`
  - Strip outer `(` `)` from `tag` because `<m:d>` renders the parentheses automatically.
  - XML-escape `cleanTag` before inserting.

---

## 3. Supported Input Formats & Smart Guards

### Delimiters (All 5)
1. Inline `$...$`
2. Display `$$...$$`
3. Inline `\(...\)`
4. Display `\[...\]`
5. LaTeX environments `\begin{equation}...\end{equation}`, `equation*`, `align`, `align*`, `gather`, `gather*`, `multline`

### Smart Currency Guard (for `$ ... $`)
- Ignore currency patterns like `$50`, `$10 to $20`, `$1,200.50`
- Reject leading/trailing spaces immediately inside single `$` delimiters where appropriate
- Allow user review via checkboxes in the preview list before replacing

### Number Tags & Auto-Numbering
- **Explicit tags:** Detect and strip `\tag{...}` (LaTeX) and `#(...)` (Word-style) before passing to `temml`; force display numbered layout.
- **Auto-number toggle (UI):**
  - Checkbox: *"Auto-number display equations"*
  - Optional **Prefix** (e.g. `3.` → `(3.1)`, `(3.2)`, `(3.3)`) and **Start number** (default `1`)
  - Respect explicit tags by default (with optional *"Override existing tags"* toggle)

---

## 4. Planned UI & Workflow (Next to Build)

1. **Scope Toggle:** Selection vs. Whole Document
2. **Scan Button:** Scans Word document/selection without modifying it yet
3. **Interactive Preview List:**
   - Shows each detected match with live rendered preview (Temml MathML), type badge (`Inline` / `Display` / `Numbered`), and checkbox
   - Flags invalid LaTeX snippets individually without failing the batch
4. **Auto-Numbering Controls:** Toggle + Prefix + Start Number
5. **Convert Selected / Convert All:** Replaces checked matches in place via `insertOoxml` (processing safely so earlier replacements don't shift later ranges)
6. **AppSource Note:** Keep branding as `WordTeX`; if submitting to Microsoft AppSource later, adjust the store display name in `manifest.xml` if Microsoft flags leading `"Word"` trademark rules.
