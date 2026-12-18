import type { AutoNumberOptions } from "../latex/numbering";
import {
	escapeXml,
	makeEquationBookmarkName,
	wrapBodyInFlatOpcPackage,
} from "../latex/omml";
import { resolveDocumentChapters } from "./scan";

export interface ExistingEquation {
	id: string;
	paraIndex: number;
	chapter?: string;
	currentTag?: string;
	bookmarkName?: string;
	previewText: string;
	/** Clean inner OMML (without outer <m:oMath>, <m:eqArr>, or #(tag)) for Table of Equations */
	innerOmml?: string;
}

export interface NumberExistingItem {
	equation: ExistingEquation;
	newTag: string;
	bookmarkName: string;
}

export interface NumberExistingResult {
	updated: number;
	failed: Array<{ paraIndex: number; error: string }>;
	entries: Array<{
		paraIndex: number;
		chapter?: string;
		oldTag?: string;
		newTag: string;
		bookmarkName: string;
		changed: boolean;
	}>;
}

let nextEqBookmarkId = Math.floor(Math.random() * 700_000) + 800_000;

/**
 * Matches a Word native equation tag `#(tag)` inside OMML, handling both:
 *  - standalone `<m:r>...<m:t>#</m:t></m:r><m:d>...<m:e>TAG</m:e></m:d>`
 *  - merged runs where Word combined preceding text with `#`, e.g. `<m:t>d#</m:t>`
 *  - Word's expanded `<w:rPr>` inside `<m:r>` and `<m:dPr>` inside `<m:d>`
 */
const EXISTING_TAG_RE =
	/(<m:r\b[^>]*>(?:(?!<\/m:r>)[\s\S])*?<m:t(?:\s[^>]*)?>)([^<]*?)(#<\/m:t><\/m:r>\s*<m:d\b[^>]*>(?:<m:dPr>[\s\S]*?<\/m:dPr>)?\s*<m:e\b[^>]*>)([\s\S]*?)(<\/m:e>\s*<\/m:d>)/;

const BOOKMARK_RE = /<w:bookmarkStart\s+[^>]*w:name="(wordtex_eq_[^"]+)"/;

/**
 * Remove trailing `#(tag)` from OMML while preserving any text that Word merged
 * into the same `<m:t>` right before `#` (e.g. `<m:t>d#</m:t>` -> `<m:t>d</m:t>`).
 */
function stripExistingTagFromOmml(xml: string): string {
	let out = xml;
	let safety = 0;
	while (EXISTING_TAG_RE.test(out) && safety < 5) {
		out = out.replace(
			EXISTING_TAG_RE,
			(_full, openRun: string, beforeHash: string) =>
				beforeHash ? `${openRun}${beforeHash}</m:t></m:r>` : "",
		);
		safety += 1;
	}
	return out;
}

/**
 * Extract clean inner OMML from a paragraph's `<m:oMathPara>` (unwrapping
 * `<m:eqArr>` and removing any trailing `#(tag)` run) so it can be embedded
 * as a real inline `<m:oMath>` inside the Table of Equations.
 */
function extractCleanInnerOmml(ooxml: string): string | undefined {
	const mathMatch = /<m:oMath\b[^>]*>([\s\S]*?)<\/m:oMath>/.exec(ooxml);
	if (!mathMatch) return undefined;

	let inner = mathMatch[1];

	if (EXISTING_TAG_RE.test(inner)) {
		const eqArrMatch =
			/<m:eqArr\b[^>]*>(?:<m:eqArrPr>[\s\S]*?<\/m:eqArrPr>)?\s*<m:e\b[^>]*>([\s\S]*)<\/m:e>\s*<\/m:eqArr>/.exec(
				inner,
			);
		if (eqArrMatch) {
			inner = eqArrMatch[1];
		}
		inner = stripExistingTagFromOmml(inner);
	}

	return inner.trim() || undefined;
}

function extractExistingTag(ooxml: string): string | undefined {
	const m = EXISTING_TAG_RE.exec(ooxml);
	if (!m) return undefined;
	const text = m[4]
		.replace(/<[^>]+>/g, "")
		.replace(/&amp;/g, "&")
		.replace(/&lt;/g, "<")
		.replace(/&gt;/g, ">")
		.trim();
	return text || undefined;
}

function extractMathPreviewText(ooxml: string): string {
	const mathParaMatch = /<m:oMathPara[\s\S]*?<\/m:oMathPara>/.exec(ooxml);
	if (!mathParaMatch) return "Equation";

	const withoutTag = stripExistingTagFromOmml(mathParaMatch[0]);
	const parts: string[] = [];
	const tRe = /<m:t(?:\s[^>]*)?>([\s\S]*?)<\/m:t>/g;
	let m: RegExpExecArray | null;
	while ((m = tRe.exec(withoutTag)) !== null) {
		const decoded = m[1]
			.replace(/&#x200B;/gi, "")
			.replace(/&amp;/g, "&")
			.replace(/&lt;/g, "<")
			.replace(/&gt;/g, ">")
			.replace(/&quot;/g, '"')
			.replace(/&apos;/g, "'");
		if (decoded) parts.push(decoded);
	}
	const joined = parts.join("").replace(/\s+/g, " ").trim();
	return joined.length > 72 ? `${joined.slice(0, 72)}…` : joined || "Equation";
}

function ensureBookmarkAroundMathPara(
	ooxml: string,
	bookmarkName: string,
): { ooxml: string; added: boolean } {
	if (BOOKMARK_RE.test(ooxml)) {
		return { ooxml, added: false };
	}
	const mathParaRe = /(<m:oMathPara[\s\S]*?<\/m:oMathPara>)/;
	const m = mathParaRe.exec(ooxml);
	if (!m) return { ooxml, added: false };

	const id = nextEqBookmarkId++;
	const bm = escapeXml(bookmarkName);
	const wrapped =
		`<w:bookmarkStart w:id="${id}" w:name="${bm}"/>` +
		m[1] +
		`<w:bookmarkEnd w:id="${id}"/>`;
	return {
		ooxml:
			ooxml.slice(0, m.index) +
			wrapped +
			ooxml.slice(m.index + m[0].length),
		added: true,
	};
}

function applyNumberAndBookmarkToOoxml(
	ooxml: string,
	newTag: string,
	bookmarkName: string,
): { updatedOoxml: string; oldTag?: string; changed: boolean } | null {
	if (!ooxml.includes("<m:oMathPara")) return null;
	const escapedTag = escapeXml(newTag);

	let working = ooxml;
	let oldTag: string | undefined;
	let tagChanged = false;

	const existingMatch = EXISTING_TAG_RE.exec(working);
	if (existingMatch) {
		oldTag = existingMatch[4]
			.replace(/<[^>]+>/g, "")
			.replace(/&amp;/g, "&")
			.replace(/&lt;/g, "<")
			.replace(/&gt;/g, ">")
			.trim();
		if (oldTag !== newTag) {
			const replacement = `${existingMatch[1]}${existingMatch[2]}${existingMatch[3]}<m:r><m:t>${escapedTag}</m:t></m:r>${existingMatch[5]}`;
			working =
				working.slice(0, existingMatch.index) +
				replacement +
				working.slice(existingMatch.index + existingMatch[0].length);
			tagChanged = true;
		}
	} else {
		const unnumberedRe =
			/(<m:oMathPara(?:\s[^>]*)?>[\s\S]*?<m:oMath(?:\s[^>]*)?>)([\s\S]*?)(<\/m:oMath>[\s\S]*?<\/m:oMathPara>)/;
		const unnumberedMatch = unnumberedRe.exec(working);
		if (!unnumberedMatch) return null;

		const wrapped =
			`${unnumberedMatch[1]}` +
			`<m:eqArr><m:eqArrPr><m:maxDist m:val="1"/></m:eqArrPr><m:e>` +
			`${unnumberedMatch[2]}` +
			`<m:r><m:t>#</m:t></m:r><m:d><m:e><m:r><m:t>${escapedTag}</m:t></m:r></m:e></m:d>` +
			`</m:e></m:eqArr>` +
			`${unnumberedMatch[3]}`;

		working =
			working.slice(0, unnumberedMatch.index) +
			wrapped +
			working.slice(unnumberedMatch.index + unnumberedMatch[0].length);
		tagChanged = true;
	}

	const bmRes = ensureBookmarkAroundMathPara(working, bookmarkName);
	return {
		updatedOoxml: bmRes.ooxml,
		oldTag,
		changed: tagChanged || bmRes.added,
	};
}

/**
 * Scan all existing native Word display equations (`<m:oMathPara>`) in the
 * document body so the user can selectively number/renumber them or build a
 * clickable Table of Equations.
 */
export async function scanExistingEquationsInWord(): Promise<
	ExistingEquation[]
> {
	const found: ExistingEquation[] = [];

	await Word.run(async (context) => {
		const paragraphs = context.document.body.paragraphs;
		paragraphs.load(
			"items/text,items/style,items/styleBuiltIn,items/isListItem",
		);
		await context.sync();

		let paraChapters: Array<string | undefined> = [];
		try {
			const resolved = await resolveDocumentChapters(context, paragraphs);
			paraChapters = resolved.paraChapters;
		} catch {
			paraChapters = [];
		}

		const BATCH_SIZE = 40;
		const items = paragraphs.items;
		for (let start = 0; start < items.length; start += BATCH_SIZE) {
			const slice = items.slice(start, start + BATCH_SIZE);
			const ooxmlResults = slice.map((p) => p.getOoxml());
			await context.sync();

			for (let j = 0; j < slice.length; j++) {
				const paraIndex = start + j;
				const ooxml = ooxmlResults[j].value;
				if (!ooxml.includes("<m:oMathPara")) continue;

				const currentTag = extractExistingTag(ooxml);
				const bmMatch = BOOKMARK_RE.exec(ooxml);

				found.push({
					id: `eq-para-${paraIndex}`,
					paraIndex,
					chapter: paraChapters[paraIndex],
					currentTag,
					bookmarkName: bmMatch?.[1],
					previewText: extractMathPreviewText(ooxml),
					innerOmml: extractCleanInnerOmml(ooxml),
				});
			}
		}
	});

	return found;
}

/**
 * Compute proposed numbers for selected existing equations based on AutoNumberOptions.
 */
export function resolveExistingEquationTags(
	equations: ExistingEquation[],
	selectedFlags: boolean[],
	options: AutoNumberOptions,
): Array<string | undefined> {
	const prefix = options.prefix ?? "";
	const startNum = options.startNumber ?? 1;
	const counters = new Map<string, number>();

	return equations.map((eq, idx) => {
		if (!selectedFlags[idx]) return undefined;
		if (eq.currentTag && !options.overrideExisting) {
			return eq.currentTag;
		}
		const chapter = options.byChapter ? eq.chapter : undefined;
		const bucketKey = chapter ?? "__default__";
		const nextCount = counters.get(bucketKey) ?? startNum;
		counters.set(bucketKey, nextCount + 1);
		return chapter
			? `${prefix}${chapter}.${nextCount}`
			: `${prefix}${nextCount}`;
	});
}

/**
 * Scroll Word to an existing native equation paragraph and highlight it.
 */
export async function selectExistingEquationInWord(
	paraIndex: number,
): Promise<boolean> {
	return Word.run(async (context) => {
		const paragraphs = context.document.body.paragraphs;
		paragraphs.load("items");
		await context.sync();
		const para = paragraphs.items[paraIndex];
		if (!para) return false;
		para.select(Word.SelectionMode.select);
		await context.sync();
		return true;
	});
}

/**
 * Apply numbers (and bookmarks) to the selected existing native Word display equations.
 * Updates each modified paragraph individually so one problematic paragraph never
 * exceeds Word's sync payload limit or aborts the rest of the batch.
 */
export async function applyNumbersToExistingEquations(
	items: NumberExistingItem[],
): Promise<NumberExistingResult> {
	const result: NumberExistingResult = { updated: 0, failed: [], entries: [] };
	if (items.length === 0) return result;

	await Word.run(async (context) => {
		const paragraphs = context.document.body.paragraphs;
		paragraphs.load("items");
		await context.sync();

		for (const item of items) {
			const para = paragraphs.items[item.equation.paraIndex];
			if (!para) continue;

			try {
				const ooxmlRes = para.getOoxml();
				await context.sync();

				const rewritten = applyNumberAndBookmarkToOoxml(
					ooxmlRes.value,
					item.newTag,
					item.bookmarkName,
				);
				if (!rewritten) continue;

				result.entries.push({
					paraIndex: item.equation.paraIndex,
					chapter: item.equation.chapter,
					oldTag: rewritten.oldTag,
					newTag: item.newTag,
					bookmarkName: item.bookmarkName,
					changed: rewritten.changed,
				});

				if (rewritten.changed) {
					para.insertOoxml(
						rewritten.updatedOoxml,
						Word.InsertLocation.replace,
					);
					await context.sync();
					result.updated += 1;
				}
			} catch (err) {
				result.failed.push({
					paraIndex: item.equation.paraIndex,
					error: err instanceof Error ? err.message : String(err),
				});
			}
		}
	});

	return result;
}

/**
 * Insert a native Word Table of Equations at the current cursor position.
 * Ensures every listed equation has a bookmark in the document, then generates
 * a clean 3-column table (`Eq.`, `Equation`, `Page`) where:
 *  - Clicking any row (`Ctrl+Click`) jumps directly to the equation via `<w:hyperlink w:anchor="...">`
 *  - The Page column uses a live Word `PAGEREF` field that auto-updates when pages shift
 */
export async function insertTableOfEquationsAtCursor(
	equations: ExistingEquation[],
): Promise<number> {
	if (equations.length === 0) return 0;

	return Word.run(async (context) => {
		const paragraphs = context.document.body.paragraphs;
		paragraphs.load("items");
		await context.sync();

		// Ensure each equation has a bookmark in the document
		const resolvedRows: Array<{
			label: string;
			preview: string;
			innerOmml?: string;
			bookmark: string;
		}> = [];

		const needBookmark: Array<{
			para: Word.Paragraph;
			bookmark: string;
		}> = [];

		equations.forEach((eq, idx) => {
			const label = eq.currentTag ? `(${eq.currentTag})` : `Eq. ${idx + 1}`;
			const bookmark =
				eq.bookmarkName ??
				makeEquationBookmarkName(eq.currentTag ?? String(idx + 1), eq.paraIndex);
			resolvedRows.push({
				label,
				preview: eq.previewText,
				innerOmml: eq.innerOmml,
				bookmark,
			});
			if (!eq.bookmarkName && paragraphs.items[eq.paraIndex]) {
				needBookmark.push({
					para: paragraphs.items[eq.paraIndex],
					bookmark,
				});
			}
		});

		if (needBookmark.length > 0) {
			const ooxmls = needBookmark.map((nb) => nb.para.getOoxml());
			await context.sync();
			let dirty = false;
			needBookmark.forEach((nb, idx) => {
				const res = ensureBookmarkAroundMathPara(
					ooxmls[idx].value,
					nb.bookmark,
				);
				if (res.added) {
					nb.para.insertOoxml(res.ooxml, Word.InsertLocation.replace);
					dirty = true;
				}
			});
			if (dirty) {
				await context.sync();
			}
		}

		// Build native Word OOXML Table with HYPERLINK + live PAGEREF fields
		const cellBorders =
			`<w:tcBorders>` +
			`<w:top w:val="single" w:sz="4" w:space="0" w:color="D1D1D1"/>` +
			`<w:bottom w:val="single" w:sz="4" w:space="0" w:color="D1D1D1"/>` +
			`<w:left w:val="none"/><w:right w:val="none"/>` +
			`</w:tcBorders>`;

		const headerCell = (
			text: string,
			widthPct: number,
			align: "left" | "center" | "right" = "center",
			noWrap = false,
		) =>
			`<w:tc><w:tcPr><w:tcW w:w="${widthPct}" w:type="pct"/>${noWrap ? "<w:noWrap/>" : ""}<w:shd w:val="clear" w:color="auto" w:fill="F3F2F1"/>${cellBorders}</w:tcPr>` +
			`<w:p><w:pPr><w:jc w:val="${align}"/></w:pPr>` +
			`<w:r><w:rPr><w:b/></w:rPr><w:t>${escapeXml(text)}</w:t></w:r></w:p></w:tc>`;

		const headerRow =
			`<w:tr><w:trPr><w:tblHeader/></w:trPr>` +
			headerCell("Eq.", 700, "center", true) +
			headerCell("Equation", 3700, "center", false) +
			headerCell("Page", 600, "right", true) +
			`</w:tr>`;

		const bodyRows = resolvedRows
			.map((row) => {
				const bm = escapeXml(row.bookmark);
				const linkStyle = `<w:rPr><w:color w:val="185ABD"/><w:u w:val="single"/></w:rPr>`;

				const colNum =
					`<w:tc><w:tcPr><w:tcW w:w="700" w:type="pct"/><w:noWrap/>${cellBorders}</w:tcPr>` +
					`<w:p><w:pPr><w:jc w:val="center"/></w:pPr>` +
					`<w:hyperlink w:anchor="${bm}"><w:r>${linkStyle}<w:t>${escapeXml(row.label)}</w:t></w:r></w:hyperlink>` +
					`</w:p></w:tc>`;

				const colEq = row.innerOmml
					? `<w:tc><w:tcPr><w:tcW w:w="3700" w:type="pct"/>${cellBorders}</w:tcPr><w:p><m:oMath>${row.innerOmml}</m:oMath></w:p></w:tc>`
					: `<w:tc><w:tcPr><w:tcW w:w="3700" w:type="pct"/>${cellBorders}</w:tcPr><w:p>` +
						`<w:hyperlink w:anchor="${bm}"><w:r><w:t xml:space="preserve">${escapeXml(row.preview)}</w:t></w:r></w:hyperlink>` +
						`</w:p></w:tc>`;

				const colPage =
					`<w:tc><w:tcPr><w:tcW w:w="600" w:type="pct"/><w:noWrap/>${cellBorders}</w:tcPr>` +
					`<w:p><w:pPr><w:jc w:val="right"/></w:pPr>` +
					`<w:fldSimple w:instr=" PAGEREF ${bm} \\h "><w:r><w:t>?</w:t></w:r></w:fldSimple>` +
					`</w:p></w:tc>`;

				return `<w:tr>${colNum}${colEq}${colPage}</w:tr>`;
			})
			.join("");

		const titlePara =
			`<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>Table of Equations</w:t></w:r></w:p>`;

		const tableXml =
			`<w:tbl>` +
			`<w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="autofit"/><w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
			headerRow +
			bodyRows +
			`</w:tbl>` +
			`<w:p><w:r><w:rPr><w:i/><w:color w:val="605E5C"/><w:sz w:val="18"/></w:rPr><w:t>Tip: Press Ctrl+A then F9 in Word to refresh page numbers. Ctrl+Click any equation number to jump to it.</w:t></w:r></w:p>`;

		const ooxml = wrapBodyInFlatOpcPackage(titlePara + tableXml);
		const selection = context.document.getSelection();
		selection.insertOoxml(ooxml, Word.InsertLocation.replace);
		await context.sync();

		return resolvedRows.length;
	});
}
