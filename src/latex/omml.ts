import temml from "temml";
import { mml2omml } from "mathml2omml";
import { normalizeTag, type LatexMatch } from "./scanner.ts";

export interface PreviewResult {
	mathml?: string;
	error?: string;
}

const TEMML_ERROR_COLOR = "#b22222";
const UNKNOWN_CMD_RE =
	/<mtext\s+style="color:#b22222;">([^<]+)<\/mtext>/g;

let nextBookmarkId = Math.floor(Math.random() * 700_000) + 100_000;

/**
 * Escape XML special characters for safe insertion into Word OOXML text nodes.
 */
export function escapeXml(value: string): string {
	return value
		.replace(/&/g, "&amp;")
		.replace(/</g, "&lt;")
		.replace(/>/g, "&gt;")
		.replace(/"/g, "&quot;")
		.replace(/'/g, "&apos;");
}

/**
 * Build a valid Word bookmark name for an equation tag (letters, digits, `_`, <= 40 chars).
 */
export function makeEquationBookmarkName(tag: string, suffix?: number): string {
	const safe = tag.replace(/[^A-Za-z0-9]+/g, "_").replace(/^_+|_+$/g, "") || "eq";
	const tail = suffix !== undefined ? `_${suffix}` : "";
	return `wordtex_eq_${safe}${tail}`.slice(0, 40);
}

function unwrapOMath(omml: string): string {
	const trimmed = omml.trim();
	const match = /^<m:oMath(?:\s[^>]*)?>([\s\S]*)<\/m:oMath>$/.exec(trimmed);
	if (!match) {
		throw new Error(
			"Unexpected OMML output: missing outer <m:oMath> wrapper.",
		);
	}
	return match[1];
}

/**
 * Word renders an empty `<m:e/>` inside `<m:nary>` (integrals/sums/products)
 * or `<m:sSub>` / `<m:sSup>` / `<m:sSubSup>` (e.g. `\ce{2H2 + O2 -> 2H2O}`
 * chemical subscripts and prescripts) as a visible dotted placeholder box (`⬚`).
 * Also strips invalid `<m:sty m:val="undefined"/>` emitted by `mathml2omml`.
 */
function fixEmptyOmmlPlaceholders(omml: string): string {
	return omml
		.replace(/<m:sty\s+m:val="undefined"\s*\/>/g, "")
		.replace(
			/<m:e\s*\/>(?=<\/m:nary>|<m:sub\b|<m:sup\b)|<m:e><\/m:e>(?=<\/m:nary>|<m:sub\b|<m:sup\b)/g,
			"<m:e><m:r><m:t>&#x200B;</m:t></m:r></m:e>",
		);
}

function sanitizeOmmlTextNodes(omml: string): string {
	return omml.replace(
		/(<m:t(?:\s[^>]*)?>)([\s\S]*?)(<\/m:t>)/g,
		(_full, open: string, body: string, close: string) => {
			const safe = body
				.replace(
					/&(?!amp;|lt;|gt;|quot;|apos;|#\d+;|#x[0-9a-fA-F]+;)/g,
					"&amp;",
				)
				.replace(/</g, "&lt;")
				.replace(/>/g, "&gt;");
			return `${open}${safe}${close}`;
		},
	);
}

function cleanTemmlError(err: unknown): string {
	const raw = err instanceof Error ? err.message : String(err);
	return raw.replace(/\u0332/g, "").replace(/\s+/g, " ").trim();
}

function findUnknownCommandsInMathML(mathml: string): string[] {
	const found: string[] = [];
	let m: RegExpExecArray | null;
	UNKNOWN_CMD_RE.lastIndex = 0;
	while ((m = UNKNOWN_CMD_RE.exec(mathml)) !== null) {
		const token = m[1].trim();
		if (token && !found.includes(token)) {
			found.push(token);
		}
	}
	return found;
}

/**
 * Wrap `<w:body>` inner XML (one or more `<w:p>` / `<w:tbl>`) in a minimal
 * Word Flat OPC `<pkg:package>` ready for `range.insertOoxml()`.
 */
export function wrapBodyInFlatOpcPackage(bodyInnerXml: string): string {
	return (
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">` +
		`<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">` +
		`<pkg:xmlData>` +
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
		`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
		`</Relationships>` +
		`</pkg:xmlData>` +
		`</pkg:part>` +
		`<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">` +
		`<pkg:xmlData>` +
		`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">` +
		`<w:body>${bodyInnerXml}</w:body>` +
		`</w:document>` +
		`</pkg:xmlData>` +
		`</pkg:part>` +
		`</pkg:package>`
	);
}

/**
 * Render a LaTeX match into browser-displayable MathML for the task pane
 * preview, returning `{ error }` gracefully on syntax typos or unknown commands.
 */
export function renderPreviewMathML(match: LatexMatch): PreviewResult {
	try {
		const mathml = temml.renderToString(match.latex, {
			displayMode: match.displayMode,
			xml: false,
			throwOnError: true,
			strict: true,
			errorColor: TEMML_ERROR_COLOR,
		});
		const unknown = findUnknownCommandsInMathML(mathml);
		if (unknown.length > 0) {
			return {
				error: `Unknown LaTeX command: ${unknown.join(", ")}`,
			};
		}
		return { mathml };
	} catch (err) {
		return {
			error: cleanTemmlError(err),
		};
	}
}

/**
 * Build the inner `<m:oMath>` or `<m:oMathPara>` XML block (optionally wrapped
 * in a Word bookmark for Table of Equations navigation).
 */
export function latexToMathBlockXml(
	match: LatexMatch,
	autoNumberTag?: string,
	options?: { overrideExistingTag?: boolean; bookmarkName?: string },
): { xml: string; isDisplay: boolean; effectiveTag?: string } {
	const rawTag = options?.overrideExistingTag
		? (autoNumberTag ?? match.tag)
		: (match.tag ?? autoNumberTag);
	const effectiveTag = rawTag ? normalizeTag(rawTag) : undefined;
	const isDisplay = match.displayMode || Boolean(effectiveTag);

	const mathml = temml.renderToString(match.latex, {
		displayMode: isDisplay,
		xml: true,
		throwOnError: true,
		strict: true,
		errorColor: TEMML_ERROR_COLOR,
	});

	const unknown = findUnknownCommandsInMathML(mathml);
	if (unknown.length > 0) {
		throw new Error(`Unknown LaTeX command: ${unknown.join(", ")}`);
	}

	const omml = mml2omml(mathml);
	const innerOmml = sanitizeOmmlTextNodes(
		fixEmptyOmmlPlaceholders(unwrapOMath(omml)),
	);

	let mathBlock: string;
	if (effectiveTag) {
		const escapedTag = escapeXml(effectiveTag);
		mathBlock =
			`<m:oMathPara>` +
			`<m:oMath>` +
			`<m:eqArr>` +
			`<m:eqArrPr><m:maxDist m:val="1"/></m:eqArrPr>` +
			`<m:e>` +
			`${innerOmml}` +
			`<m:r><m:t>#</m:t></m:r>` +
			`<m:d><m:e><m:r><m:t>${escapedTag}</m:t></m:r></m:e></m:d>` +
			`</m:e>` +
			`</m:eqArr>` +
			`</m:oMath>` +
			`</m:oMathPara>`;
	} else if (isDisplay) {
		mathBlock = `<m:oMathPara><m:oMath>${innerOmml}</m:oMath></m:oMathPara>`;
	} else {
		mathBlock = `<m:oMath>${innerOmml}</m:oMath>`;
	}

	if (isDisplay && effectiveTag && options?.bookmarkName) {
		const id = nextBookmarkId++;
		const bm = escapeXml(options.bookmarkName);
		mathBlock =
			`<w:bookmarkStart w:id="${id}" w:name="${bm}"/>` +
			mathBlock +
			`<w:bookmarkEnd w:id="${id}"/>`;
	}

	return { xml: mathBlock, isDisplay, effectiveTag };
}

/**
 * Convert a parsed LaTeX match into a full Word Flat OPC OOXML package
 * ready for `range.insertOoxml(ooxml, Word.InsertLocation.replace)`.
 */
export function latexToOoxml(
	match: LatexMatch,
	autoNumberTag?: string,
	options?: { overrideExistingTag?: boolean; bookmarkName?: string },
): string {
	const { xml } = latexToMathBlockXml(match, autoNumberTag, options);
	return wrapBodyInFlatOpcPackage(`<w:p>${xml}</w:p>`);
}

/**
 * Convert mixed plain text + selected LaTeX matches (from the Paste tab) into
 * a single Word Flat OPC OOXML package containing normal text runs, inline
 * `<m:oMath>`, and centered `<m:oMathPara>` display equations.
 */
export function buildRichTextWithEquationsOoxml(
	sourceText: string,
	selectedMatches: Array<{
		match: LatexMatch;
		tag?: string;
		overrideExistingTag?: boolean;
		bookmarkName?: string;
	}>,
): string {
	const normalized = sourceText.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
	const sorted = [...selectedMatches].sort(
		(a, b) => a.match.start - b.match.start,
	);

	const paragraphs: string[] = [];
	let currentRuns: string[] = [];

	const flushParagraph = () => {
		paragraphs.push(`<w:p>${currentRuns.join("")}</w:p>`);
		currentRuns = [];
	};

	const appendPlainText = (chunk: string) => {
		const lines = chunk.split("\n");
		lines.forEach((line, idx) => {
			if (idx > 0) {
				flushParagraph();
			}
			if (line.length > 0) {
				currentRuns.push(
					`<w:r><w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r>`,
				);
			}
		});
	};

	let cursor = 0;
	for (const item of sorted) {
		const { match, tag, overrideExistingTag, bookmarkName } = item;
		if (match.start < cursor) continue;

		if (match.start > cursor) {
			appendPlainText(normalized.slice(cursor, match.start));
		}

		const { xml, isDisplay } = latexToMathBlockXml(match, tag, {
			overrideExistingTag,
			bookmarkName,
		});

		if (isDisplay) {
			if (currentRuns.length > 0) {
				flushParagraph();
			}
			paragraphs.push(`<w:p>${xml}</w:p>`);
		} else {
			currentRuns.push(xml);
		}

		cursor = match.end;
	}

	if (cursor < normalized.length) {
		appendPlainText(normalized.slice(cursor));
	}

	if (currentRuns.length > 0 || paragraphs.length === 0) {
		flushParagraph();
	}

	return wrapBodyInFlatOpcPackage(paragraphs.join(""));
}
