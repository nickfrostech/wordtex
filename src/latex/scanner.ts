export type DelimiterType =
	| "inline-dollar"
	| "display-dollar"
	| "inline-paren"
	| "display-bracket"
	| "environment";

export interface LatexMatch {
	/** Exact raw matched string as it appears in the document */
	raw: string;
	/** Cleaned LaTeX body (delimiters, labels & explicit tag stripped) ready for temml */
	latex: string;
	/** True for display equations ($$...$$, \[...\], \begin{...}, or tagged) */
	displayMode: boolean;
	/** Explicit tag if present (e.g. "1" or "3.2"), without outer parentheses */
	tag?: string;
	/** Start character offset in the scanned text (inclusive) */
	start: number;
	/** End character offset in the scanned text (exclusive) */
	end: number;
	/** Delimiter style that produced this match */
	delimiter: DelimiterType;
	/** Environment name when delimiter === "environment" */
	environment?: string;
}

const SUPPORTED_ENVIRONMENTS = new Set([
	"equation",
	"equation*",
	"align",
	"align*",
	"gather",
	"gather*",
	"multline",
	"multline*",
	"flalign",
	"flalign*",
	"alignat",
	"alignat*",
]);

const ENV_START_RE = /^\\begin\{([a-zA-Z]+\*?)\}/;
const CURRENCY_NUMBER_RE = /^\d{1,3}(?:,\d{3})+(?:\.\d{2})?$/;

function isEscaped(text: string, index: number): boolean {
	let backslashes = 0;
	for (let i = index - 1; i >= 0 && text[i] === "\\"; i--) {
		backslashes++;
	}
	return backslashes % 2 === 1;
}

/**
 * Strip outer parentheses from a tag string, e.g. "(3.1)" -> "3.1".
 */
export function normalizeTag(rawTag: string): string {
	let tag = rawTag.trim();
	if (tag.startsWith("(") && tag.endsWith(")") && tag.length >= 2) {
		tag = tag.slice(1, -1).trim();
	}
	return tag;
}

/**
 * Normalize Word soft line breaks (`\u000b` / Shift+Enter), `\r`, and common
 * Word AutoCorrect smart characters (`’`, `‘`, `–`, `“`, `”`) inside math,
 * and strip LaTeX metadata commands (`\label{...}`, `\nonumber`, `\notag`).
 */
function sanitizeLatexBody(rawBody: string): string {
	let cleaned = rawBody
		.replace(/\r\n/g, "\n")
		.replace(/[\r\u000b]/g, "\n")
		.replace(/[\u2018\u2019]/g, "'")
		.replace(/[\u201C\u201D]/g, '"')
		.replace(/\u2013/g, "-");

	const labelRe = /\\label\s*\{/g;
	let labelMatch: RegExpExecArray | null;
	while ((labelMatch = labelRe.exec(cleaned)) !== null) {
		if (isEscaped(cleaned, labelMatch.index)) continue;
		const openIdx = labelMatch.index + labelMatch[0].length - 1;
		let depth = 1;
		let j = openIdx + 1;
		while (j < cleaned.length && depth > 0) {
			if (cleaned[j] === "{" && !isEscaped(cleaned, j)) depth++;
			else if (cleaned[j] === "}" && !isEscaped(cleaned, j)) depth--;
			j++;
		}
		if (depth === 0) {
			cleaned = cleaned.slice(0, labelMatch.index) + cleaned.slice(j);
			labelRe.lastIndex = labelMatch.index;
		}
	}

	cleaned = cleaned.replace(/\\(?:nonumber|notag)\b/g, "");
	return cleaned.trim();
}

/**
 * Extract and remove an explicit `\tag{...}`, `\tag*{...}`, or trailing
 * Word-style `#(...)` from a LaTeX expression, and sanitize line breaks/labels.
 */
function extractTag(rawLatex: string): { latex: string; tag?: string } {
	const latex = sanitizeLatexBody(rawLatex);

	const tagCmdRe = /\\tag\*?\s*\{/g;
	let match: RegExpExecArray | null;
	while ((match = tagCmdRe.exec(latex)) !== null) {
		if (isEscaped(latex, match.index)) continue;

		const openBraceIdx = match.index + match[0].length - 1;
		let depth = 1;
		let i = openBraceIdx + 1;
		while (i < latex.length && depth > 0) {
			if (latex[i] === "{" && !isEscaped(latex, i)) depth++;
			else if (latex[i] === "}" && !isEscaped(latex, i)) depth--;
			i++;
		}

		if (depth === 0) {
			const innerTag = latex.slice(openBraceIdx + 1, i - 1);
			const cleaned = (latex.slice(0, match.index) + latex.slice(i)).trim();
			const normalized = normalizeTag(innerTag);
			return {
				latex: cleaned,
				tag: normalized || undefined,
			};
		}
	}

	const hashTagRe = /#\(([^()\r\n]+)\)\s*$/;
	const hashMatch = hashTagRe.exec(latex);
	if (hashMatch && !isEscaped(latex, hashMatch.index)) {
		const cleaned = latex.slice(0, hashMatch.index).trim();
		const normalized = normalizeTag(hashMatch[1]);
		return {
			latex: cleaned,
			tag: normalized || undefined,
		};
	}

	return { latex: latex.trim() };
}

function normalizeEnvironmentBody(env: string, body: string): string {
	const trimmed = body.trim();
	if (env === "equation" || env === "equation*") {
		return trimmed;
	}
	if (
		env === "align" ||
		env === "align*" ||
		env === "flalign" ||
		env === "flalign*"
	) {
		return `\\begin{aligned}\n${trimmed}\n\\end{aligned}`;
	}
	if (env === "alignat" || env === "alignat*") {
		const withoutCols = trimmed.replace(/^\{[^}]*\}\s*/, "");
		return `\\begin{aligned}\n${withoutCols}\n\\end{aligned}`;
	}
	if (
		env === "gather" ||
		env === "gather*" ||
		env === "multline" ||
		env === "multline*"
	) {
		return `\\begin{gathered}\n${trimmed}\n\\end{gathered}`;
	}
	return `\\begin{${env}}\n${trimmed}\n\\end{${env}}`;
}

function findClosing(text: string, delimiter: string, from: number): number {
	let idx = from;
	while (idx < text.length) {
		const found = text.indexOf(delimiter, idx);
		if (found === -1) return -1;
		if (!isEscaped(text, found)) return found;
		idx = found + 1;
	}
	return -1;
}

function findInlineDollarClose(text: string, from: number): number {
	for (let i = from; i < text.length; i++) {
		const ch = text[i];
		if (ch === "\r" || ch === "\n") return -1;
		if (ch === "$" && !isEscaped(text, i)) {
			if (text[i + 1] === "$") return -1;
			return i;
		}
	}
	return -1;
}

function isValidInlineDollarMatch(
	inner: string,
	text: string,
	openIdx: number,
	closeIdx: number,
): boolean {
	if (!inner || inner.trim().length === 0) return false;
	if (/^[ \t]/.test(inner) || /[ \t]$/.test(inner)) return false;

	const prevChar = openIdx > 0 ? text[openIdx - 1] : undefined;
	if (prevChar !== undefined && /[A-Za-z0-9_]/.test(prevChar)) return false;

	const nextChar = text[closeIdx + 1];
	if (nextChar !== undefined && /[A-Za-z0-9_]/.test(nextChar)) return false;

	if (CURRENCY_NUMBER_RE.test(inner)) return false;
	return true;
}

/**
 * Scan text for LaTeX equations (`$...$`, `$$...$$`, `\(...\)`, `\[...\]`,
 * and `\begin{equation|align|gather|multline}...`) while ignoring currency
 * patterns (`$50`, `$10 to $20`) and spreadsheet references (`=SUM($A$1:$A$10)`).
 */
export function findLatexMatches(text: string): LatexMatch[] {
	const matches: LatexMatch[] = [];
	let i = 0;

	while (i < text.length) {
		// 1. LaTeX environments: \begin{env}...\end{env}
		if (
			text[i] === "\\" &&
			!isEscaped(text, i) &&
			text.startsWith("\\begin{", i)
		) {
			const envMatch = ENV_START_RE.exec(text.slice(i));
			if (envMatch && SUPPORTED_ENVIRONMENTS.has(envMatch[1])) {
				const envName = envMatch[1];
				const openEnd = i + envMatch[0].length;
				const closeToken = `\\end{${envName}}`;
				const closeIdx = findClosing(text, closeToken, openEnd);
				if (closeIdx !== -1) {
					const end = closeIdx + closeToken.length;
					const raw = text.slice(i, end);
					const rawBody = text.slice(openEnd, closeIdx);
					const { latex: bodyWithoutTag, tag } = extractTag(rawBody);
					const latex = normalizeEnvironmentBody(envName, bodyWithoutTag);
					if (latex.trim().length > 0) {
						matches.push({
							raw,
							latex,
							displayMode: true,
							tag,
							start: i,
							end,
							delimiter: "environment",
							environment: envName,
						});
					}
					i = end;
					continue;
				}
			}
		}

		// 2. Display \[...\]
		if (text[i] === "\\" && text[i + 1] === "[" && !isEscaped(text, i)) {
			const closeIdx = findClosing(text, "\\]", i + 2);
			if (closeIdx !== -1) {
				const end = closeIdx + 2;
				const raw = text.slice(i, end);
				const { latex, tag } = extractTag(text.slice(i + 2, closeIdx));
				if (latex.length > 0) {
					matches.push({
						raw,
						latex,
						displayMode: true,
						tag,
						start: i,
						end,
						delimiter: "display-bracket",
					});
				}
				i = end;
				continue;
			}
		}

		// 3. Inline \(...\)
		if (text[i] === "\\" && text[i + 1] === "(" && !isEscaped(text, i)) {
			const closeIdx = findClosing(text, "\\)", i + 2);
			if (closeIdx !== -1) {
				const end = closeIdx + 2;
				const raw = text.slice(i, end);
				const { latex, tag } = extractTag(text.slice(i + 2, closeIdx));
				if (latex.length > 0) {
					matches.push({
						raw,
						latex,
						displayMode: Boolean(tag),
						tag,
						start: i,
						end,
						delimiter: "inline-paren",
					});
				}
				i = end;
				continue;
			}
		}

		// 4. Display $$...$$
		if (text[i] === "$" && text[i + 1] === "$" && !isEscaped(text, i)) {
			const closeIdx = findClosing(text, "$$", i + 2);
			if (closeIdx !== -1) {
				const innerRaw = text.slice(i + 2, closeIdx);
				const spansParagraphs = innerRaw.includes("\n");
				const validMultiPara =
					!spansParagraphs ||
					(/^[ \t]*\n/.test(innerRaw) && /\n[ \t]*$/.test(innerRaw));

				if (validMultiPara) {
					const end = closeIdx + 2;
					const raw = text.slice(i, end);
					const { latex, tag } = extractTag(innerRaw);
					if (latex.length > 0) {
						matches.push({
							raw,
							latex,
							displayMode: true,
							tag,
							start: i,
							end,
							delimiter: "display-dollar",
						});
					}
					i = end;
					continue;
				}
			}
			i += 2;
			continue;
		}

		// 5. Inline $...$
		if (text[i] === "$" && !isEscaped(text, i)) {
			const closeIdx = findInlineDollarClose(text, i + 1);
			if (closeIdx !== -1) {
				const inner = text.slice(i + 1, closeIdx);
				if (isValidInlineDollarMatch(inner, text, i, closeIdx)) {
					const end = closeIdx + 1;
					const raw = text.slice(i, end);
					const { latex, tag } = extractTag(inner);
					if (latex.length > 0) {
						matches.push({
							raw,
							latex,
							displayMode: Boolean(tag),
							tag,
							start: i,
							end,
							delimiter: "inline-dollar",
						});
					}
					i = end;
					continue;
				}
			}
			i += 1;
			continue;
		}

		i += 1;
	}

	return matches;
}
