import { findLatexMatches, type LatexMatch } from "../latex/scanner";

export type ScanScope = "selection" | "document";
export type MatchLocation =
	| "body"
	| "footnote"
	| "endnote"
	| "header"
	| "footer";
export type HeaderFooterVariant = "primary" | "firstPage" | "evenPages";

export interface ScannedMatch {
	/** Stable unique ID for UI state (checkboxes, status, errors) */
	id: string;
	match: LatexMatch;
	/** 0-based paragraph index within the scanned container */
	startParaIndex: number;
	endParaIndex: number;
	/** 0-based occurrence index of the search needle within its container */
	occurrenceIndex: number;
	/** Short context preview around the match */
	contextSnippet: string;
	/** Detected chapter number (from nearest preceding Heading 1), e.g. "1", "3" */
	chapter?: string;
	/** True when the match comes from a code-styled or monospace paragraph */
	inCodeBlock?: boolean;
	/** Where in the document the match lives (defaults to "body") */
	location?: MatchLocation;
	/** 0-based footnote/endnote or section index when location !== "body" */
	locationIndex?: number;
	/** Header/footer variant when location is "header" or "footer" */
	headerFooterType?: HeaderFooterVariant;
}

export interface ScanWordResult {
	matches: ScannedMatch[];
	warnings: string[];
}

export const MAX_SEARCH_LENGTH = 200;

/**
 * Escape special characters for Microsoft Word's `range.search()` engine.
 * Even with `matchWildcards: false`, Word interprets `^` as a special token
 * prefix (`^p`, `^t`, `^2`), throwing `GeneralException` on `^2` or `^{`.
 */
export function escapeWordSearch(needle: string): string {
	return needle.replace(/\^/g, "^^");
}

export function needsAnchorExpansion(
	raw: string,
	startParaIndex: number,
	endParaIndex: number,
): boolean {
	return (
		startParaIndex !== endParaIndex ||
		escapeWordSearch(raw).length > MAX_SEARCH_LENGTH ||
		/[\r\n\v]/.test(raw)
	);
}

export function getAnchorNeedles(raw: string): {
	startNeedle: string;
	endNeedle: string;
} {
	const lines = raw
		.split(/[\r\n\v]+/)
		.map((line) => line.trim())
		.filter((line) => line.length > 0);

	const firstLine = lines[0] ?? raw;
	const lastLine = lines[lines.length - 1] ?? raw;

	return {
		startNeedle: firstLine.slice(0, 100),
		endNeedle: lastLine.slice(-100),
	};
}

interface ParagraphSpan {
	index: number;
	start: number;
	end: number;
	text: string;
}

function buildParagraphMap(paragraphTexts: string[]): {
	joined: string;
	spans: ParagraphSpan[];
} {
	const spans: ParagraphSpan[] = [];
	let offset = 0;

	for (let i = 0; i < paragraphTexts.length; i++) {
		const text = paragraphTexts[i];
		const start = offset;
		const end = start + text.length;
		spans.push({ index: i, start, end, text });
		offset = end + 1;
	}

	return {
		joined: paragraphTexts.join("\n"),
		spans,
	};
}

function findParagraphIndexAtOffset(
	spans: ParagraphSpan[],
	offset: number,
): number {
	let lo = 0;
	let hi = spans.length - 1;
	while (lo <= hi) {
		const mid = (lo + hi) >> 1;
		const span = spans[mid];
		if (offset < span.start) {
			hi = mid - 1;
		} else if (offset > span.end) {
			lo = mid + 1;
		} else {
			return span.index;
		}
	}
	return Math.max(0, Math.min(spans.length - 1, lo));
}

function countEarlierOccurrences(
	haystack: string,
	needle: string,
	beforeOffset: number,
): number {
	if (!needle) return 0;
	let count = 0;
	let pos = 0;
	while (pos < beforeOffset) {
		const found = haystack.indexOf(needle, pos);
		if (found === -1 || found >= beforeOffset) break;
		count += 1;
		pos = found + 1;
	}
	return count;
}

function buildContextSnippet(
	text: string,
	start: number,
	end: number,
): string {
	const radius = 24;
	const left = Math.max(0, start - radius);
	const right = Math.min(text.length, end + radius);
	const before = text.slice(left, start).replace(/\s+/g, " ");
	const after = text.slice(end, right).replace(/\s+/g, " ");
	const prefix = left > 0 ? "…" : "";
	const suffix = right < text.length ? "…" : "";
	return `${prefix}${before}[eq]${after}${suffix}`.trim();
}

function isHeading1(para: Word.Paragraph): boolean {
	if (para.styleBuiltIn === Word.BuiltInStyleName.heading1) return true;
	return /^heading\s*1$/i.test(para.style ?? "");
}

function extractChapterNumber(
	headingText: string,
	listString?: string,
): string | undefined {
	if (listString) {
		const m = /(\d+)/.exec(listString);
		if (m) return m[1];
	}
	const trimmed = headingText.trim();
	const labeled = /^(?:chapter|ch\.?|section|sec\.?|part)\s+(\d+)/i.exec(
		trimmed,
	);
	if (labeled) return labeled[1];

	const leading = /^(\d+)(?:[.:)\s-]|$)/.exec(trimmed);
	if (leading) return leading[1];

	return undefined;
}

/**
 * Resolve the chapter label for each paragraph in `body.paragraphs`.
 */
export async function resolveDocumentChapters(
	context: Word.RequestContext,
	bodyParagraphs: Word.ParagraphCollection,
): Promise<{
	paraChapters: Array<string | undefined>;
	headings: Array<{ para: Word.Paragraph; chapter: string }>;
}> {
	const items = bodyParagraphs.items;
	const headingEntries: Array<{
		index: number;
		para: Word.Paragraph;
		listItem?: Word.ListItem;
	}> = [];

	for (let i = 0; i < items.length; i++) {
		const p = items[i];
		if (isHeading1(p)) {
			const entry: {
				index: number;
				para: Word.Paragraph;
				listItem?: Word.ListItem;
			} = { index: i, para: p };
			if (p.isListItem) {
				try {
					const li = p.listItemOrNullObject;
					li.load("listString");
					entry.listItem = li;
				} catch {
					// Older Word hosts without listItemOrNullObject
				}
			}
			headingEntries.push(entry);
		}
	}

	if (headingEntries.some((h) => h.listItem)) {
		try {
			await context.sync();
		} catch {
			// Fall back to text/sequential numbering
		}
	}

	const headingChapterByIndex = new Map<number, string>();
	const headings: Array<{ para: Word.Paragraph; chapter: string }> = [];
	let seqChapter = 0;

	for (const h of headingEntries) {
		seqChapter += 1;
		let listStr: string | undefined;
		try {
			if (h.listItem && !h.listItem.isNullObject) {
				listStr = h.listItem.listString;
			}
		} catch {
			listStr = undefined;
		}
		const chapter =
			extractChapterNumber(h.para.text, listStr) ?? String(seqChapter);
		headingChapterByIndex.set(h.index, chapter);
		headings.push({ para: h.para, chapter });
	}

	const paraChapters: Array<string | undefined> = new Array(items.length);
	let currentChapter: string | undefined;
	for (let i = 0; i < items.length; i++) {
		const ch = headingChapterByIndex.get(i);
		if (ch !== undefined) {
			currentChapter = ch;
		}
		paraChapters[i] = currentChapter;
	}

	return { paraChapters, headings };
}

function toWordHeaderFooterType(
	variant: HeaderFooterVariant,
): Word.HeaderFooterType {
	if (variant === "firstPage") return Word.HeaderFooterType.firstPage;
	if (variant === "evenPages") return Word.HeaderFooterType.evenPages;
	return Word.HeaderFooterType.primary;
}

/**
 * Scan the active Word selection or the entire document (body, footnotes,
 * endnotes, headers, and footers) for raw LaTeX matches without modifying it.
 */
export async function scanWordForLatex(
	scope: ScanScope,
): Promise<ScanWordResult> {
	const warnings: string[] = [];

	return Word.run(async (context) => {
		if (scope === "selection") {
			const selection = context.document.getSelection();
			selection.load("text");
			const bodyParagraphs = context.document.body.paragraphs;
			bodyParagraphs.load(
				"items/text,items/style,items/styleBuiltIn,items/isListItem",
			);
			await context.sync();

			let activeChapter: string | undefined;
			try {
				const { headings } = await resolveDocumentChapters(
					context,
					bodyParagraphs,
				);
				if (headings.length > 0) {
					const selStart = selection.getRange(Word.RangeLocation.start);
					const comparisons = headings.map((h) => ({
						chapter: h.chapter,
						rel: h.para
							.getRange(Word.RangeLocation.start)
							.compareLocationWith(selStart),
					}));
					await context.sync();
					for (const c of comparisons) {
						const v = c.rel.value;
						if (
							v === Word.LocationRelation.before ||
							v === Word.LocationRelation.equal ||
							v === Word.LocationRelation.adjacentBefore
						) {
							activeChapter = c.chapter;
						}
					}
				}
			} catch {
				activeChapter = undefined;
			}

			const normalized = selection.text
				.replace(/\r\n/g, "\n")
				.replace(/\r/g, "\n");
			const rawMatches = findLatexMatches(normalized);

			const matches: ScannedMatch[] = rawMatches.map((match, idx) => {
				const needle = needsAnchorExpansion(match.raw, 0, 0)
					? getAnchorNeedles(match.raw).startNeedle
					: match.raw;
				const occurrenceIndex = countEarlierOccurrences(
					normalized,
					needle,
					match.start,
				);

				return {
					id: `sel-${idx}-${match.start}`,
					match,
					startParaIndex: 0,
					endParaIndex: 0,
					occurrenceIndex,
					contextSnippet: buildContextSnippet(
						normalized,
						match.start,
						match.end,
					),
					chapter: activeChapter,
					location: "body",
				};
			});

			return { matches, warnings };
		}

		// Whole document body scan
		const paragraphs = context.document.body.paragraphs;
		paragraphs.load(
			"items/text,items/style,items/styleBuiltIn,items/isListItem,items/font/name",
		);
		await context.sync();

		let paraChapters: Array<string | undefined> = [];
		try {
			const resolved = await resolveDocumentChapters(context, paragraphs);
			paraChapters = resolved.paraChapters;
		} catch {
			paraChapters = [];
		}

		const isCodePara = paragraphs.items.map((p) => {
			const styleName = p.style ?? "";
			const fontName = p.font?.name ?? "";
			const isCodeStyle =
				/\b(code|preformat|verbatim|html\s*preformatted)\b/i.test(styleName);
			const isMonoFont =
				/^(consolas|courier(\s+new)?|cascadia\s*(code|mono)|fira\s*code|jetbrains\s*mono|menlo|monaco|lucida\s*console)$/i.test(
					fontName.trim(),
				);
			return isCodeStyle || isMonoFont;
		});
		const texts = paragraphs.items.map((p) => p.text);
		const { joined, spans } = buildParagraphMap(texts);
		const rawMatches = findLatexMatches(joined);

		const results: ScannedMatch[] = rawMatches.map((match, idx) => {
			const startParaIndex = findParagraphIndexAtOffset(spans, match.start);
			const endParaIndex = findParagraphIndexAtOffset(
				spans,
				Math.max(match.start, match.end - 1),
			);
			const startSpan = spans[startParaIndex];
			const offsetInPara = Math.max(0, match.start - startSpan.start);
			const needle = needsAnchorExpansion(
				match.raw,
				startParaIndex,
				endParaIndex,
			)
				? getAnchorNeedles(match.raw).startNeedle
				: match.raw;
			const occurrenceIndex = countEarlierOccurrences(
				startSpan.text,
				needle,
				offsetInPara,
			);

			return {
				id: `doc-${idx}-${match.start}`,
				match,
				startParaIndex,
				endParaIndex,
				occurrenceIndex,
				contextSnippet: buildContextSnippet(joined, match.start, match.end),
				chapter: paraChapters[startParaIndex],
				inCodeBlock: isCodePara[startParaIndex] || undefined,
				location: "body",
			};
		});

		const scanParagraphList = (
			paraTexts: string[],
			location: MatchLocation,
			locationIndex: number,
			headerFooterType?: HeaderFooterVariant,
		) => {
			const { joined: subJoined, spans: subSpans } =
				buildParagraphMap(paraTexts);
			if (!subJoined.trim()) return;
			const subMatches = findLatexMatches(subJoined);
			subMatches.forEach((match, idx) => {
				const startParaIndex = findParagraphIndexAtOffset(
					subSpans,
					match.start,
				);
				const endParaIndex = findParagraphIndexAtOffset(
					subSpans,
					Math.max(match.start, match.end - 1),
				);
				const startSpan = subSpans[startParaIndex];
				const offsetInPara = Math.max(0, match.start - startSpan.start);
				const needle = needsAnchorExpansion(
					match.raw,
					startParaIndex,
					endParaIndex,
				)
					? getAnchorNeedles(match.raw).startNeedle
					: match.raw;
				const occurrenceIndex = countEarlierOccurrences(
					startSpan.text,
					needle,
					offsetInPara,
				);

				results.push({
					id: `${location}-${headerFooterType ?? "std"}-${locationIndex}-${idx}-${match.start}`,
					match,
					startParaIndex,
					endParaIndex,
					occurrenceIndex,
					contextSnippet: buildContextSnippet(
						subJoined,
						match.start,
						match.end,
					),
					location,
					locationIndex,
					headerFooterType,
				});
			});
		};

		// Scan footnotes & endnotes (requires WordApi 1.5 / Microsoft 365)
		const supportsNotesApi =
			typeof Office !== "undefined" &&
			Office.context?.requirements?.isSetSupported?.("WordApi", "1.5");

		if (!supportsNotesApi) {
			warnings.push(
				"Footnotes/Endnotes require WordApi 1.5 (Microsoft 365). Use the Selection tab to convert footnote equations.",
			);
		} else {
			try {
				const footnotes = context.document.body.footnotes;
				footnotes.load("items");
				await context.sync();

				if (footnotes.items.length > 0) {
					const fnData = footnotes.items.map((fn) => {
						const body = fn.body;
						body.load("text");
						const paras = body.paragraphs;
						paras.load("items/text");
						return { body, paras };
					});
					await context.sync();
					let fnMatchCount = 0;
					fnData.forEach(({ body, paras }, fnIdx) => {
						const paraTexts = paras.items.map((p) => p.text);
						const lines = paraTexts.some((t) => t.trim().length > 0)
							? paraTexts
							: body.text
									.replace(/\r\n/g, "\n")
									.replace(/\r/g, "\n")
									.split("\n");
						const before = results.length;
						scanParagraphList(lines, "footnote", fnIdx);
						fnMatchCount += results.length - before;
					});
					if (fnMatchCount === 0) {
						warnings.push(
							`Footnotes checked (${footnotes.items.length} found, 0 LaTeX matches).`,
						);
					}
				}
			} catch (err) {
				warnings.push(
					`Footnotes skipped: ${err instanceof Error ? err.message : String(err)}`,
				);
			}

			try {
				const endnotes = context.document.body.endnotes;
				endnotes.load("items");
				await context.sync();

				if (endnotes.items.length > 0) {
					const enBodies = endnotes.items.map((en) => {
						const body = en.body;
						body.load("text");
						return body;
					});
					await context.sync();
					enBodies.forEach((body, enIdx) => {
						const lines = body.text
							.replace(/\r\n/g, "\n")
							.replace(/\r/g, "\n")
							.split("\n");
						scanParagraphList(lines, "endnote", enIdx);
					});
				}
			} catch (err) {
				warnings.push(
					`Endnotes skipped: ${err instanceof Error ? err.message : String(err)}`,
				);
			}
		}

		// Scan headers and footers across all sections & variants, deduplicating linked sections
		try {
			const sections = context.document.sections;
			sections.load("items");
			await context.sync();

			const variants: HeaderFooterVariant[] = [
				"primary",
				"firstPage",
				"evenPages",
			];
			const seenLinked = new Set<string>();

			for (let secIdx = 0; secIdx < sections.items.length; secIdx++) {
				const sec = sections.items[secIdx];
				for (const variant of variants) {
					const hfType = toWordHeaderFooterType(variant);
					for (const loc of ["header", "footer"] as const) {
						try {
							const container =
								loc === "header"
									? sec.getHeader(hfType)
									: sec.getFooter(hfType);
							const paras = container.paragraphs;
							paras.load("items/text");
							await context.sync();

							const paraTexts = paras.items.map((p) => p.text);
							const joinedKey = paraTexts.join("\n").trim();
							if (!joinedKey) continue;

							// Deduplicate identical headers/footers linked across sections
							const dedupeKey = `${loc}:${variant}:${joinedKey}`;
							if (seenLinked.has(dedupeKey)) continue;
							seenLinked.add(dedupeKey);

							scanParagraphList(paraTexts, loc, secIdx, variant);
						} catch {
							// Variant not active in this section
						}
					}
				}
			}
		} catch (err) {
			warnings.push(
				`Headers/Footers skipped: ${err instanceof Error ? err.message : String(err)}`,
			);
		}

		return { matches: results, warnings };
	});
}
