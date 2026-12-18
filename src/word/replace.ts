import {
	escapeWordSearch,
	getAnchorNeedles,
	needsAnchorExpansion,
	type HeaderFooterVariant,
	type ScanScope,
	type ScannedMatch,
} from "./scan";

export interface ConvertItem {
	scanned: ScannedMatch;
	ooxml: string;
}

export interface ConvertResult {
	converted: number;
	failed: Array<{ id: string; raw: string; error: string }>;
}

function toWordHeaderFooterType(
	variant?: HeaderFooterVariant,
): Word.HeaderFooterType {
	if (variant === "firstPage") return Word.HeaderFooterType.firstPage;
	if (variant === "evenPages") return Word.HeaderFooterType.evenPages;
	return Word.HeaderFooterType.primary;
}

async function searchInContainer(
	context: Word.RequestContext,
	container: Word.Range | Word.Body,
	raw: string,
	occurrenceIndex: number,
): Promise<Word.Range | null> {
	if (!needsAnchorExpansion(raw, 0, 0)) {
		const hits = container.search(escapeWordSearch(raw), { matchCase: true });
		hits.load("items");
		await context.sync();
		return hits.items[occurrenceIndex] ?? hits.items[0] ?? null;
	}

	const { startNeedle, endNeedle } = getAnchorNeedles(raw);
	const startHits = container.search(escapeWordSearch(startNeedle), {
		matchCase: true,
	});
	const endHits = container.search(escapeWordSearch(endNeedle), {
		matchCase: true,
	});
	startHits.load("items");
	endHits.load("items");
	await context.sync();

	const startRange = startHits.items[occurrenceIndex] ?? startHits.items[0];
	const endRange =
		endHits.items[occurrenceIndex] ?? endHits.items[endHits.items.length - 1];
	if (startRange && endRange) {
		return startRange.expandTo(endRange);
	}
	return null;
}

async function resolveMatchRange(
	context: Word.RequestContext,
	scope: ScanScope,
	scanned: ScannedMatch,
	selection: Word.Range | null,
	bodyParagraphs: Word.ParagraphCollection | null,
): Promise<Word.Range | null> {
	const { raw } = scanned.match;

	if (scope === "selection" && selection) {
		const inSelection = await searchInContainer(
			context,
			selection,
			raw,
			scanned.occurrenceIndex,
		);
		if (inSelection) return inSelection;
		return searchInContainer(
			context,
			context.document.body,
			raw,
			scanned.occurrenceIndex,
		);
	}

	let targetParagraphs = bodyParagraphs;

	if (
		scanned.location &&
		scanned.location !== "body" &&
		scanned.locationIndex !== undefined
	) {
		if (scanned.location === "footnote") {
			const footnotes = context.document.body.footnotes;
			footnotes.load("items");
			await context.sync();
			const fn = footnotes.items[scanned.locationIndex];
			if (!fn) throw new Error("Target footnote no longer exists. Re-scan.");
			return searchInContainer(
				context,
				fn.body,
				raw,
				scanned.occurrenceIndex,
			);
		} else if (scanned.location === "endnote") {
			const endnotes = context.document.body.endnotes;
			endnotes.load("items");
			await context.sync();
			const en = endnotes.items[scanned.locationIndex];
			if (!en) throw new Error("Target endnote no longer exists. Re-scan.");
			return searchInContainer(
				context,
				en.body,
				raw,
				scanned.occurrenceIndex,
			);
		} else if (
			scanned.location === "header" ||
			scanned.location === "footer"
		) {
			const sections = context.document.sections;
			sections.load("items");
			await context.sync();
			const sec = sections.items[scanned.locationIndex];
			if (!sec) throw new Error("Target section no longer exists. Re-scan.");
			const hfType = toWordHeaderFooterType(scanned.headerFooterType);
			const hf =
				scanned.location === "header"
					? sec.getHeader(hfType)
					: sec.getFooter(hfType);
			targetParagraphs = hf.paragraphs;
			targetParagraphs.load("items");
			await context.sync();
		}
	}

	if (targetParagraphs) {
		const startPara = targetParagraphs.items[scanned.startParaIndex];
		const endPara = targetParagraphs.items[scanned.endParaIndex];

		if (!startPara || !endPara) {
			throw new Error(
				"Target paragraph no longer exists. Re-scan the document.",
			);
		}

		if (
			!needsAnchorExpansion(
				raw,
				scanned.startParaIndex,
				scanned.endParaIndex,
			)
		) {
			const hits = startPara.search(escapeWordSearch(raw), {
				matchCase: true,
			});
			hits.load("items");
			await context.sync();
			return hits.items[scanned.occurrenceIndex] ?? hits.items[0] ?? null;
		}

		const { startNeedle, endNeedle } = getAnchorNeedles(raw);
		const startHits = startPara.search(escapeWordSearch(startNeedle), {
			matchCase: true,
		});
		const endHits = endPara.search(escapeWordSearch(endNeedle), {
			matchCase: true,
		});
		startHits.load("items");
		endHits.load("items");
		await context.sync();

		const startRange =
			startHits.items[scanned.occurrenceIndex] ?? startHits.items[0];
		const endRange = endHits.items[endHits.items.length - 1];
		if (startRange && endRange) {
			return startRange.expandTo(endRange);
		}
	}

	return null;
}

/**
 * Scroll Word to a scanned LaTeX match and highlight it in the document.
 */
export async function selectMatchInWord(
	scope: ScanScope,
	scanned: ScannedMatch,
): Promise<boolean> {
	return Word.run(async (context) => {
		const selection =
			scope === "selection" ? context.document.getSelection() : null;
		const paragraphs =
			scope === "document" ? context.document.body.paragraphs : null;

		if (paragraphs) {
			paragraphs.load("items");
			await context.sync();
		}

		const targetRange = await resolveMatchRange(
			context,
			scope,
			scanned,
			selection,
			paragraphs,
		);
		if (!targetRange) return false;

		targetRange.select(Word.SelectionMode.select);
		await context.sync();
		return true;
	});
}

/**
 * Insert an OOXML package (single equation or rich mixed text + equations)
 * directly at the current cursor / selection in Word.
 */
export async function insertOoxmlAtCursor(ooxml: string): Promise<void> {
	await Word.run(async (context) => {
		const selection = context.document.getSelection();
		selection.insertOoxml(ooxml, Word.InsertLocation.replace);
		await context.sync();
	});
}

/**
 * Replace the given scanned matches in place with native Word OMML equations.
 * Processes matches in reverse order within each container so earlier ranges
 * and occurrence indices stay valid throughout the batch.
 */
export async function replaceMatchesInWord(
	scope: ScanScope,
	items: ConvertItem[],
): Promise<ConvertResult> {
	const result: ConvertResult = { converted: 0, failed: [] };
	if (items.length === 0) return result;

	const ordered = [...items].sort(
		(a, b) => b.scanned.match.start - a.scanned.match.start,
	);

	await Word.run(async (context) => {
		const selection =
			scope === "selection" ? context.document.getSelection() : null;
		const paragraphs =
			scope === "document" ? context.document.body.paragraphs : null;

		if (paragraphs) {
			paragraphs.load("items");
			await context.sync();
		}

		for (const item of ordered) {
			const { scanned, ooxml } = item;
			const { raw } = scanned.match;

			let step = "search";
			try {
				const targetRange = await resolveMatchRange(
					context,
					scope,
					scanned,
					selection,
					paragraphs,
				);

				if (!targetRange) {
					throw new Error(
						"Match text was not found in the document (it may have been edited).",
					);
				}

				step = "insertOoxml";
				targetRange.insertOoxml(ooxml, Word.InsertLocation.replace);
				await context.sync();
				result.converted += 1;
			} catch (err) {
				const officeErr = err as {
					message?: string;
					debugInfo?: { errorLocation?: string };
				};
				const loc = officeErr?.debugInfo?.errorLocation;
				const msg = officeErr?.message ?? String(err);
				result.failed.push({
					id: scanned.id,
					raw,
					error: `[${step}] ${msg}${loc ? ` (${loc})` : ""}`,
				});
			}
		}
	});

	return result;
}
