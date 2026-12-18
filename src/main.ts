import "./style.css";
import {
	resolveEquationTags,
	type AutoNumberOptions,
} from "./latex/numbering";
import {
	buildRichTextWithEquationsOoxml,
	latexToOoxml,
	makeEquationBookmarkName,
	renderPreviewMathML,
} from "./latex/omml";
import { findLatexMatches } from "./latex/scanner";
import {
	renderExistingEquationsView,
	type ExistingEqRowState,
} from "./ui/equationsList";
import { createActivityLogger } from "./ui/log";
import {
	locationLabel,
	matchesFilter,
	renderMatchListView,
	type MatchFilter,
	type MatchRowState,
} from "./ui/matchList";
import { applyOfficeTheme } from "./ui/theme";
import {
	applyNumbersToExistingEquations,
	insertTableOfEquationsAtCursor,
	resolveExistingEquationTags,
	scanExistingEquationsInWord,
	selectExistingEquationInWord,
	type ExistingEquation,
	type NumberExistingItem,
} from "./word/equations";
import {
	insertOoxmlAtCursor,
	replaceMatchesInWord,
	selectMatchInWord,
	type ConvertItem,
} from "./word/replace";
import { scanWordForLatex, type ScannedMatch } from "./word/scan";

type ActiveTab = "paste" | "selection" | "document" | "equations";
type MatchTab = "paste" | "selection" | "document";

const DEMO_SAMPLE_TEXT = [
	"The item costs $50 (or $10 to $20 on sale), where $a^2 + b^2 = c^2$ holds.",
	"Here is the quadratic formula:",
	"$$x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}$$",
	"Einstein's mass-energy equivalence:",
	"\\begin{equation}E = mc^2 \\tag{1}\\end{equation}",
	"Word-style numbered equation: $$\\int_0^\\infty e^{-x^2}\\,dx = \\frac{\\sqrt{\\pi}}{2} #(2)$$",
	"And an intentional syntax typo: $\\frac{1$",
].join("\n");

// App state (persisted independently per tab)
let isWordHost = false;
let activeTab: ActiveTab = "paste";
let activeRowId: string | null = null;
const tabRows: Record<MatchTab, MatchRowState[]> = {
	paste: [],
	selection: [],
	document: [],
};
const tabFilters: Record<MatchTab, MatchFilter> = {
	paste: "all",
	selection: "all",
	document: "all",
};
let existingEqRows: ExistingEqRowState[] = [];
let logExpanded = false;

const currentMatchTab = (): MatchTab =>
	activeTab === "equations" ? "document" : activeTab;
const getRows = (): MatchRowState[] => tabRows[currentMatchTab()];
const setRows = (next: MatchRowState[]): void => {
	tabRows[currentMatchTab()] = next;
};
const getFilter = (): MatchFilter => tabFilters[currentMatchTab()];
const setFilter = (next: MatchFilter): void => {
	tabFilters[currentMatchTab()] = next;
};

// DOM references
const hostBadge = document.getElementById("host-badge") as HTMLSpanElement;
const tabBar = document.querySelector(".tab-bar") as HTMLElement;
const pastePanel = document.getElementById("paste-panel") as HTMLElement;
const pasteInput = document.getElementById("paste-input") as HTMLTextAreaElement;
const pasteClearBtn = document.getElementById("paste-clear-btn") as HTMLButtonElement;
const scanPanel = document.getElementById("scan-panel") as HTMLElement;
const scanBtn = document.getElementById("scan-btn") as HTMLButtonElement;
const equationsPanel = document.getElementById("equations-panel") as HTMLElement;
const scanEqBtn = document.getElementById("scan-eq-btn") as HTMLButtonElement;
const insertToeBtn = document.getElementById("insert-toe-btn") as HTMLButtonElement;
const toePreviewPanel = document.getElementById("toe-preview-panel") as HTMLDivElement;
const toePreviewBody = document.getElementById("toe-preview-body") as HTMLTableSectionElement;
const toeCloseBtn = document.getElementById("toe-close-btn") as HTMLButtonElement;
const toeConfirmInsertBtn = document.getElementById("toe-confirm-insert-btn") as HTMLButtonElement;

const autonumEnabled = document.getElementById("autonum-enabled") as HTMLInputElement;
const autonumOptions = document.getElementById("autonum-options") as HTMLDivElement;
const autonumByChapter = document.getElementById("autonum-by-chapter") as HTMLInputElement;
const autonumPrefix = document.getElementById("autonum-prefix") as HTMLInputElement;
const autonumStart = document.getElementById("autonum-start") as HTMLInputElement;
const autonumOverride = document.getElementById("autonum-override") as HTMLInputElement;

const statusBanner = document.getElementById("status-banner") as HTMLDivElement;
const resultsSection = document.getElementById("results-section") as HTMLElement;
const resultsCount = document.getElementById("results-count") as HTMLSpanElement;
const selectAllBtn = document.getElementById("select-all-btn") as HTMLButtonElement;
const selectNoneBtn = document.getElementById("select-none-btn") as HTMLButtonElement;
const clearResultsSep = document.getElementById("clear-results-sep") as HTMLSpanElement;
const clearResultsBtn = document.getElementById("clear-results-btn") as HTMLButtonElement;
const filterBar = document.getElementById("filter-bar") as HTMLDivElement;
const matchList = document.getElementById("match-list") as HTMLUListElement;

const eqResultsSection = document.getElementById("eq-results-section") as HTMLElement;
const eqResultsCount = document.getElementById("eq-results-count") as HTMLSpanElement;
const eqSelectAllBtn = document.getElementById("eq-select-all-btn") as HTMLButtonElement;
const eqSelectNoneBtn = document.getElementById("eq-select-none-btn") as HTMLButtonElement;
const eqClearBtn = document.getElementById("eq-clear-btn") as HTMLButtonElement;
const eqList = document.getElementById("eq-list") as HTMLUListElement;

const primaryActionBtn = document.getElementById("primary-action-btn") as HTMLButtonElement;
const toggleLogBtn = document.getElementById("toggle-log-btn") as HTMLButtonElement;
const feedbackBtn = document.getElementById("feedback-btn") as HTMLButtonElement;
const logActions = document.getElementById("log-actions") as HTMLDivElement;
const logOutput = document.getElementById("log-output") as HTMLPreElement;

const logger = createActivityLogger({
	countEl: document.getElementById("log-count") as HTMLSpanElement,
	outputEl: logOutput,
	copyBtn: document.getElementById("copy-log-btn") as HTMLButtonElement,
	clearBtn: document.getElementById("clear-log-btn") as HTMLButtonElement,
});

function getAutoNumberOptions(): AutoNumberOptions {
	const parsedStart = Number.parseInt(autonumStart.value, 10);
	return {
		enabled: autonumEnabled.checked,
		byChapter: autonumByChapter.checked,
		prefix: autonumPrefix.value,
		startNumber: Number.isNaN(parsedStart) ? 1 : parsedStart,
		overrideExisting: autonumOverride.checked,
	};
}

function showBanner(kind: "info" | "success" | "error", message: string): void {
	statusBanner.className = `banner banner-${kind}`;
	statusBanner.textContent = message;
}

function hideBanner(): void {
	statusBanner.className = "banner hidden";
	statusBanner.textContent = "";
}

function updatePrimaryActionButton(): void {
	if (activeTab === "paste") {
		const hasText = pasteInput.value.trim().length > 0;
		const validSelected = tabRows.paste.filter(
			(r) => r.checked && !r.previewError,
		).length;
		primaryActionBtn.textContent =
			validSelected > 0
				? `Insert at Cursor (${validSelected} eq)`
				: "Insert Text at Cursor";
		primaryActionBtn.disabled = !hasText || !isWordHost;
		return;
	}

	if (activeTab === "equations") {
		const selectedCount = existingEqRows.filter((r) => r.checked).length;
		primaryActionBtn.textContent = `Number Selected (${selectedCount})`;
		primaryActionBtn.disabled = selectedCount === 0 || !isWordHost;
		insertToeBtn.disabled = existingEqRows.length === 0 || !isWordHost;
		return;
	}

	const selectedCount = getRows().filter(
		(r) => r.checked && !r.previewError,
	).length;
	primaryActionBtn.textContent = `Convert Selected (${selectedCount})`;
	primaryActionBtn.disabled = selectedCount === 0 || !isWordHost;
}

function renderMatchList(): void {
	renderMatchListView({
		rows: getRows(),
		filter: getFilter(),
		activeRowId,
		isPasteTab: activeTab === "paste",
		isWordHost,
		autoNumberOptions: getAutoNumberOptions(),
		elements: {
			section: resultsSection,
			countEl: resultsCount,
			filterBar,
			listEl: matchList,
		},
		onJump: (row) => void handleJumpToRow(row),
		onRerender: () => renderMatchList(),
		onUpdatePrimaryAction: () => updatePrimaryActionButton(),
	});
}

function renderExistingEquationsList(): void {
	renderExistingEquationsView({
		rows: existingEqRows,
		activeRowId,
		isWordHost,
		autoNumberOptions: getAutoNumberOptions(),
		elements: {
			section: eqResultsSection,
			countEl: eqResultsCount,
			listEl: eqList,
		},
		onJump: (eq) => void handleJumpToExistingEq(eq),
		onRerender: () => renderExistingEquationsList(),
		onUpdatePrimaryAction: () => updatePrimaryActionButton(),
	});
	if (!toePreviewPanel.classList.contains("hidden")) {
		renderToePreview();
	}
}

function setActiveTab(tab: ActiveTab): void {
	activeTab = tab;
	hideBanner();

	tabBar.querySelectorAll<HTMLButtonElement>(".tab-btn").forEach((btn) => {
		const isMatch = btn.dataset.tab === tab;
		btn.classList.toggle("active", isMatch);
		btn.setAttribute("aria-selected", String(isMatch));
		btn.tabIndex = isMatch ? 0 : -1;
	});

	const hideResultsClear = tab === "paste";
	clearResultsBtn.classList.toggle("hidden", hideResultsClear);
	clearResultsSep.classList.toggle("hidden", hideResultsClear);

	pastePanel.classList.toggle("hidden", tab !== "paste");
	scanPanel.classList.toggle(
		"hidden",
		tab !== "selection" && tab !== "document",
	);
	equationsPanel.classList.toggle("hidden", tab !== "equations");

	if (tab === "selection") {
		scanBtn.textContent = "Scan Selection for LaTeX";
	} else if (tab === "document") {
		scanBtn.textContent = "Scan Whole Document for LaTeX";
	}

	if (tab === "equations") {
		resultsSection.classList.add("hidden");
		renderExistingEquationsList();
	} else {
		eqResultsSection.classList.add("hidden");
		renderMatchList();
	}

	updatePrimaryActionButton();
}

function handlePasteInputChange(): void {
	const text = pasteInput.value;
	if (!text.trim()) {
		tabRows.paste = [];
		hideBanner();
		renderMatchList();
		return;
	}

	const normalized = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
	const found = findLatexMatches(normalized);

	tabRows.paste = found.map((match, idx) => {
		const preview = renderPreviewMathML(match);
		return {
			scanned: {
				id: `paste-${idx}-${match.start}`,
				match,
				startParaIndex: 0,
				endParaIndex: 0,
				occurrenceIndex: 0,
				contextSnippet: match.raw,
				location: "body",
			},
			checked: !preview.error,
			editing: false,
			previewMathml: preview.mathml,
			previewError: preview.error,
		};
	});

	renderMatchList();
}

async function handleJumpToRow(row: MatchRowState): Promise<void> {
	activeRowId = row.scanned.id;
	renderMatchList();
	if (!isWordHost || activeTab === "paste" || activeTab === "equations") return;

	const scope = activeTab === "selection" ? "selection" : "document";
	try {
		const found = await selectMatchInWord(scope, row.scanned);
		const ch = row.scanned.chapter ? `Ch.${row.scanned.chapter}` : "Ch.none";
		if (!found) {
			logger.add(
				"ERR",
				`Go to [NOT_FOUND] (${ch}) text="${row.scanned.match.raw}"`,
			);
			showBanner(
				"info",
				"Could not locate that match in the document (it may have been edited).",
			);
		} else {
			logger.add("INFO", `Go to [OK] (${ch}) text="${row.scanned.match.raw}"`);
		}
	} catch (err) {
		const msg = err instanceof Error ? err.message : String(err);
		logger.add(
			"ERR",
			`Go to [ERROR] text="${row.scanned.match.raw}" error="${msg}"`,
		);
		showBanner("error", `Go to failed: ${msg}`);
	}
}

async function handleJumpToExistingEq(eq: ExistingEquation): Promise<void> {
	activeRowId = eq.id;
	renderExistingEquationsList();
	if (!isWordHost) return;
	await selectExistingEquationInWord(eq.paraIndex);
}

async function handleScanDocumentOrSelection(): Promise<void> {
	if (activeTab !== "selection" && activeTab !== "document") return;
	const scope = activeTab;

	hideBanner();
	scanBtn.disabled = true;
	scanBtn.textContent = "Scanning…";

	try {
		let scannedMatches: ScannedMatch[];
		let warnings: string[] = [];

		if (isWordHost) {
			const res = await scanWordForLatex(scope);
			scannedMatches = res.matches;
			warnings = res.warnings;
		} else {
			const rawMatches = findLatexMatches(DEMO_SAMPLE_TEXT);
			scannedMatches = rawMatches.map((match, idx) => ({
				id: `demo-${idx}`,
				match,
				startParaIndex: 0,
				endParaIndex: 0,
				occurrenceIndex: 0,
				contextSnippet: match.raw,
				chapter: idx < 2 ? "1" : "2",
				location: "body",
			}));
			showBanner(
				"info",
				"Browser preview mode: showing built-in sample equations.",
			);
		}

		for (const w of warnings) {
			const isInfo =
				w.startsWith("Footnotes/Endnotes require") ||
				w.startsWith("Footnotes checked");
			logger.add(isInfo ? "INFO" : "ERR", `Scan note: ${w}`);
		}

		activeRowId = null;
		setFilter("all");
		const nextRows = scannedMatches.map((scanned) => {
			const preview = renderPreviewMathML(scanned.match);
			return {
				scanned,
				checked: !preview.error,
				editing: false,
				previewMathml: preview.mathml,
				previewError: preview.error,
			};
		});
		setRows(nextRows);

		if (nextRows.length === 0) {
			logger.add("INFO", `Scan (${scope}): 0 equations found.`);
			showBanner(
				"info",
				scope === "selection"
					? "No LaTeX equations found in the current selection."
					: "No LaTeX equations found in this document.",
			);
		} else {
			const errCount = nextRows.filter((r) => r.previewError).length;
			const resolvedTags = resolveEquationTags(
				nextRows.map((r) => r.scanned.match),
				getAutoNumberOptions(),
				nextRows.map((r) => r.scanned.chapter),
				nextRows.map((r) => r.checked && !r.previewError),
			);
			const chaptersFound = Array.from(
				new Set(nextRows.map((r) => r.scanned.chapter).filter(Boolean)),
			);
			logger.add(
				"INFO",
				`Scan (${scope}): found ${nextRows.length} equation(s), ${errCount} error(s), chapters=[${chaptersFound.length > 0 ? chaptersFound.join(", ") : "none"}]`,
			);
			nextRows.forEach((row, idx) => {
				const tag = resolvedTags[idx];
				const mode = tag
					? `Numbered(${tag})`
					: row.scanned.match.displayMode
						? "Display"
						: "Inline";
				const ch = row.scanned.chapter
					? `Ch.${row.scanned.chapter}`
					: "Ch.none";
				const locLabel = locationLabel(row.scanned.location);
				const locTag = locLabel ? ` [${locLabel}]` : "";
				const codeTag = row.scanned.inCodeBlock ? " [Code]" : "";
				const status = row.previewError ? "SYNTAX_ERROR" : "READY";
				const errPart = row.previewError
					? ` | error="${row.previewError}"`
					: "";
				logger.add(
					row.previewError ? "ERR" : "INFO",
					`  #${idx + 1} [${status}] ${mode}${locTag}${codeTag} | ${ch} | raw="${row.scanned.match.raw}" | latex="${row.scanned.match.latex}"${errPart}`,
				);
			});
		}

		renderMatchList();
	} catch (err) {
		const msg = err instanceof Error ? err.message : String(err);
		logger.add("ERR", `Scan (${scope}) failed: ${msg}`);
		showBanner("error", `Scan failed: ${msg}`);
	} finally {
		scanBtn.disabled = false;
		scanBtn.textContent =
			scope === "selection"
				? "Scan Selection for LaTeX"
				: "Scan Whole Document for LaTeX";
	}
}

async function handleScanExistingEquations(): Promise<void> {
	if (!isWordHost) return;
	hideBanner();
	scanEqBtn.disabled = true;
	scanEqBtn.textContent = "Scanning…";

	try {
		const found = await scanExistingEquationsInWord();
		activeRowId = null;
		existingEqRows = found.map((equation) => ({ equation, checked: true }));

		if (existingEqRows.length === 0) {
			logger.add("INFO", "Existing equations scan: 0 display equations found.");
			showBanner("info", "No native display equations found in this document.");
		} else {
			logger.add(
				"INFO",
				`Existing equations scan: found ${existingEqRows.length} display equation(s).`,
			);
			existingEqRows.forEach((r, idx) => {
				const ch = r.equation.chapter ? `Ch.${r.equation.chapter}` : "Ch.none";
				const tag = r.equation.currentTag
					? `(${r.equation.currentTag})`
					: "Unnumbered";
				logger.add(
					"INFO",
					`  #${idx + 1} ${tag} | ${ch} | "${r.equation.previewText}"`,
				);
			});
		}

		renderExistingEquationsList();
	} catch (err) {
		const msg = err instanceof Error ? err.message : String(err);
		logger.add("ERR", `Scan existing equations failed: ${msg}`);
		showBanner("error", `Scan failed: ${msg}`);
	} finally {
		scanEqBtn.disabled = false;
		scanEqBtn.textContent = "Scan Equations";
	}
}

async function handlePasteInsert(): Promise<void> {
	if (!isWordHost) return;
	const sourceText = pasteInput.value;
	if (!sourceText.trim()) return;

	const rows = tabRows.paste;
	const autoNumOpts = getAutoNumberOptions();
	const resolvedTags = resolveEquationTags(
		rows.map((r) => r.scanned.match),
		autoNumOpts,
		undefined,
		rows.map((r) => r.checked && !r.previewError),
	);

	primaryActionBtn.disabled = true;
	primaryActionBtn.textContent = "Inserting…";
	hideBanner();

	try {
		const selected = rows
			.map((row, idx) => ({ row, idx }))
			.filter(({ row }) => row.checked && !row.previewError)
			.map(({ row, idx }) => {
				const tag = resolvedTags[idx];
				return {
					match: row.scanned.match,
					tag,
					overrideExistingTag: autoNumOpts.overrideExisting,
					bookmarkName: tag
						? makeEquationBookmarkName(tag, (Date.now() % 10000) + idx)
						: undefined,
				};
			});

		const ooxml = buildRichTextWithEquationsOoxml(sourceText, selected);
		await insertOoxmlAtCursor(ooxml);

		logger.add(
			"OK",
			`Paste insert: inserted text with ${selected.length} native equation(s) at cursor.`,
		);
		showBanner(
			"success",
			`Inserted at cursor with ${selected.length} native Word equation${selected.length === 1 ? "" : "s"}.`,
		);
	} catch (err) {
		const msg = err instanceof Error ? err.message : String(err);
		logger.add("ERR", `Paste insert failed: ${msg}`);
		showBanner("error", `Insert failed: ${msg}`);
	} finally {
		updatePrimaryActionButton();
	}
}

async function handleConvertMatches(): Promise<void> {
	if (!isWordHost || (activeTab !== "selection" && activeTab !== "document")) {
		return;
	}
	const scope = activeTab;
	const rows = tabRows[scope];
	const autoNumOpts = getAutoNumberOptions();
	const resolvedTags = resolveEquationTags(
		rows.map((r) => r.scanned.match),
		autoNumOpts,
		rows.map((r) => r.scanned.chapter),
		rows.map((r) => r.checked && !r.previewError),
	);

	const itemsToConvert: ConvertItem[] = [];
	const itemMeta = new Map<
		string,
		{ mode: string; chapter: string; latex: string; raw: string }
	>();
	const prepErrors: Array<{ raw: string; error: string }> = [];

	rows.forEach((row, idx) => {
		if (!row.checked || row.previewError) return;
		const tag = resolvedTags[idx];
		const mode = tag
			? `Numbered(${tag})`
			: row.scanned.match.displayMode
				? "Display"
				: "Inline";
		const chapter = row.scanned.chapter
			? `Ch.${row.scanned.chapter}`
			: "Ch.none";
		const bookmarkName = tag
			? makeEquationBookmarkName(tag, row.scanned.startParaIndex)
			: undefined;

		try {
			const ooxml = latexToOoxml(row.scanned.match, tag, {
				overrideExistingTag: autoNumOpts.overrideExisting,
				bookmarkName,
			});
			itemsToConvert.push({ scanned: row.scanned, ooxml });
			itemMeta.set(row.scanned.id, {
				mode,
				chapter,
				latex: row.scanned.match.latex,
				raw: row.scanned.match.raw,
			});
		} catch (err) {
			const msg = err instanceof Error ? err.message : String(err);
			prepErrors.push({ raw: row.scanned.match.raw, error: msg });
			logger.add(
				"ERR",
				`  [PREP_ERROR] ${mode} | ${chapter} | raw="${row.scanned.match.raw}" | error="${msg}"`,
			);
		}
	});

	if (itemsToConvert.length === 0) {
		showBanner("error", prepErrors[0]?.error ?? "No valid equations selected.");
		return;
	}

	primaryActionBtn.disabled = true;
	scanBtn.disabled = true;
	primaryActionBtn.textContent = `Converting ${itemsToConvert.length}…`;
	hideBanner();

	try {
		const result = await replaceMatchesInWord(scope, itemsToConvert);
		const failedMap = new Map(result.failed.map((f) => [f.id, f.error]));
		const convertedIds = new Set(
			itemsToConvert
				.map((i) => i.scanned.id)
				.filter((id) => !failedMap.has(id)),
		);

		itemsToConvert.forEach((item, idx) => {
			const meta = itemMeta.get(item.scanned.id);
			const err = failedMap.get(item.scanned.id);
			const mode = meta?.mode ?? "Equation";
			const ch = meta?.chapter ?? "Ch.none";
			const raw = meta?.raw ?? item.scanned.match.raw;
			const latex = meta?.latex ?? item.scanned.match.latex;
			if (err) {
				logger.add(
					"ERR",
					`  #${idx + 1} [FAILED] ${mode} | ${ch} | raw="${raw}" | latex="${latex}" | error="${err}"`,
				);
			} else {
				logger.add(
					"OK",
					`  #${idx + 1} [CONVERTED] ${mode} | ${ch} | raw="${raw}" -> OMML(${latex})`,
				);
			}
		});

		tabRows[scope] = rows.filter((r) => !convertedIds.has(r.scanned.id));
		renderMatchList();

		if (result.failed.length === 0 && prepErrors.length === 0) {
			logger.add(
				"OK",
				`Convert (${scope}) summary: ${result.converted} converted, 0 failed.`,
			);
			showBanner(
				"success",
				`Converted ${result.converted} equation${result.converted === 1 ? "" : "s"} into native Word equations.`,
			);
		} else {
			const totalFailed = result.failed.length + prepErrors.length;
			const firstErr =
				result.failed[0]?.error ?? prepErrors[0]?.error ?? "Unknown error";
			logger.add(
				"ERR",
				`Convert (${scope}) summary: ${result.converted} converted, ${totalFailed} failed.`,
			);
			showBanner(
				"error",
				`Converted ${result.converted}, failed ${totalFailed}: ${firstErr}`,
			);
		}
	} catch (err) {
		const msg = err instanceof Error ? err.message : String(err);
		logger.add("ERR", `Conversion failed: ${msg}`);
		showBanner("error", `Conversion failed: ${msg}`);
	} finally {
		scanBtn.disabled = false;
		updatePrimaryActionButton();
	}
}

async function handleNumberSelectedEquations(): Promise<void> {
	if (!isWordHost) return;
	const opts = getAutoNumberOptions();
	const proposedTags = resolveExistingEquationTags(
		existingEqRows.map((r) => r.equation),
		existingEqRows.map((r) => r.checked),
		{ ...opts, enabled: true },
	);

	const items: NumberExistingItem[] = [];
	existingEqRows.forEach((row, idx) => {
		const newTag = proposedTags[idx];
		if (!row.checked || !newTag) return;
		const bookmarkName =
			row.equation.bookmarkName ??
			makeEquationBookmarkName(newTag, row.equation.paraIndex);
		items.push({ equation: row.equation, newTag, bookmarkName });
	});

	if (items.length === 0) return;

	primaryActionBtn.disabled = true;
	scanEqBtn.disabled = true;
	primaryActionBtn.textContent = `Numbering ${items.length}…`;
	hideBanner();

	try {
		const res = await applyNumbersToExistingEquations(items);
		res.entries.forEach((entry, idx) => {
			const ch = entry.chapter ? `Ch.${entry.chapter}` : "Ch.none";
			const prev = entry.oldTag ? `(${entry.oldTag})` : "Unnumbered";
			logger.add(
				entry.changed ? "OK" : "INFO",
				`  #${idx + 1} [${entry.changed ? "NUMBERED" : "UNCHANGED"}] ${ch} | ${prev} -> (${entry.newTag}) [bm:${entry.bookmarkName}]`,
			);
		});
		if (res.failed.length === 0) {
			logger.add(
				"OK",
				`Numbered ${res.updated} of ${items.length} selected existing equation(s).`,
			);
			showBanner(
				"success",
				`Numbered ${res.updated} of ${items.length} selected equation${items.length === 1 ? "" : "s"}.`,
			);
		} else {
			for (const f of res.failed) {
				logger.add("ERR", `  Para #${f.paraIndex} failed: ${f.error}`);
			}
			logger.add(
				"ERR",
				`Numbered ${res.updated}, failed ${res.failed.length} of ${items.length} equation(s).`,
			);
			showBanner(
				"error",
				`Numbered ${res.updated}, failed ${res.failed.length}: ${res.failed[0].error}`,
			);
		}
		await handleScanExistingEquations();
	} catch (err) {
		const msg = err instanceof Error ? err.message : String(err);
		logger.add("ERR", `Number existing equations failed: ${msg}`);
		showBanner("error", `Numbering failed: ${msg}`);
	} finally {
		scanEqBtn.disabled = false;
		updatePrimaryActionButton();
	}
}

function renderToePreview(): void {
	const selected = existingEqRows
		.filter((r) => r.checked)
		.map((r) => r.equation);
	const targets =
		selected.length > 0 ? selected : existingEqRows.map((r) => r.equation);

	toePreviewBody.innerHTML = "";
	targets.forEach((eq, idx) => {
		const tr = document.createElement("tr");
		const tdNum = document.createElement("td");
		tdNum.className = "link-col";
		tdNum.textContent = eq.currentTag ? `(${eq.currentTag})` : `Eq. ${idx + 1}`;

		const tdEq = document.createElement("td");
		tdEq.className = "eq-col";
		tdEq.textContent = eq.previewText;
		tdEq.title = eq.previewText;

		const tdPage = document.createElement("td");
		tdPage.className = "num-col";
		tdPage.textContent = "auto";

		tr.append(tdNum, tdEq, tdPage);
		toePreviewBody.append(tr);
	});

	toeConfirmInsertBtn.textContent = `Insert Table at Cursor (${targets.length})`;
	toeConfirmInsertBtn.disabled = targets.length === 0 || !isWordHost;
}

function toggleToePreview(open?: boolean): void {
	const shouldOpen =
		open !== undefined ? open : toePreviewPanel.classList.contains("hidden");
	if (shouldOpen && existingEqRows.length > 0) {
		renderToePreview();
		toePreviewPanel.classList.remove("hidden");
	} else {
		toePreviewPanel.classList.add("hidden");
	}
}

async function handleInsertTableOfEquations(): Promise<void> {
	if (!isWordHost || existingEqRows.length === 0) return;

	const selected = existingEqRows
		.filter((r) => r.checked)
		.map((r) => r.equation);
	const targets =
		selected.length > 0 ? selected : existingEqRows.map((r) => r.equation);

	toeConfirmInsertBtn.disabled = true;
	toeConfirmInsertBtn.textContent = "Inserting…";
	hideBanner();

	try {
		const count = await insertTableOfEquationsAtCursor(targets);
		logger.add(
			"OK",
			`Inserted Table of Equations with ${count} linked native equation(s) (live PAGEREF fields).`,
		);
		showBanner(
			"success",
			`Inserted Table of Equations (${count} items). Press Ctrl+A then F9 in Word to refresh page numbers.`,
		);
		toggleToePreview(false);
	} catch (err) {
		const msg = err instanceof Error ? err.message : String(err);
		logger.add("ERR", `Table of Equations failed: ${msg}`);
		showBanner("error", `Table of Equations failed: ${msg}`);
	} finally {
		renderToePreview();
		updatePrimaryActionButton();
	}
}

// Wire UI events
tabBar.addEventListener("click", (e) => {
	const btn = (e.target as HTMLElement).closest<HTMLButtonElement>(".tab-btn");
	if (!btn || !btn.dataset.tab) return;
	setActiveTab(btn.dataset.tab as ActiveTab);
});

tabBar.addEventListener("keydown", (e) => {
	const tabs = Array.from(
		tabBar.querySelectorAll<HTMLButtonElement>(".tab-btn"),
	);
	const currentIdx = tabs.findIndex((t) => t.dataset.tab === activeTab);
	if (currentIdx === -1) return;

	let nextIdx = -1;
	if (e.key === "ArrowRight") nextIdx = (currentIdx + 1) % tabs.length;
	else if (e.key === "ArrowLeft")
		nextIdx = (currentIdx - 1 + tabs.length) % tabs.length;
	else if (e.key === "Home") nextIdx = 0;
	else if (e.key === "End") nextIdx = tabs.length - 1;

	if (nextIdx !== -1) {
		e.preventDefault();
		const target = tabs[nextIdx];
		setActiveTab(target.dataset.tab as ActiveTab);
		target.focus();
	}
});

pasteInput.addEventListener("input", () => handlePasteInputChange());
pasteInput.addEventListener("keydown", (e) => {
	if (
		(e.ctrlKey || e.metaKey) &&
		e.key === "Enter" &&
		!primaryActionBtn.disabled
	) {
		e.preventDefault();
		void handlePasteInsert();
	}
});
pasteClearBtn.addEventListener("click", () => {
	pasteInput.value = "";
	hideBanner();
	handlePasteInputChange();
});

scanBtn.addEventListener("click", () => void handleScanDocumentOrSelection());
scanEqBtn.addEventListener("click", () => void handleScanExistingEquations());
insertToeBtn.addEventListener("click", () => toggleToePreview());
toeCloseBtn.addEventListener("click", () => toggleToePreview(false));
toeConfirmInsertBtn.addEventListener(
	"click",
	() => void handleInsertTableOfEquations(),
);

primaryActionBtn.addEventListener("click", () => {
	if (activeTab === "paste") void handlePasteInsert();
	else if (activeTab === "equations") void handleNumberSelectedEquations();
	else void handleConvertMatches();
});

const onAutoNumChange = () => {
	if (activeTab === "equations") renderExistingEquationsList();
	else renderMatchList();
};
autonumEnabled.addEventListener("change", () => {
	autonumOptions.classList.toggle("hidden", !autonumEnabled.checked);
	onAutoNumChange();
});
autonumByChapter.addEventListener("change", onAutoNumChange);
autonumPrefix.addEventListener("input", onAutoNumChange);
autonumStart.addEventListener("input", onAutoNumChange);
autonumOverride.addEventListener("change", onAutoNumChange);

filterBar.addEventListener("click", (e) => {
	const btn = (e.target as HTMLElement).closest<HTMLButtonElement>(
		".filter-btn",
	);
	if (!btn || !btn.dataset.filter) return;
	setFilter(btn.dataset.filter as MatchFilter);
	renderMatchList();
});

selectAllBtn.addEventListener("click", () => {
	const currentFilter = getFilter();
	getRows().forEach((r) => {
		if (!r.previewError && matchesFilter(r, currentFilter)) r.checked = true;
	});
	renderMatchList();
});

selectNoneBtn.addEventListener("click", () => {
	const currentFilter = getFilter();
	getRows().forEach((r) => {
		if (matchesFilter(r, currentFilter)) r.checked = false;
	});
	renderMatchList();
});

clearResultsBtn.addEventListener("click", () => {
	if (activeTab === "paste") pasteInput.value = "";
	setRows([]);
	setFilter("all");
	hideBanner();
	renderMatchList();
});

eqSelectAllBtn.addEventListener("click", () => {
	existingEqRows.forEach((r) => {
		r.checked = true;
	});
	renderExistingEquationsList();
});

eqSelectNoneBtn.addEventListener("click", () => {
	existingEqRows.forEach((r) => {
		r.checked = false;
	});
	renderExistingEquationsList();
});

eqClearBtn.addEventListener("click", () => {
	existingEqRows = [];
	toggleToePreview(false);
	hideBanner();
	renderExistingEquationsList();
});

toggleLogBtn.addEventListener("click", () => {
	logExpanded = !logExpanded;
	toggleLogBtn.setAttribute("aria-expanded", String(logExpanded));
	logActions.classList.toggle("hidden", !logExpanded);
	logOutput.classList.toggle("hidden", !logExpanded);
});

feedbackBtn.addEventListener("click", () => {
	const theme = document.documentElement.dataset.theme ?? "light";
	const url = new URL(
		`feedback.html?theme=${encodeURIComponent(theme)}`,
		window.location.href,
	).toString();

	if (isWordHost && Office.context?.ui?.displayDialogAsync) {
		Office.context.ui.displayDialogAsync(
			url,
			{ height: 72, width: 48, displayInIframe: true },
			(asyncResult) => {
				if (asyncResult.status === Office.AsyncResultStatus.Failed) {
					logger.add(
						"INFO",
						`Dialog fallback (${asyncResult.error.message}); opening in window.`,
					);
					window.open(url, "_blank", "noopener,noreferrer");
				}
			},
		);
		return;
	}

	window.open(url, "_blank", "noopener,noreferrer");
});

Office.onReady((info) => {
	isWordHost = info.host === Office.HostType.Word;
	const { themeMode, bg } = applyOfficeTheme();
	if (isWordHost) {
		hostBadge.textContent = "Word Connected";
		hostBadge.className = "badge badge-connected";
		logger.add(
			"INFO",
			`Connected to Microsoft Word (theme=${themeMode}, bg=${bg}).`,
		);
	} else {
		hostBadge.textContent = "Browser Preview";
		hostBadge.className = "badge badge-muted";
		logger.add(
			"INFO",
			`Running in Browser Preview mode (theme=${themeMode}).`,
		);
	}
	setActiveTab("paste");
});
