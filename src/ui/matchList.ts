import {
	resolveEquationTags,
	type AutoNumberOptions,
} from "../latex/numbering";
import { renderPreviewMathML } from "../latex/omml";
import type { MatchLocation, ScannedMatch } from "../word/scan";

export type MatchFilter =
	| "all"
	| "errors"
	| "display"
	| "inline"
	| "code"
	| "notes";

export interface MatchRowState {
	scanned: ScannedMatch;
	checked: boolean;
	editing: boolean;
	previewMathml?: string;
	previewError?: string;
}

export function locationLabel(loc?: MatchLocation): string | null {
	if (loc === "footnote") return "Footnote";
	if (loc === "endnote") return "Endnote";
	if (loc === "header") return "Header";
	if (loc === "footer") return "Footer";
	return null;
}

export function matchesFilter(
	row: MatchRowState,
	filter: MatchFilter,
): boolean {
	switch (filter) {
		case "errors":
			return Boolean(row.previewError);
		case "display":
			return !row.previewError && row.scanned.match.displayMode;
		case "inline":
			return !row.previewError && !row.scanned.match.displayMode;
		case "code":
			return Boolean(row.scanned.inCodeBlock);
		case "notes":
			return Boolean(row.scanned.location && row.scanned.location !== "body");
		case "all":
		default:
			return true;
	}
}

export interface RenderMatchListParams {
	rows: MatchRowState[];
	filter: MatchFilter;
	activeRowId: string | null;
	isPasteTab: boolean;
	isWordHost: boolean;
	autoNumberOptions: AutoNumberOptions;
	elements: {
		section: HTMLElement;
		countEl: HTMLSpanElement;
		filterBar: HTMLDivElement;
		listEl: HTMLUListElement;
	};
	onJump: (row: MatchRowState) => void;
	onRerender: () => void;
	onUpdatePrimaryAction: () => void;
}

export function renderMatchListView(params: RenderMatchListParams): void {
	const {
		rows,
		filter,
		activeRowId,
		isPasteTab,
		isWordHost,
		autoNumberOptions,
		elements,
		onJump,
		onRerender,
		onUpdatePrimaryAction,
	} = params;

	if (rows.length === 0) {
		elements.section.classList.add("hidden");
		elements.listEl.innerHTML = "";
		onUpdatePrimaryAction();
		return;
	}

	elements.section.classList.remove("hidden");

	// Update filter chips + live counts
	const counts: Record<MatchFilter, number> = {
		all: rows.length,
		errors: rows.filter((r) => Boolean(r.previewError)).length,
		display: rows.filter((r) => !r.previewError && r.scanned.match.displayMode)
			.length,
		inline: rows.filter((r) => !r.previewError && !r.scanned.match.displayMode)
			.length,
		code: rows.filter((r) => Boolean(r.scanned.inCodeBlock)).length,
		notes: rows.filter((r) =>
			Boolean(r.scanned.location && r.scanned.location !== "body"),
		).length,
	};

	const labels: Record<MatchFilter, string> = {
		all: "All",
		errors: "Errors",
		display: "Display",
		inline: "Inline",
		code: "Code",
		notes: "Notes/H&F",
	};

	elements.filterBar
		.querySelectorAll<HTMLButtonElement>(".filter-btn")
		.forEach((btn) => {
			const f = btn.dataset.filter as MatchFilter;
			btn.textContent = `${labels[f]} (${counts[f]})`;
			btn.classList.toggle("active", f === filter);
			if (isPasteTab && (f === "code" || f === "notes")) {
				btn.classList.add("hidden");
			} else {
				btn.classList.remove("hidden");
			}
		});

	const validRows = rows.filter((r) => !r.previewError);
	const resolvedTags = resolveEquationTags(
		rows.map((r) => r.scanned.match),
		autoNumberOptions,
		rows.map((r) => r.scanned.chapter),
		rows.map((r) => r.checked && !r.previewError),
	);

	const errorCount = rows.length - validRows.length;
	elements.countEl.textContent =
		errorCount > 0
			? `${rows.length} found (${errorCount} error${errorCount > 1 ? "s" : ""})`
			: `${rows.length} equation${rows.length === 1 ? "" : "s"} found`;

	elements.listEl.innerHTML = "";
	let visibleCount = 0;
	const canJump = isWordHost && !isPasteTab;

	rows.forEach((row, index) => {
		if (!matchesFilter(row, filter)) return;
		visibleCount += 1;

		const li = document.createElement("li");
		const cardClasses = ["match-card"];
		if (row.previewError) cardClasses.push("has-error");
		if (row.scanned.id === activeRowId) cardClasses.push("is-active");
		li.className = cardClasses.join(" ");

		const top = document.createElement("div");
		top.className = "match-top";

		const checkLabel = document.createElement("label");
		checkLabel.className = "match-check";

		const checkbox = document.createElement("input");
		checkbox.type = "checkbox";
		checkbox.checked = row.checked;
		checkbox.disabled = Boolean(row.previewError);
		checkbox.addEventListener("change", () => {
			row.checked = checkbox.checked;
			onRerender();
		});

		const effectiveTag = resolvedTags[index];
		const badge = document.createElement("span");
		checkLabel.append(checkbox, badge);
		top.append(checkLabel);

		const topRight = document.createElement("div");
		topRight.className = "match-top-right";

		const locText = locationLabel(row.scanned.location);
		if (locText) {
			const locBadge = document.createElement("span");
			locBadge.className = "badge badge-muted";
			locBadge.textContent = locText;
			topRight.append(locBadge);
		}

		if (row.scanned.inCodeBlock) {
			const codeBadge = document.createElement("span");
			codeBadge.className = "badge badge-muted";
			codeBadge.textContent = "Code";
			topRight.append(codeBadge);
		}

		if (row.scanned.chapter) {
			const chBadge = document.createElement("span");
			chBadge.className = "badge badge-muted";
			chBadge.textContent = `Ch. ${row.scanned.chapter}`;
			topRight.append(chBadge);
		}

		if (canJump) {
			const jumpBtn = document.createElement("button");
			jumpBtn.type = "button";
			jumpBtn.className = "link-btn";
			jumpBtn.textContent = "Go to";
			jumpBtn.title = "Go to this equation in Word";
			jumpBtn.addEventListener("click", () => onJump(row));
			topRight.append(jumpBtn);
		}

		const editBtn = document.createElement("button");
		editBtn.type = "button";
		editBtn.className = "link-btn";
		editBtn.textContent = row.editing
			? "Done"
			: row.previewError
				? "Fix"
				: "Edit";
		editBtn.title = row.editing ? "Close editor" : "Edit LaTeX expression";
		editBtn.addEventListener("click", () => {
			row.editing = !row.editing;
			onRerender();
		});
		topRight.append(editBtn);

		top.append(topRight);
		li.append(top);

		const previewBox = document.createElement("div");
		const errBox = document.createElement("div");

		const syncCardPreview = () => {
			if (row.previewError) {
				badge.className = "badge badge-error";
				badge.textContent = "Syntax Error";
				li.classList.add("has-error");
				checkbox.disabled = true;
				checkbox.checked = false;
				row.checked = false;
				previewBox.className = "match-preview hidden";
				previewBox.innerHTML = "";
				errBox.className = "match-error";
				errBox.textContent = row.previewError;
			} else {
				li.classList.remove("has-error");
				checkbox.disabled = false;
				if (effectiveTag) {
					badge.className = "badge badge-numbered";
					badge.textContent = `Numbered (${effectiveTag})`;
				} else if (row.scanned.match.displayMode) {
					badge.className = "badge badge-display";
					badge.textContent = "Display";
				} else {
					badge.className = "badge badge-inline";
					badge.textContent = "Inline";
				}
				errBox.className = "match-error hidden";
				errBox.textContent = "";
				previewBox.className = canJump
					? "match-preview clickable"
					: "match-preview";
				previewBox.innerHTML = row.previewMathml ?? "";
			}
			onUpdatePrimaryAction();
		};

		if (canJump) {
			previewBox.title = "Click or press Enter to locate in Word";
			previewBox.tabIndex = 0;
			previewBox.setAttribute("role", "button");
			previewBox.addEventListener("click", () => onJump(row));
			previewBox.addEventListener("keydown", (e) => {
				if (e.key === "Enter" || e.key === " ") {
					e.preventDefault();
					onJump(row);
				}
			});
		}

		syncCardPreview();
		li.append(previewBox, errBox);

		if (row.editing) {
			const editor = document.createElement("textarea");
			editor.className = "card-editor";
			editor.rows = 2;
			editor.value = row.scanned.match.latex;
			editor.placeholder = "Edit LaTeX body…";
			editor.setAttribute("aria-label", "Edit LaTeX expression");
			editor.title = "Edit LaTeX (press Escape to finish)";
			editor.addEventListener("keydown", (e) => {
				if (e.key === "Escape") {
					e.preventDefault();
					row.editing = false;
					onRerender();
				}
			});
			editor.addEventListener("input", () => {
				const hadError = Boolean(row.previewError);
				row.scanned.match.latex = editor.value.trim();
				const updated = renderPreviewMathML(row.scanned.match);
				row.previewMathml = updated.mathml;
				row.previewError = updated.error;
				if (hadError && !updated.error) {
					row.checked = true;
					checkbox.checked = true;
				}
				syncCardPreview();
			});
			li.append(editor);
		} else {
			const rawLine = document.createElement("div");
			rawLine.className = "match-raw";
			rawLine.title = row.scanned.match.raw;
			rawLine.textContent = row.scanned.match.raw;
			li.append(rawLine);
		}

		elements.listEl.append(li);
	});

	if (visibleCount === 0) {
		const empty = document.createElement("li");
		empty.className = "filter-empty";
		empty.textContent = `No matches in "${filter}" filter.`;
		elements.listEl.append(empty);
	}

	onUpdatePrimaryAction();
}
