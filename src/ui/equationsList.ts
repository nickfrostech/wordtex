import type { AutoNumberOptions } from "../latex/numbering";
import {
	resolveExistingEquationTags,
	type ExistingEquation,
} from "../word/equations";

export interface ExistingEqRowState {
	equation: ExistingEquation;
	checked: boolean;
}

export interface RenderExistingEquationsParams {
	rows: ExistingEqRowState[];
	activeRowId: string | null;
	isWordHost: boolean;
	autoNumberOptions: AutoNumberOptions;
	elements: {
		section: HTMLElement;
		countEl: HTMLSpanElement;
		listEl: HTMLUListElement;
	};
	onJump: (equation: ExistingEquation) => void;
	onRerender: () => void;
	onUpdatePrimaryAction: () => void;
}

export function renderExistingEquationsView(
	params: RenderExistingEquationsParams,
): void {
	const {
		rows,
		activeRowId,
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
	const proposedTags = resolveExistingEquationTags(
		rows.map((r) => r.equation),
		rows.map((r) => r.checked),
		{ ...autoNumberOptions, enabled: true },
	);

	elements.countEl.textContent = `${rows.length} native display equation${rows.length === 1 ? "" : "s"}`;
	elements.listEl.innerHTML = "";

	rows.forEach((row, idx) => {
		const eq = row.equation;
		const li = document.createElement("li");
		li.className =
			eq.id === activeRowId ? "match-card is-active" : "match-card";

		const top = document.createElement("div");
		top.className = "match-top";

		const checkLabel = document.createElement("label");
		checkLabel.className = "match-check";

		const checkbox = document.createElement("input");
		checkbox.type = "checkbox";
		checkbox.checked = row.checked;
		checkbox.addEventListener("change", () => {
			row.checked = checkbox.checked;
			onRerender();
		});

		const proposed = proposedTags[idx];
		const badge = document.createElement("span");
		if (proposed) {
			badge.className = "badge badge-numbered";
			badge.textContent =
				eq.currentTag && eq.currentTag !== proposed
					? `(${eq.currentTag}) → (${proposed})`
					: `(${proposed})`;
		} else if (eq.currentTag) {
			badge.className = "badge badge-display";
			badge.textContent = `(${eq.currentTag})`;
		} else {
			badge.className = "badge badge-muted";
			badge.textContent = "Unnumbered";
		}

		checkLabel.append(checkbox, badge);
		top.append(checkLabel);

		const topRight = document.createElement("div");
		topRight.className = "match-top-right";

		if (eq.chapter) {
			const chBadge = document.createElement("span");
			chBadge.className = "badge badge-muted";
			chBadge.textContent = `Ch. ${eq.chapter}`;
			topRight.append(chBadge);
		}

		if (isWordHost) {
			const jumpBtn = document.createElement("button");
			jumpBtn.type = "button";
			jumpBtn.className = "link-btn";
			jumpBtn.textContent = "Go to";
			jumpBtn.title = "Go to this equation in Word";
			jumpBtn.addEventListener("click", () => onJump(eq));
			topRight.append(jumpBtn);
		}

		top.append(topRight);
		li.append(top);

		const preview = document.createElement("div");
		preview.className = "eq-text-preview";
		preview.textContent = eq.previewText;
		preview.title = "Click or press Enter to locate in Word";
		if (isWordHost) {
			preview.tabIndex = 0;
			preview.setAttribute("role", "button");
			preview.addEventListener("click", () => onJump(eq));
			preview.addEventListener("keydown", (e) => {
				if (e.key === "Enter" || e.key === " ") {
					e.preventDefault();
					onJump(eq);
				}
			});
		}
		li.append(preview);

		elements.listEl.append(li);
	});

	onUpdatePrimaryAction();
}
