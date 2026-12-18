export type LogLevel = "INFO" | "OK" | "ERR";

export interface ActivityLogger {
	add: (level: LogLevel, message: string) => void;
	copyAll: () => Promise<void>;
	clear: () => void;
}

export function createActivityLogger(elements: {
	countEl: HTMLElement;
	outputEl: HTMLPreElement;
	copyBtn: HTMLButtonElement;
	clearBtn: HTMLButtonElement;
}): ActivityLogger {
	const entries: string[] = [];

	const add = (level: LogLevel, message: string) => {
		const time = new Date().toLocaleTimeString([], {
			hour12: false,
			hour: "2-digit",
			minute: "2-digit",
			second: "2-digit",
		});
		const line = `[${time}] ${level.padEnd(4)} ${message}`;
		entries.push(line);
		if (entries.length > 400) {
			entries.shift();
		}

		elements.countEl.textContent = String(entries.length);
		elements.outputEl.textContent = entries.join("\n");
		elements.outputEl.scrollTop = elements.outputEl.scrollHeight;

		if (level === "ERR") {
			console.error("[WordTeX]", message);
		} else {
			console.log("[WordTeX]", message);
		}
	};

	const copyAll = async () => {
		const text = entries.join("\n");
		if (!text) return;

		try {
			if (navigator.clipboard?.writeText) {
				await navigator.clipboard.writeText(text);
			} else {
				throw new Error("Clipboard API unavailable");
			}
		} catch {
			const tmp = document.createElement("textarea");
			tmp.value = text;
			tmp.style.position = "fixed";
			tmp.style.opacity = "0";
			document.body.append(tmp);
			tmp.select();
			document.execCommand("copy");
			tmp.remove();
		}

		const prev = elements.copyBtn.textContent;
		elements.copyBtn.textContent = "Copied!";
		setTimeout(() => {
			elements.copyBtn.textContent = prev;
		}, 1400);
	};

	const clear = () => {
		entries.length = 0;
		elements.countEl.textContent = "0";
		elements.outputEl.textContent = "No activity yet.";
	};

	elements.copyBtn.addEventListener("click", () => void copyAll());
	elements.clearBtn.addEventListener("click", () => clear());

	return { add, copyAll, clear };
}
