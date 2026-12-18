function hexLuminance(hex: string): number | null {
	const clean = hex.trim().replace(/^#/, "");
	let r: number;
	let g: number;
	let b: number;
	if (clean.length === 3) {
		r = Number.parseInt(clean[0] + clean[0], 16);
		g = Number.parseInt(clean[1] + clean[1], 16);
		b = Number.parseInt(clean[2] + clean[2], 16);
	} else if (clean.length === 6) {
		r = Number.parseInt(clean.slice(0, 2), 16);
		g = Number.parseInt(clean.slice(2, 4), 16);
		b = Number.parseInt(clean.slice(4, 6), 16);
	} else {
		return null;
	}
	if ([r, g, b].some((n) => Number.isNaN(n))) return null;
	return 0.299 * r + 0.587 * g + 0.114 * b;
}

/**
 * Sync the task pane theme with Microsoft Word's active Office theme
 * (White, Colorful, Dark Gray, Black), falling back to OS color scheme in browser.
 */
export function applyOfficeTheme(): { themeMode: string; bg: string } {
	const root = document.documentElement;
	const officeTheme =
		typeof Office !== "undefined" ? Office.context?.officeTheme : undefined;

	root.style.removeProperty("--bg");
	root.style.removeProperty("--footer-bg");
	root.style.removeProperty("--text");
	root.style.removeProperty("--surface");

	if (officeTheme?.bodyBackgroundColor) {
		const lum = hexLuminance(officeTheme.bodyBackgroundColor);
		let themeMode = "light";
		if (lum !== null && lum < 60) {
			themeMode = "dark";
		} else if (lum !== null && lum < 170) {
			themeMode = "darkgray";
		}
		root.dataset.theme = themeMode;
		root.style.setProperty("--bg", officeTheme.bodyBackgroundColor);
		root.style.setProperty("--footer-bg", officeTheme.bodyBackgroundColor);
		if (officeTheme.bodyForegroundColor) {
			root.style.setProperty("--text", officeTheme.bodyForegroundColor);
		}
		return { themeMode, bg: officeTheme.bodyBackgroundColor };
	}

	const prefersDark = window.matchMedia?.("(prefers-color-scheme: dark)");
	const themeMode = prefersDark?.matches ? "dark" : "light";
	root.dataset.theme = themeMode;
	return { themeMode, bg: "os-default" };
}
