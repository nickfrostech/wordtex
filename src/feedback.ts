import "./style.css";

const GITHUB_ISSUES_URL = "https://github.com/nickfrostech/wordtex/issues/new";
const FEEDBACK_ENDPOINT = (import.meta.env.VITE_FEEDBACK_URL ?? "").trim();

// Apply theme passed from WordTeX task pane (?theme=light|darkgray|dark)
const params = new URLSearchParams(window.location.search);
const themeParam = params.get("theme");
if (
	themeParam === "light" ||
	themeParam === "darkgray" ||
	themeParam === "dark"
) {
	document.documentElement.dataset.theme = themeParam;
} else if (window.matchMedia?.("(prefers-color-scheme: dark)").matches) {
	document.documentElement.dataset.theme = "dark";
}

const form = document.getElementById("feedback-form") as HTMLFormElement;
const categoryEl = document.getElementById("fb-category") as HTMLSelectElement;
const titleEl = document.getElementById("fb-title") as HTMLInputElement;
const detailsEl = document.getElementById("fb-details") as HTMLTextAreaElement;
const latexEl = document.getElementById("fb-latex") as HTMLTextAreaElement;
const emailEl = document.getElementById("fb-email") as HTMLInputElement;
const honeypotEl = document.getElementById("fb-website") as HTMLInputElement;
const submitBtn = document.getElementById("fb-submit-btn") as HTMLButtonElement;
const copyBtn = document.getElementById("fb-copy-btn") as HTMLButtonElement;
const bannerEl = document.getElementById("fb-banner") as HTMLDivElement;

const CAT_NAMES: Record<string, string> = {
	bug: "Bug Report",
	latex: "LaTeX / Equation Issue",
	feature: "Feature Request",
	general: "General Feedback",
};

function showBanner(kind: "info" | "success" | "error", msg: string): void {
	bannerEl.className = `banner banner-${kind}`;
	bannerEl.textContent = msg;
}

function buildReportMarkdown(): { title: string; body: string; label: string } {
	const cat = categoryEl.value;
	const labelMap: Record<string, string> = {
		bug: "bug",
		latex: "bug",
		feature: "enhancement",
		general: "feedback",
	};

	const summary = titleEl.value.trim();
	const details = detailsEl.value.trim();
	const latex = latexEl.value.trim();
	const email = emailEl.value.trim();

	const sections = [
		`### Category\n${CAT_NAMES[cat] ?? cat}`,
		`### Details\n${details}`,
	];

	if (latex) {
		sections.push(`### Sample LaTeX\n\`\`\`latex\n${latex}\n\`\`\``);
	}
	if (email) {
		sections.push(`### Contact\n${email}`);
	}

	return {
		title: `[${CAT_NAMES[cat] ?? "Feedback"}] ${summary}`,
		body: sections.join("\n\n"),
		label: labelMap[cat] ?? "feedback",
	};
}

form.addEventListener("submit", async (e) => {
	e.preventDefault();
	if (!form.reportValidity()) return;

	// If Apps Script endpoint isn't configured yet, fall back to pre-filled GitHub Issue
	if (!FEEDBACK_ENDPOINT) {
		const { title, body, label } = buildReportMarkdown();
		const url =
			`${GITHUB_ISSUES_URL}?title=${encodeURIComponent(title)}` +
			`&body=${encodeURIComponent(body)}` +
			`&labels=${encodeURIComponent(label)}`;
		window.open(url, "_blank", "noopener,noreferrer");
		showBanner(
			"info",
			"Feedback endpoint not configured yet—opened a pre-filled GitHub Issue instead.",
		);
		return;
	}

	submitBtn.disabled = true;
	submitBtn.textContent = "Sending…";
	bannerEl.className = "banner hidden";

	const payload = {
		category: CAT_NAMES[categoryEl.value] ?? categoryEl.value,
		summary: titleEl.value.trim(),
		details: detailsEl.value.trim(),
		latex: latexEl.value.trim(),
		email: emailEl.value.trim(),
		website: honeypotEl.value,
		userAgent: navigator.userAgent,
	};

	try {
		// Use text/plain to avoid CORS preflight OPTIONS with Google Apps Script
		const res = await fetch(FEEDBACK_ENDPOINT, {
			method: "POST",
			headers: { "Content-Type": "text/plain;charset=utf-8" },
			body: JSON.stringify(payload),
		});

		const text = await res.text();
		let parsed: { ok?: boolean; error?: string } | null = null;
		try {
			parsed = JSON.parse(text);
		} catch {
			// Apps Script may redirect; treat 2xx as success
		}

		if (!res.ok || (parsed && parsed.ok === false)) {
			throw new Error(parsed?.error ?? `Server returned ${res.status}`);
		}

		form.reset();
		showBanner(
			"success",
			"Thank you! Your feedback has been sent directly to the creator.",
		);
	} catch (err) {
		const msg = err instanceof Error ? err.message : String(err);
		showBanner(
			"error",
			`Could not send feedback (${msg}). You can click Copy Report or email nb.nicholasbenson@gmail.com.`,
		);
	} finally {
		submitBtn.disabled = false;
		submitBtn.textContent = "Send Feedback";
	}
});

copyBtn.addEventListener("click", async () => {
	if (!titleEl.value.trim() && !detailsEl.value.trim()) {
		showBanner("info", "Enter a summary or details first to copy a report.");
		return;
	}
	const { title, body } = buildReportMarkdown();
	const fullText = `# ${title}\n\n${body}`;

	try {
		await navigator.clipboard.writeText(fullText);
		showBanner("success", "Feedback report copied to clipboard.");
	} catch {
		const tmp = document.createElement("textarea");
		tmp.value = fullText;
		tmp.style.position = "fixed";
		tmp.style.opacity = "0";
		document.body.append(tmp);
		tmp.select();
		document.execCommand("copy");
		tmp.remove();
		showBanner("success", "Feedback report copied to clipboard.");
	}
});
