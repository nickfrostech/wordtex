import assert from "node:assert/strict";
import test from "node:test";
import { resolveEquationTags } from "./numbering.ts";
import {
	buildRichTextWithEquationsOoxml,
	latexToOoxml,
	renderPreviewMathML,
} from "./omml.ts";
import { findLatexMatches } from "./scanner.ts";

test("detects all 5 delimiter types", () => {
	const doc = [
		"Inline $a^2 + b^2 = c^2$ and \\(x_1 + x_2\\).",
		"Display $$\\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}$$",
		"Bracket \\[\\int_0^1 x^2 \\, dx = \\frac{1}{3}\\]",
		"\\begin{equation}E = mc^2 \\tag{1}\\end{equation}",
		"\\begin{align*}a &= b \\\\ c &= d\\end{align*}",
	].join("\n");

	const matches = findLatexMatches(doc);
	assert.equal(matches.length, 6);

	assert.equal(matches[0].delimiter, "inline-dollar");
	assert.equal(matches[0].displayMode, false);
	assert.equal(matches[0].latex, "a^2 + b^2 = c^2");

	assert.equal(matches[1].delimiter, "inline-paren");
	assert.equal(matches[1].displayMode, false);
	assert.equal(matches[1].latex, "x_1 + x_2");

	assert.equal(matches[2].delimiter, "display-dollar");
	assert.equal(matches[2].displayMode, true);

	assert.equal(matches[3].delimiter, "display-bracket");
	assert.equal(matches[3].displayMode, true);

	assert.equal(matches[4].delimiter, "environment");
	assert.equal(matches[4].environment, "equation");
	assert.equal(matches[4].displayMode, true);
	assert.equal(matches[4].tag, "1");
	assert.equal(matches[4].latex, "E = mc^2");
});

test("detects align* environment normalized to aligned", () => {
	const matches = findLatexMatches(
		"\\begin{align*}a &= b \\\\ c &= d\\end{align*}",
	);
	assert.equal(matches.length, 1);
	assert.equal(matches[0].delimiter, "environment");
	assert.equal(matches[0].environment, "align*");
	assert.match(matches[0].latex, /^\\begin\{aligned\}/);
});

test("currency and spreadsheet guard ignores prices/Excel but keeps math", () => {
	const samples = [
		"The total is $50.",
		"It costs $10 to $20 per unit.",
		"Range is $10-$20 or $50/$100.",
		"Budget is $1,200.50$ this quarter.",
		"Escaped \\$x + y\\$ is not math.",
		"Formula: =SUM($A$1:$A$10) and $B$2.",
	];
	for (const s of samples) {
		assert.deepEqual(findLatexMatches(s), [], `Expected no match for: ${s}`);
	}

	const mixed = "The item costs $50, where $S$= a constant and $x = 1$.";
	const matches = findLatexMatches(mixed);
	assert.equal(matches.length, 2);
	assert.equal(matches[0].latex, "S");
	assert.equal(matches[1].latex, "x = 1");
});

test("extracts \\tag{}, \\tag*{}, and Word-style #() tags and strips outer parens", () => {
	const m1 = findLatexMatches("$$E = mc^2 \\tag{(3.1)}$$")[0];
	assert.equal(m1.latex, "E = mc^2");
	assert.equal(m1.tag, "3.1");

	const m2 = findLatexMatches("$$F = ma #(2)$$")[0];
	assert.equal(m2.latex, "F = ma");
	assert.equal(m2.tag, "2");

	const m3 = findLatexMatches("$a = b #(A1)$")[0];
	assert.equal(m3.latex, "a = b");
	assert.equal(m3.tag, "A1");
	assert.equal(m3.displayMode, true);
});

test("resolveEquationTags handles prefix, startNumber, chapters, override, and eligible", () => {
	const matches = findLatexMatches(
		"Inline $x$, display $$a=1$$, tagged $$b=2 \\tag{9}$$, display $$c=3$$",
	);
	assert.deepEqual(
		resolveEquationTags(matches, {
			enabled: true,
			prefix: "3.",
			startNumber: 1,
			overrideExisting: false,
		}),
		[undefined, "3.1", "9", "3.2"],
	);
	assert.deepEqual(
		resolveEquationTags(matches, {
			enabled: true,
			prefix: "3.",
			startNumber: 1,
			overrideExisting: true,
		}),
		[undefined, "3.1", "3.2", "3.3"],
	);
	assert.deepEqual(
		resolveEquationTags(
			matches,
			{ enabled: true, byChapter: true, startNumber: 1, overrideExisting: true },
			["1", "1", "2", "2"],
		),
		[undefined, "1.1", "2.1", "2.2"],
	);
	assert.deepEqual(
		resolveEquationTags(
			matches,
			{ enabled: true, byChapter: true, startNumber: 1, overrideExisting: true },
			["7", "7", "7", "7"],
			[false, false, true, true],
		),
		[undefined, undefined, "7.1", "7.2"],
	);
});

test("latexToOoxml produces valid inline, display, numbered, and XML-escaped OOXML", () => {
	const [inlineMatch, displayMatch, numberedMatch] = findLatexMatches(
		"$x^2$ $$\\frac{a}{b}$$ $$E = mc^2 #(1&2)$$",
	);

	const inlineXml = latexToOoxml(inlineMatch);
	assert.match(inlineXml, /<w:body><w:p><m:oMath>/);
	assert.doesNotMatch(inlineXml, /<m:oMathPara>/);

	const displayXml = latexToOoxml(displayMatch);
	assert.match(displayXml, /<w:body><w:p><m:oMathPara><m:oMath>/);
	assert.doesNotMatch(displayXml, /<m:eqArr>/);

	const numberedXml = latexToOoxml(numberedMatch);
	assert.match(
		numberedXml,
		/<m:oMathPara><m:oMath><m:eqArr><m:eqArrPr><m:maxDist m:val="1"\/><\/m:eqArrPr><m:e>/,
	);
	assert.match(
		numberedXml,
		/<m:r><m:t>#<\/m:t><\/m:r><m:d><m:e><m:r><m:t>1&amp;2<\/m:t><\/m:r><\/m:e><\/m:d>/,
	);
});

test("regression suite from wordTeX_test.docx and Word AutoCorrect", () => {
	// Shift+Enter (\u000b) inside align environment
	const shiftEnter = findLatexMatches(
		"\\begin{align} a &= b + c \\\\\u000bd &= e + f \\end{align}",
	)[0];
	assert.equal(renderPreviewMathML(shiftEnter).error, undefined);

	// Word AutoCorrect curly apostrophe and en-dash
	const smartChars = findLatexMatches("$f\u2019(x) = a \u2013 b$")[0];
	assert.equal(smartChars.latex, "f'(x) = a - b");
	assert.equal(renderPreviewMathML(smartChars).error, undefined);

	// \label{eq:newton} stripped
	const labeled = findLatexMatches(
		"\\begin{equation} F = ma \\label{eq:newton} \\end{equation}",
	)[0];
	assert.equal(labeled.latex, "F = ma");

	// Stray $$ must NOT swallow next paragraph
	const stray = findLatexMatches(
		"$$x^2 + y^2 with no closer in this paragraph.\nEXPECTED: must not match closing $$",
	);
	assert.equal(stray.length, 0);

	// Valid multi-paragraph $$...$$ where $$ sits alone on open/close lines
	const multi = findLatexMatches("$$\n\\int_0^1 x^2 \\, dx\n= \\frac{1}{3}\n$$");
	assert.equal(multi.length, 1);

	// Unknown commands & % comments flagged cleanly without \u0332
	const usepkg = renderPreviewMathML(
		findLatexMatches("$$\\usepackage{amsmath} x^2$$")[0],
	);
	assert.match(usepkg.error ?? "", /Unknown LaTeX command: \\usepackage/);

	const undef = renderPreviewMathML(
		findLatexMatches("$$\\undefinedcommand{x} + \\anotherfake$$")[0],
	);
	assert.match(
		undef.error ?? "",
		/Unknown LaTeX command: \\undefinedcommand, \\anotherfake/,
	);

	const comment = renderPreviewMathML(
		findLatexMatches("$$x^2 % comment + y^2$$")[0],
	);
	assert.ok(comment.error && !comment.error.includes("\u0332"));

	// \begin{cases} with x < 0 must escape `<` inside <m:t>
	const casesMatch = findLatexMatches(
		"$$f(x) = \\begin{cases} x^2 & \\text{if } x \\ge 0 \\\\ -x & \\text{if } x < 0 \\end{cases}$$",
	)[0];
	const casesXml = latexToOoxml(casesMatch, "2.9");
	assert.match(casesXml, /x&lt;0/);
	assert.doesNotMatch(casesXml, /<m:t[^>]*>[^<]*<[^/]/);

	// \ce{2H2 + O2 -> 2H2O} must not leave empty <m:e/> boxes or m:val="undefined"
	const chemMatch = findLatexMatches("$$\\ce{2H2 + O2 -> 2H2O}$$")[0];
	const chemXml = latexToOoxml(chemMatch, "7.1");
	assert.doesNotMatch(chemXml, /<m:e\s*\/>(?=<m:sub)/);
	assert.doesNotMatch(chemXml, /m:val="undefined"/);

	// Paste tab mixed text + inline + display + bookmark OOXML builder
	const pasteSrc = "Let $a=1$ be given.\n$$E = mc^2$$\nDone.";
	const pasteMatches = findLatexMatches(pasteSrc);
	const richXml = buildRichTextWithEquationsOoxml(
		pasteSrc,
		pasteMatches.map((m, i) => ({
			match: m,
			tag: i === 1 ? "1.1" : undefined,
			bookmarkName: i === 1 ? "wordtex_eq_1_1" : undefined,
		})),
	);
	assert.match(richXml, /Let /);
	assert.match(richXml, /<m:oMath>/);
	assert.match(richXml, /<w:bookmarkStart[^>]*w:name="wordtex_eq_1_1"/);
	assert.match(richXml, /Done\./);
});
