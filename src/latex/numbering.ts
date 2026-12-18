import type { LatexMatch } from "./scanner";

export interface AutoNumberOptions {
	enabled: boolean;
	byChapter?: boolean;
	prefix?: string;
	startNumber?: number;
	overrideExisting?: boolean;
}

/**
 * Resolve the effective equation number tag for each match based on explicit
 * tags, optional detected chapter numbers, and auto-numbering settings.
 * Pass `eligible` to skip unchecked or syntax-error items from consuming numbers.
 */
export function resolveEquationTags(
	matches: LatexMatch[],
	options: AutoNumberOptions,
	chapters?: Array<string | undefined>,
	eligible?: boolean[],
): Array<string | undefined> {
	const prefix = options.prefix ?? "";
	const startNum = options.startNumber ?? 1;
	const counters = new Map<string, number>();

	return matches.map((match, idx) => {
		if (eligible && !eligible[idx]) {
			return undefined;
		}

		if (!options.enabled) {
			return match.tag;
		}

		if (!match.displayMode && !match.tag) {
			return undefined;
		}

		if (match.tag && !options.overrideExisting) {
			return match.tag;
		}

		const chapter = options.byChapter ? chapters?.[idx] : undefined;
		const bucketKey = chapter ?? "__default__";
		const nextCount = counters.get(bucketKey) ?? startNum;
		counters.set(bucketKey, nextCount + 1);

		if (chapter) {
			return `${prefix}${chapter}.${nextCount}`;
		}
		return `${prefix}${nextCount}`;
	});
}
