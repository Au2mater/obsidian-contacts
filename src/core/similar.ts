import { fold, words } from "./normalize";

/** A note's name and aliases, as the metadata cache has them. */
export interface NamedNote {
	path: string;
	basename: string;
	aliases: string[];
}

export type SimilarKind = "name" | "alias" | "words";

export interface Similar {
	path: string;
	kind: SimilarKind;
	/** The note's name or alias that matched. */
	matched: string;
}

/** A note with its name and aliases folded once, so each keypress only compares strings. */
export interface PreparedNote {
	path: string;
	fields: { text: string; folded: string; words: string[]; alias: boolean }[];
}

export function prepareNote(n: NamedNote): PreparedNote {
	return {
		path: n.path,
		fields: [n.basename, ...n.aliases].map((text, i) => {
			const folded = fold(text);
			return { text, folded, words: words(folded), alias: i > 0 };
		}),
	};
}

export function prepareNotes(notes: NamedNote[]): PreparedNote[] {
	return notes.map(prepareNote);
}

/**
 * The note that a typed name most likely means: one with exactly that name, then one with exactly
 * that alias, then, for two or more typed words, one whose name or an alias has every typed word as a
 * whole word in the same order ("Mette Hansen" → "Mette Lund Hansen").
 */
export function findSimilarNote(name: string, notes: Iterable<PreparedNote>): Similar | undefined {
	const q = fold(name);
	const qWords = words(q);
	if (!qWords.length) return undefined;
	let alias: Similar | undefined;
	let partial: Similar | undefined;
	for (const n of notes) {
		for (const f of n.fields) {
			if (f.folded === q) {
				if (!f.alias) return { path: n.path, kind: "name", matched: f.text };
				alias ??= { path: n.path, kind: "alias", matched: f.text };
			} else if (!partial && qWords.length >= 2 && wordsInOrder(f.words, qWords)) {
				partial = { path: n.path, kind: "words", matched: f.text };
			}
		}
	}
	return alias ?? partial;
}

/** Every query word equals a word of the field, in order; other words may sit between them. */
function wordsInOrder(fieldWords: string[], qWords: string[]): boolean {
	let i = 0;
	for (const qw of qWords) {
		while (i < fieldWords.length && fieldWords[i] !== qw) i++;
		if (i === fieldWords.length) return false;
		i++;
	}
	return true;
}
