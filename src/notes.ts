import { App, normalizePath, TFile, TFolder } from "obsidian";
import { fold, safeFileName } from "./core/normalize";
import type { NamedNote } from "./core/similar";
import type { Person, PersonNote } from "./core/types";

const asList = (v: unknown): string[] =>
	(Array.isArray(v) ? v : typeof v === "string" ? v.split(",") : [])
		.map((x) => String(x).trim())
		.filter(Boolean);

/**
 * Read the notes in the people folder (and its subfolders) from the metadata cache.
 * Walks only that folder, never the whole vault, and reads no file contents.
 */
export function readPersonNotes(app: App, folder: string): PersonNote[] {
	const root = folder ? app.vault.getFolderByPath(normalizePath(folder)) : app.vault.getRoot();
	const notes: PersonNote[] = [];
	if (!root) return notes;
	// At the vault root, only top-level notes count; a named folder includes its subfolders.
	const stack: TFolder[] = [root];
	while (stack.length) {
		const dir = stack.pop()!;
		for (const child of dir.children) {
			if (child instanceof TFolder) {
				if (folder) stack.push(child);
			} else if (child instanceof TFile && child.extension === "md") {
				notes.push(toPersonNote(app, child));
			}
		}
	}
	return notes;
}

export const inFolder = (path: string, folder: string) => (folder ? path.startsWith(normalizePath(folder) + "/") : !path.includes("/"));

/**
 * The note a link to `name` would open, when it is outside the people folder: an existing note for
 * that person kept somewhere else. Uses Obsidian's own link resolution and reads only the cache.
 */
export function findNoteElsewhere(app: App, name: string, folder: string): PersonNote | null {
	const linkName = safeFileName(name);
	if (!linkName) return null;
	const file = app.metadataCache.getFirstLinkpathDest(linkName, "");
	if (!file || file.extension !== "md" || inFolder(file.path, folder)) return null;
	return toPersonNote(app, file);
}

/**
 * The name and aliases of every note outside the people folder. Reads only the metadata cache.
 * Notes inside the folder are people already.
 */
export function notesOutside(app: App, folder: string): NamedNote[] {
	return app.vault
		.getMarkdownFiles()
		.filter((file) => !inFolder(file.path, folder))
		.map((file) => namedNote(app, file));
}

export function namedNote(app: App, file: TFile): NamedNote {
	const fm = app.metadataCache.getFileCache(file)?.frontmatter;
	return { path: file.path, basename: file.basename, aliases: fm ? asList(fm.aliases ?? fm.alias) : [] };
}

/** Add `alias` to a note's `aliases:` unless it is the note's name or already there. */
export async function addAlias(app: App, file: TFile, alias: string): Promise<void> {
	if (fold(alias) === fold(file.basename)) return;
	await app.fileManager.processFrontMatter(file, (fm: Record<string, unknown>) => {
		const aliases = asList(fm.aliases ?? fm.alias);
		if (aliases.some((a) => fold(a) === fold(alias))) return;
		fm.aliases = [...aliases, alias];
		delete fm.alias;
	});
}

/** Move a person note into the people folder. Obsidian's rename keeps every link to it working. */
export async function moveToPeopleFolder(app: App, folder: string, path: string): Promise<TFile> {
	const file = app.vault.getFileByPath(path);
	if (!file) throw new Error(`${path} no longer exists.`);
	await ensureFolder(app, folder);
	const target = normalizePath(folder ? `${folder}/${file.name}` : file.name);
	if (app.vault.getAbstractFileByPath(target)) throw new Error(`${target} already exists.`);
	await app.fileManager.renameFile(file, target);
	return file;
}

/** Fill in the frontmatter fields a person note is missing (email, company, role, nickname). Returns what was added. */
export async function addContactDetails(app: App, file: TFile, person: Person): Promise<string[]> {
	const added: string[] = [];
	await app.fileManager.processFrontMatter(file, (fm: Record<string, unknown>) => {
		const has = (key: string) => asList(fm[key]).length > 0;
		if (person.email && !has("email") && !has("emails")) {
			fm.email = person.email;
			added.push("email");
		}
		if (person.company && !has("company")) {
			fm.company = person.company;
			added.push("company");
		}
		if (person.title && !has("role")) {
			fm.role = person.title;
			added.push("role");
		}
		const nickname = person.contact?.nickname;
		if (nickname) {
			const aliases = asList(fm.aliases ?? fm.alias);
			if (!aliases.some((a) => a.toLowerCase() === nickname.toLowerCase())) {
				fm.aliases = [...aliases, nickname];
				// The values of a legacy `alias:` key now live in `aliases:`.
				delete fm.alias;
				added.push("nickname");
			}
		}
	});
	return added;
}

function toPersonNote(app: App, file: TFile): PersonNote {
	const fm = app.metadataCache.getFileCache(file)?.frontmatter ?? {};
	return {
		path: file.path,
		basename: file.basename,
		aliases: asList(fm.aliases ?? fm.alias),
		emails: asList(fm.email ?? fm.emails).map((e) => e.toLowerCase()),
		company: typeof fm.company === "string" ? fm.company : undefined,
	};
}

/** Return the person's note, creating a minimal one if it does not exist yet. */
export async function ensurePersonNote(app: App, folder: string, person: Person): Promise<TFile> {
	if (person.path) {
		const existing = app.vault.getAbstractFileByPath(person.path);
		if (existing instanceof TFile) return existing;
	}
	await ensureFolder(app, folder);

	const base = safeFileName(person.name) || "Unnamed";
	const candidates = [base];
	if (person.company) candidates.push(`${base} (${safeFileName(person.company)})`);
	if (person.email) candidates.push(`${base} (${safeFileName(person.email)})`);

	for (const name of candidates) {
		const path = normalizePath(folder ? `${folder}/${name}.md` : `${name}.md`);
		const file = app.vault.getAbstractFileByPath(path);
		if (!file) return createNote(app, path, person);
		// Same name already taken: reuse it if it is this person (or has no email to say otherwise).
		if (file instanceof TFile && isSamePerson(app, file, person)) return file;
	}
	// Every candidate is taken by someone else: number it.
	for (let i = 2; ; i++) {
		const path = normalizePath(folder ? `${folder}/${base} ${i}.md` : `${base} ${i}.md`);
		if (!app.vault.getAbstractFileByPath(path)) return createNote(app, path, person);
	}
}

function isSamePerson(app: App, file: TFile, person: Person): boolean {
	const fm = app.metadataCache.getFileCache(file)?.frontmatter ?? {};
	const emails = asList(fm.email ?? fm.emails).map((e) => e.toLowerCase());
	if (!emails.length) return true;
	const mine = (person.contact?.emails ?? (person.email ? [person.email] : [])).map((e) => e.toLowerCase());
	return mine.some((e) => emails.includes(e));
}

async function createNote(app: App, path: string, person: Person): Promise<TFile> {
	const file = await app.vault.create(path, "");
	await app.fileManager.processFrontMatter(file, (fm: Record<string, unknown>) => {
		if (person.aliases.length) fm.aliases = person.aliases;
		if (person.email) fm.email = person.email;
		if (person.company) fm.company = person.company;
		if (person.title) fm.role = person.title;
	});
	return file;
}

export async function ensureFolder(app: App, folder: string): Promise<void> {
	if (!folder) return;
	const path = normalizePath(folder);
	const existing = app.vault.getAbstractFileByPath(path);
	if (existing instanceof TFolder) return;
	try {
		await app.vault.createFolder(path);
	} catch {
		// Created concurrently, or a file is in the way; vault.create will report the real problem.
	}
}
