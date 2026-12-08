import {
	Editor,
	EditorPosition,
	EditorSuggest,
	EditorSuggestContext,
	EditorSuggestTriggerInfo,
	Notice,
	TAbstractFile,
	TFile,
	TFolder,
} from "obsidian";
import { fold, safeFileName } from "./core/normalize";
import type { Match, SearchOptions } from "./core/people";
import { detectTrigger, newContactName, trailingClose, TriggerMode } from "./core/trigger";
import type ContactLinksPlugin from "./main";
import { ExistingNoteModal, Resolution } from "./existingNote";
import { findSimilarNote, PreparedNote, prepareNote, Similar } from "./core/similar";
import { addAlias, ensurePersonNote, findNoteElsewhere, inFolder, moveToPeopleFolder, namedNote, notesOutside } from "./notes";

const SEARCH: Record<TriggerMode, SearchOptions> = {
	// Inside [[ ]] other notes compete for the same text, so only offer clear name or alias matches.
	link: { initials: false, email: false, minScore: 70 },
	mention: { initials: true, email: true },
	// Plain words are noisy: only strong prefix matches.
	bare: { initials: false, email: false, minScore: 80 },
};

/** The last row after `@`: create a person note for a name with no contact yet. */
interface NewContact {
	create: string;
	/** An existing note outside the people folder that this name likely means: picking the row asks what to do with it. */
	existing?: Similar;
}
type Item = Match | NewContact;
const isNew = (item: Item): item is NewContact => "create" in item;

export class PeopleSuggest extends EditorSuggest<Item> {
	private mode: TriggerMode = "mention";
	/** Names and aliases of notes outside the people folder by path: read on first use, then kept current note by note. */
	private outside: { folder: string; notes: Map<string, PreparedNote> } | null = null;
	private results: Item[] = [];
	/** Trigger position the user dismissed with Esc; we stay quiet there until the trigger changes. */
	private dismissed: string | null = null;

	constructor(private plugin: ContactLinksPlugin) {
		super(plugin.app);
		// Update one entry per change, so typing (which changes the open note) never rereads the whole vault.
		const update = (file: TAbstractFile) => {
			const outside = this.outside;
			if (!outside || !(file instanceof TFile) || file.extension !== "md") return;
			if (inFolder(file.path, outside.folder)) outside.notes.delete(file.path);
			else outside.notes.set(file.path, prepareNote(namedNote(this.app, file)));
		};
		plugin.registerEvent(plugin.app.metadataCache.on("changed", update));
		plugin.registerEvent(
			plugin.app.vault.on("delete", (file) => {
				if (file instanceof TFolder) this.outside = null;
				else this.outside?.notes.delete(file.path);
			}),
		);
		plugin.registerEvent(
			plugin.app.vault.on("rename", (file, oldPath) => {
				if (file instanceof TFolder) this.outside = null; // every path inside it changed
				this.outside?.notes.delete(oldPath);
				update(file);
			}),
		);
		this.limit = 20;
		// Tab accepts the highlighted suggestion (the only way to accept in plain-name mode).
		this.scope.register([], "Tab", (evt) => {
			const chooser = (this as unknown as { suggestions?: { useSelectedItem?: (e: KeyboardEvent) => void } }).suggestions;
			if (!chooser?.useSelectedItem) return true; // internal API missing: let Tab behave normally
			chooser.useSelectedItem(evt);
			return false;
		});
	}

	/** Obsidian's PopoverSuggest calls this on Esc. Remember the spot so we stay quiet there. */
	onEscapeKey(evt: KeyboardEvent): void {
		if (this.context) this.dismissed = this.keyOf(this.context.file, this.context.start);
		const base = (EditorSuggest.prototype as unknown as { onEscapeKey?: (e: KeyboardEvent) => void }).onEscapeKey;
		if (base) base.call(this, evt);
		else this.close();
	}

	onTrigger(cursor: EditorPosition, editor: Editor, file: TFile | null): EditorSuggestTriggerInfo | null {
		if (!file) return null;
		const line = editor.getLine(cursor.line);
		const t = detectTrigger(line.slice(0, cursor.ch), this.plugin.settings);
		if (!t) {
			this.dismissed = null;
			return null;
		}
		const start = { line: cursor.line, ch: t.start };
		if (this.dismissed === this.keyOf(file, start)) return null;

		const results: Item[] = this.plugin.index.search(t.query, { ...SEARCH[t.mode], limit: this.limit });
		// After `@`, offer to add the typed name as a new contact unless someone already has exactly that name.
		const name = newContactName(t.query);
		if (t.mode === "mention" && this.plugin.settings.offerNewContact && name.length >= 2) {
			const taken = results.some((r) => !isNew(r) && (fold(r.person.name) === fold(name) || (r.alias !== undefined && fold(r.alias) === fold(name))));
			if (!taken) results.push({ create: name, existing: this.existingNote(name) });
		}
		// Returning null lets Obsidian's own suggester (notes, headings) take over.
		if (!results.length) return null;

		this.mode = t.mode;
		this.results = results;
		this.setInstructions(
			t.mode === "bare"
				? [
						{ command: "Tab", purpose: "link person" },
						{ command: "Enter", purpose: "new line" },
						{ command: "Esc", purpose: "dismiss" },
					]
				: [
						{ command: "↵", purpose: results.length === 1 && isNew(results[0]) ? "add contact" : "link person" },
						{ command: "Esc", purpose: t.mode === "link" ? "show notes instead" : "dismiss" },
					],
		);
		return { start, end: cursor, query: t.query };
	}

	getSuggestions(_ctx: EditorSuggestContext): Item[] {
		return this.results;
	}

	renderSuggestion(m: Item, el: HTMLElement): void {
		el.addClass("contact-links-suggestion");
		if (isNew(m)) {
			el.addClass("contact-links-new");
			if (m.existing) {
				el.createDiv({ cls: "contact-links-name", text: `Add “${m.create}” as a contact…` });
				const what = { name: "Note exists:", alias: "Alias in", words: "Similar note:" }[m.existing.kind];
				el.createDiv({ cls: "contact-links-details", text: `${what} ${m.existing.path}` });
				return;
			}
			el.createDiv({ cls: "contact-links-name", text: `Add “${m.create}” as a contact` });
			const folder = this.plugin.settings.peopleFolder;
			el.createDiv({ cls: "contact-links-details", text: `New note in ${folder || "the vault root"}` });
			return;
		}
		const top = el.createDiv({ cls: "contact-links-name" });
		top.setText(m.person.name);
		if (m.person.path) top.createSpan({ cls: "contact-links-badge", text: "note" });
		const details = [m.alias && `“${m.alias}”`, m.person.title, m.person.company, m.person.email].filter(Boolean);
		if (details.length) el.createDiv({ cls: "contact-links-details", text: details.join(" · ") });
	}

	selectSuggestion(m: Item, evt: MouseEvent | KeyboardEvent): void {
		const ctx = this.context;
		if (!ctx) return;
		if (this.mode === "bare" && evt instanceof KeyboardEvent && evt.key === "Enter") {
			this.close();
			ctx.editor.exec("newlineAndIndent");
			return;
		}
		this.close();
		if (isNew(m)) {
			void this.addContact(m, ctx).catch((err) => {
				console.error("Contact Links: could not add contact", err);
				new Notice(`Could not add ${m.create}: ${(err as Error).message}`);
			});
			return;
		}
		void this.insert(m, ctx).catch((err) => {
			console.error("Contact Links: could not insert link", err);
		});
	}

	/**
	 * Create a person note for a name with no contact yet, and link it in place of the typed text.
	 * When a note outside the people folder already has that name or alias, ask what to do first.
	 */
	private async addContact(item: NewContact, ctx: EditorSuggestContext): Promise<void> {
		// The typed text, to check it is still there once the note exists.
		const original = ctx.editor.getRange(ctx.start, ctx.end);
		const existing = item.existing ? this.app.vault.getFileByPath(item.existing.path) : null;
		if (existing) {
			new ExistingNoteModal(this.app, {
				name: item.create,
				file: existing,
				match: item.existing!,
				folder: this.plugin.settings.peopleFolder,
				onChoose: (choice) =>
					void this.resolve(choice, item.create, existing, ctx, original).catch((err) => {
						console.error("Contact Links: could not add contact", err);
						new Notice(`Could not add ${item.create}: ${(err as Error).message}`);
					}),
			}).open();
			return;
		}
		const note = await ensurePersonNote(this.app, this.plugin.settings.peopleFolder, { key: "", name: item.create, aliases: [] });
		this.linkNote(note, item.create, ctx, original);
		this.plugin.recordUse(`note:${note.path}`);
		new Notice(`Added ${item.create} as a contact: ${note.path}`);
	}

	private async resolve(choice: Resolution, name: string, existing: TFile, ctx: EditorSuggestContext, original: string): Promise<void> {
		const folder = this.plugin.settings.peopleFolder;
		if (choice.kind === "link") {
			this.linkNote(existing, name, ctx, original);
			return;
		}
		if (choice.kind === "move") {
			const from = existing.path;
			const note = await moveToPeopleFolder(this.app, folder, from);
			// So the name typed here finds the person directly next time.
			await addAlias(this.app, note, name);
			this.linkNote(note, name, ctx, original);
			this.plugin.recordUse(`note:${note.path}`);
			new Notice(`Moved ${from} to ${note.path}. ${name} is now a contact.`);
			return;
		}
		const note = await ensurePersonNote(this.app, folder, { key: "", name: choice.name, aliases: [] });
		this.linkNote(note, name, ctx, original);
		this.plugin.recordUse(`note:${note.path}`);
		new Notice(`Added ${choice.name} as a contact: ${note.path}`);
	}

	/** Link `note` in place of the typed text, showing the typed name when the note is called something else. */
	private linkNote(note: TFile, name: string, ctx: EditorSuggestContext, original: string): void {
		const display = note.basename !== name ? name : undefined;
		const link = this.app.fileManager.generateMarkdownLink(note, ctx.file.path, undefined, display);
		this.replace(ctx.editor, ctx.start, ctx.end, original, link);
		ctx.editor.focus();
	}

	/** Replace the typed text with the link; if it changed while a note was being created, insert at the cursor. */
	private replace(editor: Editor, start: EditorPosition, end: EditorPosition, original: string, link: string): void {
		if (editor.getRange(start, end) !== original) {
			editor.replaceSelection(link);
		} else {
			editor.replaceRange(link, start, end);
			editor.setCursor({ line: start.line, ch: start.ch + link.length });
		}
	}

	private async insert(m: Match, ctx: EditorSuggestContext): Promise<void> {
		const { editor, file } = ctx;
		const start = ctx.start;
		const end = { line: ctx.end.line, ch: ctx.end.ch + trailingClose(editor.getLine(ctx.end.line).slice(ctx.end.ch), this.mode) };
		const original = editor.getRange(start, end);
		const { settings } = this.plugin;
		const alias = settings.aliasAsDisplay ? m.alias : undefined;

		let link: string;
		if (settings.createNotes) {
			const note = await ensurePersonNote(this.app, settings.peopleFolder, m.person);
			// A disambiguated file name ("Anna Jensen (Acme)") still reads as the plain name in text.
			const display = alias ?? (note.basename !== m.person.name ? m.person.name : undefined);
			link = this.app.fileManager.generateMarkdownLink(note, file.path, undefined, display);
		} else {
			const target = safeFileName(m.person.name);
			link = alias ? `[[${target}|${alias}]]` : `[[${target}]]`;
		}

		// The note was created asynchronously; only replace if the typed text is still there.
		this.replace(editor, start, end, original, link);
		this.plugin.recordUse(m.person.key);
	}

	/**
	 * An existing note outside the people folder that this name likely means: the note a link to it
	 * opens, a note with it as an alias, or for two or more words a note whose name or alias contains
	 * every word. Picking the row asks what to do and shows the path, so nothing happens unseen.
	 */
	private existingNote(name: string): Similar | undefined {
		const folder = this.plugin.settings.peopleFolder;
		const byName = findNoteElsewhere(this.app, name, folder);
		if (byName) return { path: byName.path, kind: "name", matched: byName.basename };
		if (this.outside?.folder !== folder) this.outside = { folder, notes: new Map(notesOutside(this.app, folder).map((n) => [n.path, prepareNote(n)])) };
		return findSimilarNote(name, this.outside.notes.values());
	}

	private keyOf(file: TFile, pos: EditorPosition): string {
		return `${file.path}:${pos.line}:${pos.ch}`;
	}
}
