import {
	Editor,
	EditorPosition,
	EditorSuggest,
	EditorSuggestContext,
	EditorSuggestTriggerInfo,
	Notice,
	TFile,
} from "obsidian";
import { fold, safeFileName } from "./core/normalize";
import type { Match, SearchOptions } from "./core/people";
import type { Person } from "./core/types";
import { detectTrigger, newContactName, trailingClose, TriggerMode } from "./core/trigger";
import type ContactLinksPlugin from "./main";
import { aliasesOutside, ensurePersonNote, findNoteElsewhere } from "./notes";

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
	/** An existing note outside the people folder with this name or alias: linked instead of creating a second one. */
	existing?: { path: string; viaAlias: boolean };
}
type Item = Match | NewContact;
const isNew = (item: Item): item is NewContact => "create" in item;

export class PeopleSuggest extends EditorSuggest<Item> {
	private mode: TriggerMode = "mention";
	/** Only the "add contact" row is showing: Enter makes a new line, so a sentence after `@` is not turned into a contact. */
	private onlyNew = false;
	/** Aliases of notes outside the people folder, built on first use and dropped when notes change. */
	private aliases: { folder: string; map: Map<string, string> } | null = null;
	private results: Item[] = [];
	/** Trigger position the user dismissed with Esc; we stay quiet there until the trigger changes. */
	private dismissed: string | null = null;

	constructor(private plugin: ContactLinksPlugin) {
		super(plugin.app);
		const reset = () => (this.aliases = null);
		plugin.registerEvent(plugin.app.metadataCache.on("changed", reset));
		plugin.registerEvent(plugin.app.vault.on("delete", reset));
		plugin.registerEvent(plugin.app.vault.on("rename", reset));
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
		this.onlyNew = results.length === 1 && isNew(results[0]);
		this.setInstructions(
			this.onlyNew
				? [
						{ command: "Tab", purpose: "add contact" },
						{ command: "Enter", purpose: "new line" },
						{ command: "Esc", purpose: "dismiss" },
					]
				: t.mode === "bare"
				? [
						{ command: "Tab", purpose: "link person" },
						{ command: "Enter", purpose: "new line" },
						{ command: "Esc", purpose: "dismiss" },
					]
				: [
						{ command: "↵", purpose: "link person" },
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
				el.createDiv({ cls: "contact-links-name", text: `Link “${m.create}”` });
				const what = m.existing.viaAlias ? "Alias of" : "Existing note:";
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
		if ((this.mode === "bare" || this.onlyNew) && evt instanceof KeyboardEvent && evt.key === "Enter") {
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

	/** Create a person note for a name with no contact yet, and link it in place of the typed text. */
	private async addContact(item: NewContact, ctx: EditorSuggestContext): Promise<void> {
		const name = item.create;
		const { editor, file } = ctx;
		const { start, end } = ctx;
		const original = editor.getRange(start, end);
		const folder = this.plugin.settings.peopleFolder;
		// A note with this name outside the people folder: link it rather than create a second note
		// whose name would make existing links to it ambiguous.
		const existing = item.existing ? this.app.vault.getFileByPath(item.existing.path) : null;
		if (existing) {
			// Through an alias, keep the typed alias as the display text: [[Note|alias]].
			const display = item.existing!.viaAlias || existing.basename !== name ? name : undefined;
			const link = this.app.fileManager.generateMarkdownLink(existing, file.path, undefined, display);
			this.replace(editor, start, end, original, link);
			return;
		}
		const person: Person = { key: "", name, aliases: [] };
		const note = await ensurePersonNote(this.app, folder, person);
		const display = note.basename !== name ? name : undefined;
		const link = this.app.fileManager.generateMarkdownLink(note, file.path, undefined, display);
		this.replace(editor, start, end, original, link);
		this.plugin.recordUse(`note:${note.path}`);
		new Notice(`Added ${name} as a contact: ${note.path}`);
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
	 * An existing note outside the people folder that this name already refers to: a note with that
	 * name (as a link would resolve it) or with that alias. Picking the row is explicit and shows the
	 * path, so unlike the automatic matching of contacts this also covers one-word names.
	 */
	private existingNote(name: string): NewContact["existing"] {
		const folder = this.plugin.settings.peopleFolder;
		const byName = findNoteElsewhere(this.app, name, folder);
		if (byName) return { path: byName.path, viaAlias: false };
		if (this.aliases?.folder !== folder) this.aliases = { folder, map: aliasesOutside(this.app, folder) };
		const path = this.aliases.map.get(fold(name));
		return path ? { path, viaAlias: true } : undefined;
	}

	private keyOf(file: TFile, pos: EditorPosition): string {
		return `${file.path}:${pos.line}:${pos.ch}`;
	}
}
