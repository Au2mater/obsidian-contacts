import { App, Modal, Setting, TFile } from "obsidian";
import { safeFileName } from "./core/normalize";
import type { Similar } from "./core/similar";

export type Resolution = { kind: "move" } | { kind: "link" } | { kind: "new"; name: string };

export interface ExistingNoteOptions {
	/** The name typed after the mention trigger. */
	name: string;
	/** The note outside the people folder that this name likely means, and how it matched. */
	file: TFile;
	match: Similar;
	/** The people folder, "" for the vault root. */
	folder: string;
	onChoose: (choice: Resolution) => void;
}

/**
 * Asked when "Add as contact" names a note that already exists outside the people folder:
 * move that note into the folder, only link it, or create a separate person note.
 */
export class ExistingNoteModal extends Modal {
	constructor(
		app: App,
		private opts: ExistingNoteOptions,
	) {
		super(app);
	}

	onOpen(): void {
		const { opts, contentEl } = this;
		const folder = opts.folder || "the vault root";
		const { kind, matched } = opts.match;
		this.setTitle(kind === "words" ? `Is “${opts.name}” ${matched}?` : `“${opts.name}” already has a note`);
		const why = {
			name: "has this name",
			alias: `has “${matched}” as an alias`,
			words: kind === "words" && matched !== opts.file.basename ? `has the alias “${matched}”` : "has a similar name",
		}[kind];
		contentEl.createEl("p", { text: `${opts.file.path} ${why}. What would you like to do?` });

		const choose = (choice: Resolution) => {
			this.close();
			opts.onChoose(choice);
		};

		new Setting(contentEl)
			.setName(`Move it to ${folder}`)
			.setDesc(
				kind === "name"
					? "Make that note this person's note. Links to it keep working."
					: `Make that note this person's note and add “${opts.name}” to its aliases. Links to it keep working.`,
			)
			.addButton((b) =>
				b
					.setButtonText("Move and link")
					.setCta()
					.onClick(() => choose({ kind: "move" })),
			);

		new Setting(contentEl)
			.setName("Only link it")
			.setDesc("Leave the note where it is. It does not become a contact.")
			.addButton((b) => b.setButtonText("Link").onClick(() => choose({ kind: "link" })));

		// A separate person needs a name no other note has, or links to either note become ambiguous.
		let name = kind === "name" ? "" : opts.name;
		const separate = new Setting(contentEl).setName("Create a separate person");
		const describe = () => {
			const problem = this.nameProblem(name);
			separate.setDesc(problem ?? `New note: ${opts.folder ? `${opts.folder}/` : ""}${safeFileName(name)}.md`);
			separate.descEl.toggleClass("contact-links-error", problem !== null && name.trim() !== "");
			button.disabled = problem !== null;
		};
		let button!: HTMLButtonElement;
		separate
			.addText((t) =>
				t
					.setPlaceholder(`${opts.name} (company)`)
					.setValue(name)
					.onChange((v) => {
						name = v;
						describe();
					}),
			)
			.addButton((b) => {
				b.setButtonText("Create").onClick(() => {
					if (!this.nameProblem(name)) choose({ kind: "new", name: name.trim() });
				});
				button = b.buttonEl;
			});
		describe();
	}

	/** Why `name` can't be used for a separate person note, or null if it can. */
	private nameProblem(name: string): string | null {
		const base = safeFileName(name.trim());
		if (!base) return "Type a name that no other note has, for example with the company in brackets.";
		const taken = this.app.metadataCache.getFirstLinkpathDest(base, "");
		if (taken) return `${taken.path} already has this name. Choose another, for example with the company in brackets.`;
		return null;
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
