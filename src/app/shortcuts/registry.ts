/**
 * The keyboard shortcut table (#186): one list of ids, labels and keys, plus the matcher. Nothing
 * here listens to the page; the global handler and the shortcuts dialog read this table later.
 *
 * `scope: "global"` entries are handled by the one document-level handler. `"documented"` entries
 * are handled locally (the tree, the grid, a popup, the editor) and are listed for the shortcuts
 * dialog and the README only.
 *
 * Owner decision on #186 Q5 (model-driven app keys): Ctrl+F6 and Ctrl+Shift+F6 move between areas,
 * F2 goes to the newest notification. They type no text, so they work in fields too. F2 also works
 * inside Monaco: Monaco binds it to "rename symbol" only where a rename provider exists, and
 * FetchXML (XML) has none, so the key reaches the Toaster's document listener.
 * Not included on purpose: Ctrl+B (decided no), F5 (decided no) and anything PPTB's menu owns
 * (PPTB_RESERVED). PPTB's Edit menu also has Undo and Redo (Ctrl+Z / Ctrl+Y). Checked in PPTB 1.2.7:
 * the keys reach the tool, and one press is one builder undo; choosing them from the menu doesn't
 * undo the query (#192).
 */

export type ShortcutScope = "global" | "documented";

/**
 * On an element that handles Ctrl+Enter itself (the FetchXML editor's Monaco "Run query" action,
 * #186): the app's key handler leaves Ctrl+Enter inside it alone
 */
export const RUNS_ITSELF_ATTRIBUTE = "data-fxs-runs-itself";
export type ShortcutPlatform = "mac" | "other";

export interface ShortcutEntry {
	id: string;
	/** Shown in tooltips, menus, the dialog and the README. Windows spelling, e.g. "Ctrl+Enter". */
	keys: string[];
	/** The `aria-keyshortcuts` value: one space-separated combination per key, e.g. "Control+Enter". */
	aria: string;
	label: string;
	scope: ShortcutScope;
	/** May the shortcut fire while focus is in a text field, contenteditable or Monaco? */
	inEditable: boolean;
	/** Planned but not handled yet: the README lists it, the Keyboard shortcuts dialog doesn't */
	pending?: boolean;
}

export const SHORTCUTS: readonly ShortcutEntry[] = [
	{
		id: "run",
		label: "Run query",
		keys: ["Ctrl+Enter"],
		aria: "Control+Enter",
		scope: "global",
		inEditable: true,
	},
	{
		id: "save",
		label: "Save view",
		keys: ["Ctrl+S"],
		aria: "Control+S",
		scope: "global",
		inEditable: true,
	},
	{
		id: "shortcuts",
		label: "Keyboard shortcuts",
		keys: ["Ctrl+/"],
		aria: "Control+/",
		scope: "global",
		inEditable: false,
	},
	// Text fields and Monaco keep their own undo (owner decision on #192).
	{
		id: "undo",
		label: "Undo",
		keys: ["Ctrl+Z"],
		aria: "Control+Z",
		scope: "global",
		inEditable: false,
	},
	{
		id: "redo",
		label: "Redo",
		keys: ["Ctrl+Y", "Ctrl+Shift+Z"],
		aria: "Control+Y Control+Shift+Z",
		scope: "global",
		inEditable: false,
	},
	// Model-driven app keys (#186 Q5). Function keys, so they are safe in text fields and Monaco.
	{
		id: "nextArea",
		label: "Go to the next area",
		keys: ["Ctrl+F6"],
		aria: "Control+F6",
		scope: "global",
		inEditable: true,
	},
	{
		id: "previousArea",
		label: "Go to the previous area",
		keys: ["Ctrl+Shift+F6"],
		aria: "Control+Shift+F6",
		scope: "global",
		inEditable: true,
	},
	{
		id: "toasts",
		label: "Go to the newest notification",
		keys: ["F2"],
		aria: "F2",
		scope: "global",
		inEditable: true,
	},
	// Documented only: handled where the focus is.
	{
		id: "removeNode",
		label: "Remove the node",
		keys: ["Delete"],
		aria: "Delete",
		scope: "documented",
		inEditable: false,
	},
	{
		id: "duplicateNode",
		label: "Duplicate the node",
		keys: ["Ctrl+D"],
		aria: "Control+D",
		scope: "documented",
		inEditable: false,
	},
	// Moving a tree row (#213): one place at a time, or picked up and dropped
	{
		id: "moveUp",
		label: "Move the node up",
		keys: ["Alt+Up"],
		aria: "Alt+ArrowUp",
		scope: "documented",
		inEditable: false,
	},
	{
		id: "moveDown",
		label: "Move the node down",
		keys: ["Alt+Down"],
		aria: "Alt+ArrowDown",
		scope: "documented",
		inEditable: false,
	},
	{
		id: "pickUp",
		label: "Pick up the node, to move it with the arrow keys",
		keys: ["Space"],
		aria: "Space",
		scope: "documented",
		inEditable: false,
	},
	{
		id: "openMenu",
		label: "Open the row or cell menu",
		keys: ["Shift+F10", "Menu"],
		aria: "Shift+F10 ContextMenu",
		scope: "documented",
		inEditable: false,
	},
	{
		id: "closePopup",
		label: "Close the top-most popup or drawer",
		keys: ["Escape"],
		aria: "Escape",
		scope: "documented",
		inEditable: true,
	},
	{
		id: "formatXml",
		label: "Format FetchXML",
		keys: ["Shift+Alt+F"],
		aria: "Shift+Alt+F",
		scope: "documented",
		inEditable: true,
	},
	// The results grid's rows or cell, or the focused tree row's FetchXML (#282). PPTB's Edit menu has
	// Copy too; selected text is always copied as text.
	{
		id: "copy",
		label: "Copy",
		keys: ["Ctrl+C"],
		aria: "Control+C",
		scope: "documented",
		inEditable: false,
	},
];

/**
 * Combinations the PPTB host menu owns that a tool shortcut might want; no global shortcut may use
 * one. The menu's keys are the same in 1.2.7, 1.2.8 and the 1.2.9 dev builds (src/main/index.ts,
 * #346).
 */
export const PPTB_RESERVED: readonly string[] = [
	"Ctrl+R",
	"Ctrl+H",
	"Ctrl+,",
	"Ctrl+0",
	"Ctrl+Plus",
	"Ctrl+=",
	"Ctrl+-",
	"F11",
	"Ctrl+Shift+F",
	"Ctrl+Shift+T",
	"Ctrl+Shift+I",
	// Edit menu
	"Ctrl+X",
	"Ctrl+C",
	"Ctrl+V",
	"Ctrl+A",
];

export interface KeyEventLike {
	key: string;
	/** The physical key ("KeyZ"), for layouts whose letters aren't Latin */
	code?: string;
	ctrlKey: boolean;
	metaKey: boolean;
	shiftKey: boolean;
	altKey: boolean;
}

interface Combo {
	key: string;
	ctrl: boolean;
	shift: boolean;
	alt: boolean;
}

const MODIFIERS: Record<string, "ctrl" | "shift" | "alt"> = {
	ctrl: "ctrl",
	control: "ctrl",
	cmd: "ctrl",
	meta: "ctrl",
	shift: "shift",
	alt: "alt",
	option: "alt",
};

const KEY_ALIASES: Record<string, string> = {
	plus: "+",
	esc: "escape",
	menu: "contextmenu",
	del: "delete",
	space: " ",
	up: "arrowup",
	down: "arrowdown",
};

/** Parses "Ctrl+Shift+Z" or "Control+Shift+Z" (the last segment is the key; write "Plus", not "+"). */
function parseCombo(text: string): Combo {
	const parts = text.split("+");
	const last = parts.pop() as string;
	const combo: Combo = { key: "", ctrl: false, shift: false, alt: false };
	for (const part of parts) {
		const mod = MODIFIERS[part.toLowerCase()];
		if (!mod) throw new Error(`Unknown modifier "${part}" in "${text}"`);
		combo[mod] = true;
	}
	const lower = last.toLowerCase();
	combo.key = KEY_ALIASES[lower] ?? lower;
	return combo;
}

/** A canonical spelling for comparing combinations: "Control+shift+z" and "Ctrl+Shift+Z" are the same. */
export function normalizeCombo(text: string): string {
	const c = parseCombo(text);
	return [c.ctrl ? "ctrl" : "", c.alt ? "alt" : "", c.shift ? "shift" : "", c.key]
		.filter(Boolean)
		.join("+");
}

export function getEntry(id: string): ShortcutEntry {
	const entry = SHORTCUTS.find((s) => s.id === id);
	if (!entry) throw new Error(`Unknown shortcut "${id}"`);
	return entry;
}

export function detectPlatform(): ShortcutPlatform {
	if (typeof navigator === "undefined") return "other";
	const nav = navigator as Navigator & { userAgentData?: { platform?: string } };
	const platform = nav.userAgentData?.platform || nav.platform || "";
	return /mac|iphone|ipad|ipod/i.test(platform) ? "mac" : "other";
}

const PUNCTUATION = /^[^a-z0-9]$/;

/**
 * The key's name in lower case. On a layout whose letters aren't Latin (Russian, Greek, Hebrew…),
 * Ctrl+Z sends `key: "я"`: the physical key then names the letter, as Chromium does for a text
 * field's own undo. Latin layouts keep `key`, so AZERTY's Z is still Z.
 */
function keyOf(event: KeyEventLike): string {
	const key = event.key.toLowerCase();
	if (key.length !== 1 || key.charCodeAt(0) < 128) return key;
	const letter = /^Key([A-Z])$/.exec(event.code ?? "");
	return letter ? letter[1].toLowerCase() : key;
}

/**
 * Does the key event press this shortcut? The primary modifier is Ctrl, or Cmd on a Mac (the other
 * one must be up). Shift and Alt must match exactly, so Ctrl+Shift+Z is not Ctrl+Z; only a
 * punctuation key may come with Shift (see shiftOk). `event.key` is compared without case (Shift
 * turns "z" into "Z"). "/" is its own key: US Shift+/ ("?") doesn't match.
 */
export function matches(
	event: KeyEventLike,
	id: string,
	platform: ShortcutPlatform = detectPlatform(),
): boolean {
	const entry = getEntry(id);
	const primary =
		platform === "mac" ? event.metaKey && !event.ctrlKey : event.ctrlKey && !event.metaKey;
	const noPrimary = !event.metaKey && !event.ctrlKey;
	const key = keyOf(event);
	return entry.aria.split(" ").some((text) => {
		const c = parseCombo(text);
		// A punctuation key names its character: "/" needs Shift on German or French layouts, and US
		// Shift+/ is "?" anyway. So Shift may be down for it, unless the combination asks for Shift.
		const shiftOk = c.shift === event.shiftKey || (!c.shift && PUNCTUATION.test(c.key));
		return c.key === key && shiftOk && c.alt === event.altKey && (c.ctrl ? primary : noPrimary);
	});
}

/** Display keys for the platform: "Ctrl" becomes "⌘" on a Mac and "Alt" becomes "Option". */
export function formatKeys(
	entry: ShortcutEntry,
	platform: ShortcutPlatform = detectPlatform(),
): string[] {
	if (platform !== "mac") return [...entry.keys];
	return entry.keys.map((k) =>
		k
			.split("+")
			.map((part) => (part === "Ctrl" ? "⌘" : part === "Alt" ? "Option" : part))
			.join("+"),
	);
}

const NON_TEXT_INPUTS = new Set([
	"button",
	"checkbox",
	"radio",
	"submit",
	"reset",
	"range",
	"color",
	"file",
	"image",
]);

/** Is focus somewhere the user types: a text input, a textarea, contenteditable, or Monaco? */
export function isEditableTarget(target: EventTarget | null): boolean {
	const el = target as Element | null;
	if (!el || typeof el.tagName !== "string") return false;
	const tag = el.tagName.toLowerCase();
	if (tag === "textarea") return true;
	if (tag === "input")
		return !NON_TEXT_INPUTS.has(((el as HTMLInputElement).type || "text").toLowerCase());
	if ((el as HTMLElement).isContentEditable) return true;
	return !!el.closest?.('[contenteditable]:not([contenteditable="false"]), .monaco-editor');
}
