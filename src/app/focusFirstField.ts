/**
 * Focus for a node the tree's menu just added (#282): the first field of its Properties editor, once
 * the menu has closed, focus has gone back where Fluent and useFocusReturn send it, and the field can
 * take it (an attribute picker is disabled while its attributes load).
 *
 * It only ever follows a menu action, and gives up as soon as the user goes somewhere else, so it
 * never takes focus from someone typing in another field.
 */
import { hasOpenPopup } from "./hooks/useShortcuts";
import { isEditableTarget } from "./shortcuts/registry";

/** A field that can take focus */
export const FIELD_SELECTOR =
	'input:not([disabled]):not([type="hidden"]), textarea:not([disabled]), [role="combobox"]:not([disabled]):not([aria-disabled="true"])';

/**
 * Frames without a popup and with the editor on screen, and with the same field ready, before focus
 * moves: useFocusReturn takes two, and the Properties drawer focuses its Close button as it opens
 */
const SETTLED_FRAMES = 3;
/** What to focus; "loading" when it's on screen but can't take focus yet, null when it isn't there */
export type FocusTarget = HTMLElement | "loading" | null;

/** Attributes that take longer than this leave focus where it is */
const GIVE_UP_MS = 10_000;

/**
 * The field to start in: the one its editor marks (InfoField `firstField`: a condition's Attribute,
 * even below its Entity), else the first that's enabled. Null while the editor isn't on screen yet,
 * "loading" while that field can't be used until its list arrives.
 */
export function firstFieldOf(nodeId: string, doc: Document = document): FocusTarget {
	const editor = doc.querySelector(`[data-properties-of="${CSS.escape(nodeId)}"]`);
	const marked = editor?.querySelector("[data-first-field]");
	if (marked?.querySelector('[aria-busy="true"], [role="progressbar"]')) return "loading";
	return (
		marked?.querySelector<HTMLElement>(FIELD_SELECTOR) ??
		editor?.querySelector<HTMLElement>(FIELD_SELECTOR) ??
		null
	);
}

/** A new condition's value, the one thing Filter on this attribute leaves to fill in (#282) */
export function valueFieldOf(nodeId: string, doc: Document = document): FocusTarget {
	const editor = doc.querySelector(`[data-properties-of="${CSS.escape(nodeId)}"]`);
	if (!editor) return null;
	const field = editor.querySelector("[data-value-field]");
	// A plain text field until the attribute's type has loaded, then the type's own (a number, a date)
	if (
		field?.getAttribute("aria-busy") === "true" ||
		field?.querySelector('[aria-busy="true"], [role="progressbar"]')
	)
		return "loading";
	return field?.querySelector<HTMLElement>(FIELD_SELECTOR) ?? "loading";
}

/** A tree row, by its node's id */
export const treeRowOf = (nodeId: string, doc: Document = document): HTMLElement | null =>
	doc.querySelector<HTMLElement>(
		`[role="treeitem"][data-fui-tree-item-value="${CSS.escape(nodeId)}"]`,
	);

const MODIFIERS = new Set(["Shift", "Control", "Alt", "Meta"]);

/**
 * Focuses what `find` returns once it's there and everything has settled. Gives up for good, without
 * focusing, as soon as the user does something else (a press of the pointer or a key, another menu,
 * focus somewhere else), when the target goes, or when it takes too long.
 * Returns a function that stops it.
 */
export function focusWhenReady(find: () => FocusTarget, doc: Document = document): () => void {
	const deadline = performance.now() + GIVE_UP_MS;
	let frame = 0;
	/** Frames since the last popup closed and the target came on screen */
	let settled = 0;
	/** Where focus rested once everything had settled: if it leaves there, the user moved on */
	let resting: Element | null = null;
	let target: FocusTarget = null;
	let targetFrames = 0;
	const stop = () => {
		cancelAnimationFrame(frame);
		doc.removeEventListener("pointerdown", stop, true);
		doc.removeEventListener("keydown", onKeyDown, true);
	};
	// Not the key that chose the item, held down, or a modifier on its own
	const onKeyDown = (event: KeyboardEvent) => {
		if (!event.repeat && !MODIFIERS.has(event.key)) stop();
	};
	const tick = () => {
		if (performance.now() > deadline) return stop();
		frame = requestAnimationFrame(tick);
		const found = find();
		targetFrames = found && found === target ? targetFrames + 1 : 0;
		target = found;
		const quiet = !!found && !hasOpenPopup(doc);
		// It had settled: a menu opening now is the user's, and a target that went was changed away
		if (!quiet && settled >= SETTLED_FRAMES) return stop();
		settled = quiet ? settled + 1 : 0;
		if (settled < SETTLED_FRAMES) return;
		const active = doc.activeElement;
		if (settled === SETTLED_FRAMES) {
			// Menus give focus back to a row or a button: a text field means the user is typing already
			if (isEditableTarget(active)) return stop();
			resting = active;
		} else if (active && active !== doc.body && active !== resting) return stop();
		if (!target || target === "loading" || targetFrames < SETTLED_FRAMES) return;
		stop();
		target.focus();
	};
	doc.addEventListener("pointerdown", stop, true);
	doc.addEventListener("keydown", onKeyDown, true);
	frame = requestAnimationFrame(tick);
	return stop;
}
