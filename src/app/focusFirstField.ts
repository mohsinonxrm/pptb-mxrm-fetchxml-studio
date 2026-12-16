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

/** A tree row, by its node's id */
export const treeRowOf = (nodeId: string, doc: Document = document): HTMLElement | null =>
	doc.querySelector<HTMLElement>(
		`[role="treeitem"][data-fui-tree-item-value="${CSS.escape(nodeId)}"]`,
	);

/**
 * Focuses what `find` returns once it's there and everything has settled. Stops without focusing when
 * the user presses the pointer anywhere or is in a text field already, when focus moves elsewhere
 * meanwhile, or when it takes too long.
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
	};
	const tick = () => {
		if (performance.now() > deadline) return stop();
		frame = requestAnimationFrame(tick);
		const found = find();
		targetFrames = found && found === target ? targetFrames + 1 : 0;
		target = found;
		settled = !found || hasOpenPopup(doc) ? 0 : settled + 1;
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
	frame = requestAnimationFrame(tick);
	return stop;
}
