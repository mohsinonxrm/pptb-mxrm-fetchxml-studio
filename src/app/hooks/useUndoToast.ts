/**
 * A toast with Undo for a change to the query (#282; Change entity, #280). The change runs as one undo
 * step; once it has landed the toast says what changed, and its Undo undoes that step, announced as
 * the Undo button's is ("Undone: Add filter", #186).
 *
 * Only the last step can be undone from a toast, so there's one at a time: a new change replaces it,
 * and it goes as soon as its step isn't the last one any more (another edit, Ctrl+Z). Undo pressed
 * while it's on its way out does nothing but put focus back, so focus never drops to the page with it.
 */
import { useEffect, useLayoutEffect, useReducer, useRef } from "react";
import type { BuilderHistoryApi } from "../../features/fetchxml/state/builderContext";
import { useNotify } from "../../shared/feedback/useNotify";

const TOAST_KEY = "query-change";

/** Runs `change` and shows `title` with Undo, if it made an undo step */
export type ChangeWithUndo = (title: string, change: () => void) => void;

export function useUndoToast({
	lastEntryId,
	undoStep,
	restoreFocus,
}: {
	lastEntryId: BuilderHistoryApi["lastEntryId"];
	/** Undoes and announces this step, only while it's the last one (useUndoRedo) */
	undoStep: (id: number) => void;
	/** Puts focus somewhere useful in the tree, when the toast that had it goes */
	restoreFocus: () => void;
}): ChangeWithUndo {
	const { notify, dismiss } = useNotify();
	const pending = useRef<{ title: string; before: number | null } | null>(null);
	/** The toast on screen, and the step it undoes */
	const shown = useRef<{ title: string; id: number } | null>(null);
	/** Bumped with each change, so the effect below runs in the render the change lands in */
	const [changes, changed] = useReducer((n: number) => n + 1, 0);
	const latestRestore = useRef(restoreFocus);
	useLayoutEffect(() => {
		latestRestore.current = restoreFocus;
	});

	useEffect(() => {
		// Once the tree shows the undo
		const restoreSoon = () =>
			requestAnimationFrame(() => requestAnimationFrame(() => latestRestore.current()));
		const change = pending.current;
		pending.current = null;
		// No new step (All attributes was already there): nothing to say or undo
		if (change && lastEntryId !== null && lastEntryId !== change.before) {
			const id = lastEntryId;
			shown.current = { title: change.title, id };
			notify.success({
				key: TOAST_KEY,
				title: change.title,
				action: {
					label: "Undo",
					onClick: () => {
						undoStep(id);
						restoreSoon();
					},
				},
			});
			return;
		}
		const stale = shown.current;
		if (!stale || stale.id === lastEntryId) return;
		shown.current = null;
		const toast = document.activeElement?.closest(".fui-Toast");
		dismiss(TOAST_KEY);
		if (toast?.textContent?.includes(stale.title)) restoreSoon();
	}, [changes, lastEntryId, notify, dismiss, undoStep]);

	return (title, change) => {
		pending.current = { title, before: lastEntryId };
		change();
		changed();
	};
}
