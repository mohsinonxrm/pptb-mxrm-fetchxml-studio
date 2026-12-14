/**
 * Changing the query's root entity (#280, owner decisions on #280):
 * - the query starts over for the new entity (SET_ENTITY), one undo step "Change entity";
 * - when the root has content (attributes, sorts, filters, link-entities), the user is asked first,
 *   and a toast with Undo follows the change;
 * - an empty root (or the first pick) changes at once;
 * - the view name goes back to "New query" (SET_ENTITY clears the view identity, #278).
 */
import { useCallback, useEffect, useRef, useState } from "react";
import type { FetchNode } from "../../features/fetchxml/model/nodes";
import type { BuilderHistoryApi } from "../../features/fetchxml/state/builderContext";
import { useNotify } from "../../shared/feedback/useNotify";

/** Whether the root entity has anything a change would throw away */
export function rootHasContent(fetch: FetchNode | null): boolean {
	const entity = fetch?.entity;
	if (!entity) return false;
	return (
		entity.attributes.length > 0 ||
		entity.orders.length > 0 ||
		entity.filters.length > 0 ||
		entity.links.length > 0 ||
		!!entity.allAttributes?.enabled
	);
}

export interface ChangeEntity {
	/** Change to this entity: at once, or after the user confirms */
	request: (logicalName: string) => void;
	/** The entity waiting for the user's answer (the dialog is open), or null */
	pendingTarget: string | null;
	confirm: (displayName: string) => void;
	cancel: () => void;
	/**
	 * After a change or a cancel, where focus should go (#280 review), consumed once: false for
	 * nothing pending; else the control the change started from, when it's still there (the
	 * Properties picker), or null for the new root row (the row's popover and the first-run picker
	 * are gone).
	 */
	consumeRootFocus: () => false | HTMLElement | null;
	/** Bumped on a cancel, when the tree itself doesn't change */
	rootFocusSeq: number;
}

export function useChangeEntity(options: {
	fetchQuery: FetchNode | null;
	setEntity: (logicalName: string) => void;
	history: Pick<BuilderHistoryApi, "lastEntryId" | "undoIfLast">;
}): ChangeEntity {
	const { fetchQuery, setEntity, history } = options;
	const { notify } = useNotify();
	const [pendingTarget, setPendingTarget] = useState<string | null>(null);
	const rootFocus = useRef(false);
	const focusOrigin = useRef<HTMLElement | null>(null);
	const [rootFocusSeq, setRootFocusSeq] = useState(0);
	const consumeRootFocus = useCallback((): false | HTMLElement | null => {
		if (!rootFocus.current) return false;
		rootFocus.current = false;
		const origin = focusOrigin.current;
		focusOrigin.current = null;
		return origin?.isConnected ? origin : null;
	}, []);

	// The toast's Undo needs the change's own undo step, which exists after the next render
	const toastFor = useRef<{ name: string; before: number | null } | null>(null);
	const { lastEntryId, undoIfLast } = history;
	useEffect(() => {
		const pending = toastFor.current;
		if (!pending || lastEntryId === null || lastEntryId === pending.before) return;
		toastFor.current = null;
		const id = lastEntryId;
		notify.success({
			title: `Changed the entity to ${pending.name}`,
			action: { label: "Undo", onClick: () => undoIfLast(id) },
		});
	}, [lastEntryId, notify, undoIfLast]);

	const request = useCallback(
		(logicalName: string) => {
			if (!logicalName || logicalName === fetchQuery?.entity.name) return;
			focusOrigin.current =
				document.activeElement instanceof HTMLElement &&
				document.activeElement !== document.body
					? document.activeElement
					: null;
			if (rootHasContent(fetchQuery)) setPendingTarget(logicalName);
			else {
				rootFocus.current = true;
				setEntity(logicalName);
			}
		},
		[fetchQuery, setEntity],
	);

	const confirm = useCallback(
		(displayName: string) => {
			if (!pendingTarget) return;
			toastFor.current = { name: displayName, before: lastEntryId };
			rootFocus.current = true;
			setEntity(pendingTarget);
			setPendingTarget(null);
		},
		[pendingTarget, setEntity, lastEntryId],
	);
	const cancel = useCallback(() => {
		setPendingTarget(null);
		rootFocus.current = true;
		setRootFocusSeq((n) => n + 1);
	}, []);

	return { request, pendingTarget, confirm, cancel, consumeRootFocus, rootFocusSeq };
}
