/**
 * What the query tree's menu does in the app (#282, owner decisions of 2026-12-15), whichever host it
 * was chosen from. Each change runs as one undo step, and once it has landed:
 *  - a toast says what changed and offers Undo, which undoes that step only while it's still the last
 *    one (a toast left over from an earlier change does nothing);
 *  - an add moves focus to the new node: to the first field of its Properties, shown first when they
 *    are in the drawer or the peek (#234), or to its row when it has no fields (All attributes).
 * Deleting doesn't ask first; the tree moves focus to the next row itself (#186).
 *
 * Only the last change can be undone from a toast, so they share one key: a new one replaces the one
 * before it, rather than stacking up with an Undo that no longer does anything.
 */
import { useEffect, useLayoutEffect, useReducer, useRef } from "react";
import type { BuilderContextValue } from "../../features/fetchxml/state/builderContext";
import type { NodeId } from "../../features/fetchxml/model/nodes";
import type { TreeAddActions } from "../../features/fetchxml/model/treeMenu";
import {
	containerName,
	deletedText,
	type DeleteTarget,
} from "../../features/fetchxml/model/treeLabels";
import { findNodeById } from "../../features/fetchxml/state/builderReducer";
import { entityDisplayNameOf } from "../../features/fetchxml/state/cache";
import { useNotify } from "../../shared/feedback/useNotify";
import { firstFieldOf, focusWhenReady, treeRowOf } from "../focusFirstField";

const TOAST_KEY = "tree-change";

/** A change on its way: its toast, where focus goes after it, and the last undo step before it */
interface PendingChange {
	title: string;
	focus?: "field" | "row";
	before: number | null;
}

export interface TreeActions {
	add: TreeAddActions;
	/** Deletes a node; `label` is its row as read */
	removeNode: (target: DeleteTarget, label: string) => void;
	/** Select attributes…: what the entity or link-entity has from now on */
	updateAttributes: (parentId: NodeId, attributeNames: string[]) => void;
}

export function useTreeActions({
	builder,
	revealProperties,
	restoreFocus,
}: {
	builder: BuilderContextValue;
	/** Shows Properties where they live, when they aren't on screen */
	revealProperties: () => void;
	/** Puts focus somewhere useful in the tree after a toast's Undo */
	restoreFocus: () => void;
}): TreeActions {
	const { notify } = useNotify();
	const pending = useRef<PendingChange | null>(null);
	/** Bumped with each change, so the effect below runs in the render the change lands in */
	const [changes, changed] = useReducer((n: number) => n + 1, 0);
	const stopFocus = useRef<(() => void) | null>(null);
	useEffect(() => () => stopFocus.current?.(), []);

	// The toast outlives the render it was made in
	const latest = useRef({ lastEntryId: builder.history.lastEntryId, restoreFocus });
	useLayoutEffect(() => {
		latest.current = { lastEntryId: builder.history.lastEntryId, restoreFocus };
	});

	/** The toast of undo step `id` */
	const showToast = (title: string, id: number) =>
		notify.success({
			key: TOAST_KEY,
			title,
			action: {
				label: "Undo",
				onClick: () => {
					const undoes = latest.current.lastEntryId === id;
					builder.history.undoIfLast(id);
					if (!undoes) return;
					stopFocus.current?.();
					// The toast goes, and so may the field focus came from: once the tree shows the undo
					requestAnimationFrame(() =>
						requestAnimationFrame(() => latest.current.restoreFocus()),
					);
				},
			},
		});

	useEffect(() => {
		const change = pending.current;
		if (!change) return;
		pending.current = null;
		const { lastEntryId } = builder.history;
		// No new step (All attributes was already there): nothing to say or undo
		if (lastEntryId !== null && lastEntryId !== change.before)
			showToast(change.title, lastEntryId);
		const node = builder.selectedNodeId;
		if (!change.focus || !node) return;
		if (change.focus === "field") revealProperties();
		const find = change.focus === "field" ? firstFieldOf : treeRowOf;
		stopFocus.current?.();
		stopFocus.current = focusWhenReady(() => find(node));
		// Once per change, in the render that has it
		// eslint-disable-next-line react-hooks/exhaustive-deps
	}, [changes]);

	const run = (title: string, change: () => void, focus?: PendingChange["focus"]) => {
		pending.current = { title, focus, before: builder.history.lastEntryId };
		change();
		changed();
	};

	/** An add to `parentId`: `Added condition to "All of these (and)"` */
	const add =
		(
			what: string,
			action: (parentId: NodeId) => void,
			focus: PendingChange["focus"] = "field",
		) =>
		(parentId: NodeId) => {
			const parent = findNodeById(builder.fetchQuery, parentId);
			if (
				parent?.type !== "entity" &&
				parent?.type !== "link-entity" &&
				parent?.type !== "filter"
			)
				return;
			run(
				`Added ${what} to "${containerName(parent, entityDisplayNameOf)}"`,
				() => action(parentId),
				focus,
			);
		};

	return {
		add: {
			onAddAttribute: add("attribute", builder.addAttribute),
			// Nothing to fill in: its row
			onAddAllAttributes: add("all attributes", builder.addAllAttributes, "row"),
			onAddOrder: add("order", builder.addOrder),
			onAddFilter: add("filter", builder.addFilter),
			onAddSubfilter: add("sub-filter", builder.addSubfilter),
			onAddCondition: add("condition", builder.addCondition),
			onAddLinkEntity: add("link-entity", builder.addLinkEntity),
		},
		removeNode: ({ id, descendants }, label) =>
			run(deletedText(label, descendants), () => builder.removeNode(id)),
		updateAttributes: (parentId, attributeNames) => {
			const parent = findNodeById(builder.fetchQuery, parentId);
			if (parent?.type !== "entity" && parent?.type !== "link-entity") return;
			const before = new Set(parent.attributes.map((a) => a.name));
			const same =
				before.size === attributeNames.length && attributeNames.every((n) => before.has(n));
			// Apply with nothing changed says nothing. Focus goes back to what opened the dialog (#186).
			if (same) builder.updateAttributes(parentId, attributeNames);
			else
				run(
					`Changed the attributes of "${containerName(parent, entityDisplayNameOf)}"`,
					() => builder.updateAttributes(parentId, attributeNames),
				);
		},
	};
}
