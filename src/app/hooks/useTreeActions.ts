/**
 * What the query tree's menu does in the app (#282, owner decisions of 2026-12-15), whichever host it
 * was chosen from. Each change is one undo step with a toast that offers Undo (useUndoToast). An add
 * then moves focus to the new node: to the first field of its Properties, shown first when they are in
 * the drawer or the peek (#234), or to its row when it has no fields (All attributes). Any later change
 * to the tree or the selection cancels a move that's still waiting for the field.
 *
 * Deleting doesn't ask first; the tree moves focus to the next row itself (#186).
 */
import { useEffect, useReducer, useRef } from "react";
import type { BuilderContextValue } from "../../features/fetchxml/state/builderContext";
import type { NodeId } from "../../features/fetchxml/model/nodes";
import type { Place } from "../../features/fetchxml/model/treeMove";
import type { TreeLabels } from "../../features/fetchxml/model/displaySettings";
import type { TreeAddActions } from "../../features/fetchxml/model/treeMenu";
import {
	containerName,
	deletedText,
	filterName,
	type DeleteTarget,
} from "../../features/fetchxml/model/treeLabels";
import { findNodeById } from "../../features/fetchxml/state/builderReducer";
import { entityDisplayNameOf } from "../../features/fetchxml/state/cache";
import { generateNodeFetchXml } from "../../features/fetchxml/model/fetchxml";
import {
	duplicateReason,
	isDuplicable,
	orderByAttribute,
} from "../../features/fetchxml/model/treeCommands";
import { useCopy } from "../../shared/feedback/useCopy";
import { useNotify } from "../../shared/feedback/useNotify";
import { firstFieldOf, focusWhenReady, treeRowOf, valueFieldOf } from "../focusFirstField";
import type { ChangeWithUndo } from "./useUndoToast";

/** Where focus goes after an add */
type AddFocus = "field" | "value" | "row";

const FOCUS_TARGETS = { field: firstFieldOf, value: valueFieldOf, row: treeRowOf };

export interface TreeActions {
	add: TreeAddActions;
	/** Deletes a node; `label` is its row as read */
	removeNode: (target: DeleteTarget, label: string) => void;
	/** Adds a copy after the node; focus goes to the copy's row, so the key can be pressed again */
	duplicateNode: (nodeId: NodeId, label: string) => void;
	/** Moves a node; `title` says where to, for the toast */
	moveNode: (nodeId: NodeId, place: Place, title: string) => void;
	/** Alt+Up / Alt+Down (#213): no toast, and steps close together are one undo step */
	stepNode: (nodeId: NodeId, place: Place) => void;
	/** Copies the node as it's written in the query */
	copyNode: (nodeId: NodeId, label: string) => void;
	/** Select attributes…: what the entity or link-entity has from now on */
	updateAttributes: (parentId: NodeId, attributeNames: string[]) => void;
}

export function useTreeActions({
	builder,
	changeWithUndo,
	revealProperties,
	labels,
}: {
	builder: BuilderContextValue;
	changeWithUndo: ChangeWithUndo;
	/** Shows Properties where they live, when they aren't on screen */
	revealProperties: () => void;
	/** What the tree's rows show first: the toasts name nodes the same way (#442) */
	labels: TreeLabels;
}): TreeActions {
	const nameOf = (container: Parameters<typeof containerName>[0]) =>
		containerName(container, entityDisplayNameOf, labels);
	const copy = useCopy();
	const { notify } = useNotify();
	const pendingFocus = useRef<AddFocus | null>(null);
	/** Bumped with each add, so the effect below runs in the render it lands in */
	const [adds, added] = useReducer((n: number) => n + 1, 0);
	const stopFocus = useRef<(() => void) | null>(null);
	useEffect(() => () => stopFocus.current?.(), []);

	const { fetchQuery, selectedNodeId } = builder;
	useEffect(() => {
		const focus = pendingFocus.current;
		pendingFocus.current = null;
		// Whatever changed, a move still waiting for an earlier add's field is out of date
		stopFocus.current?.();
		stopFocus.current = null;
		if (!focus || !selectedNodeId) return;
		if (focus !== "row") revealProperties();
		const find = FOCUS_TARGETS[focus];
		stopFocus.current = focusWhenReady(() => find(selectedNodeId));
		// revealProperties is read for the add that asks for it
		// eslint-disable-next-line react-hooks/exhaustive-deps
	}, [adds, fetchQuery, selectedNodeId]);

	/** An add to `parentId`: `Added condition to "All of these (and)"` */
	const add =
		(what: string, action: (parentId: NodeId) => void, focus: AddFocus = "field") =>
		(parentId: NodeId) => {
			const parent = findNodeById(builder.fetchQuery, parentId);
			if (
				parent?.type !== "entity" &&
				parent?.type !== "link-entity" &&
				parent?.type !== "filter"
			)
				return;
			changeWithUndo(`Added ${what} to "${nameOf(parent)}"`, () => action(parentId));
			pendingFocus.current = focus;
			added();
		};

	const addWithFocus = (title: string, focus: AddFocus, action: () => void) => {
		changeWithUndo(title, action);
		pendingFocus.current = focus;
		added();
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
			// It goes into an "and" filter, a new one if need be
			onFilterOnAttribute: (id) =>
				addWithFocus(
					`Added condition to "${filterName({ conjunction: "and" }, labels)}"`,
					"value",
					() => builder.filterOnAttribute(id),
				),
			onOrderByAttribute: (id) => {
				const { fetchQuery } = builder;
				const attribute = findNodeById(fetchQuery, id);
				if (!fetchQuery || attribute?.type !== "attribute") return;
				const plan = orderByAttribute(fetchQuery, attribute);
				if ("reason" in plan) return;
				const parent = findNodeById(fetchQuery, plan.parentId);
				if (parent?.type !== "entity" && parent?.type !== "link-entity") return;
				addWithFocus(`Added order to "${nameOf(parent)}"`, "field", () =>
					builder.addOrderBy(plan),
				);
			},
		},
		removeNode: ({ id, descendants }, label) =>
			changeWithUndo(deletedText(label, descendants), () => builder.removeNode(id)),
		duplicateNode: (id, label) => {
			// Off in the menu, with this reason; Ctrl+D says it too
			const node = findNodeById(builder.fetchQuery, id);
			const reason =
				builder.fetchQuery &&
				node &&
				isDuplicable(builder.fetchQuery, node) &&
				duplicateReason(builder.fetchQuery, node);
			if (reason) {
				notify.warning({ title: `Can't duplicate "${label}"`, body: reason });
				return;
			}
			changeWithUndo(`Duplicated "${label}"`, () => builder.duplicateNode(id));
			pendingFocus.current = "row";
			added();
		},
		moveNode: (id, place, title) => changeWithUndo(title, () => builder.moveNode(id, place)),
		stepNode: (id, place) => builder.moveNode(id, place, { stepped: true }),
		copyNode: (id, label) => {
			const node = findNodeById(builder.fetchQuery, id);
			if (!node || node.type === "fetch") return;
			void copy(generateNodeFetchXml(node), `the FetchXML of "${label}"`);
		},
		updateAttributes: (parentId, attributeNames) => {
			const parent = findNodeById(builder.fetchQuery, parentId);
			if (parent?.type !== "entity" && parent?.type !== "link-entity") return;
			const before = new Set(parent.attributes.map((a) => a.name));
			const same =
				before.size === attributeNames.length && attributeNames.every((n) => before.has(n));
			// Applied with nothing changed: no undo step and nothing to say. Either way focus goes back
			// to what opened the dialog (#186).
			if (same) return;
			changeWithUndo(`Changed the attributes of "${nameOf(parent)}"`, () =>
				builder.updateAttributes(parentId, attributeNames),
			);
		},
	};
}
