/**
 * The query tree's one menu (#282): what each node's menu holds, as data. Five hosts render it:
 * right-click, Shift+F10, the Menu key and the row's More actions button show all of it, and the
 * tree toolbar's Add shows its "add" section (ui/LeftPane/TreeMenu.tsx). Nothing else lists what can
 * be done to a node, so the hosts can't drift apart.
 *
 * Sections in order: what can be added ("Add to Account"), commands on the node itself, then Delete
 * on its own, last. A command that can't act here stays in the menu with its reason (#279).
 */
import type { EntityNode, FetchNode, FilterNode, LinkEntityNode, NodeId } from "./nodes";
import { NON_RETURNING_LINK_TYPES } from "./fetchxmlRules";
import { collectAllFilters, findNodeContainer } from "./treeUtils";
import { containerName, deleteTargetOf, type DeleteTarget, type TreeRowNode } from "./treeLabels";

export type TreeMenuItemKey =
	| "all-attributes"
	| "select-attributes"
	| "attribute"
	| "order"
	| "filter"
	| "condition"
	| "sub-filter"
	| "link-entity"
	| "change-entity"
	| "delete";

/** The adds that create a node, by what they add to */
export interface TreeAddActions {
	onAddAttribute: (parentId: NodeId) => void;
	onAddAllAttributes: (parentId: NodeId) => void;
	onAddOrder: (parentId: NodeId) => void;
	onAddFilter: (parentId: NodeId) => void;
	onAddSubfilter: (filterId: NodeId) => void;
	onAddCondition: (filterId: NodeId) => void;
	onAddLinkEntity: (parentId: NodeId) => void;
}

/** What the menu's items do, whichever host shows them */
export interface TreeMenuActions extends TreeAddActions {
	/** Select attributes…: opens the attribute picker for the entity or link-entity */
	onSelectAttributes: (entity: EntityNode | LinkEntityNode) => void;
	/** Change entity… (#280): opens the root row's picker */
	onChangeEntity: () => void;
	onDelete: (target: DeleteTarget) => void;
}

export interface TreeMenuItem {
	key: TreeMenuItemKey;
	label: string;
	/** The key that does the same on a focused row, shown after the label */
	shortcut?: string;
	/** Destructive: danger text */
	danger?: boolean;
	/** It opens a dialog or a popover */
	opensDialog?: boolean;
	/** Why it can't act here: the item is shown disabled, with this in its Tooltip (#279) */
	disabledReason?: string;
	run: (actions: TreeMenuActions) => void;
}

export interface TreeMenuSection {
	/** "add" is the part the tree toolbar's Add shows */
	key: "add" | "node" | "delete";
	header?: string;
	items: TreeMenuItem[];
}

/** Why the root entity's Delete can't act (the row's menu and the tree toolbar) */
export const ROOT_DELETE_REASON = "The root entity can't be deleted. Use Change entity… instead";

/** An entity's display name by its logical name, when its metadata is loaded */
export type DisplayNameOf = (logicalName: string) => string | undefined;

/**
 * Why an entity or link-entity can't have attributes or sorts, if it can't: exists / in / any /
 * not any / all / not all return nothing, so both fail (0x80041121)
 */
function noAttributesReason(owner: EntityNode | LinkEntityNode): string | undefined {
	return owner.type === "link-entity" && NON_RETURNING_LINK_TYPES.has(owner.linkType)
		? `This "${owner.linkType}" link returns no attributes, so it can't have attributes or sorts`
		: undefined;
}

/**
 * The filter a new condition goes into. The tree makes one per entity or link-entity, but FetchXML can
 * hold several, each narrowing the results: an "and" filter first (a condition in an "or" widens
 * them), and never a quick find filter when there's another, since its conditions are searched as one.
 */
function filterForConditions(entity: EntityNode | LinkEntityNode): FilterNode | undefined {
	const plain = entity.filters.filter((f) => !f.isQuickFindFields);
	return plain.find((f) => f.conjunction === "and") ?? plain[0] ?? entity.filters[0];
}

/** What can be added to an entity or link-entity, in the order of #24 */
function entityItems(entity: EntityNode | LinkEntityNode): TreeMenuItem[] {
	const disabledReason = noAttributesReason(entity);
	// With a filter, conditions go into it: no second one (#282)
	const filter = filterForConditions(entity);
	return [
		{
			key: "all-attributes",
			label: "All attributes",
			disabledReason,
			run: (on) => on.onAddAllAttributes(entity.id),
		},
		{
			key: "select-attributes",
			label: "Select attributes…",
			opensDialog: true,
			disabledReason,
			run: (on) => on.onSelectAttributes(entity),
		},
		{
			key: "attribute",
			label: "Blank attribute",
			disabledReason,
			run: (on) => on.onAddAttribute(entity.id),
		},
		{
			key: "order",
			label: "Order by",
			disabledReason,
			run: (on) => on.onAddOrder(entity.id),
		},
		filter
			? {
					key: "condition",
					label: "Condition (in the existing filter)",
					run: (on) => on.onAddCondition(filter.id),
				}
			: { key: "filter", label: "Filter", run: (on) => on.onAddFilter(entity.id) },
		{
			key: "link-entity",
			label: "Link-entity",
			run: (on) => on.onAddLinkEntity(entity.id),
		},
	];
}

/** "Sub-filter", into a filter: its own row's, and its conditions' rows' */
const subfilterItem = (filter: FilterNode): TreeMenuItem => ({
	key: "sub-filter",
	label: "Sub-filter",
	run: (on) => on.onAddSubfilter(filter.id),
});

/** The "add" section of a node, if anything can be added from it */
function addSection(
	fetch: FetchNode,
	node: TreeRowNode,
	displayNameOf: DisplayNameOf,
): TreeMenuSection | undefined {
	const addTo = (name: string, items: TreeMenuItem[]): TreeMenuSection => ({
		key: "add",
		header: `Add to ${name}`,
		items,
	});
	switch (node.type) {
		case "entity":
		case "link-entity":
			return addTo(containerName(node, displayNameOf), entityItems(node));
		case "filter":
			return addTo("this filter", [
				{
					key: "condition",
					label: "Condition",
					run: (on) => on.onAddCondition(node.id),
				},
				subfilterItem(node),
				{
					key: "link-entity",
					label: "Link-entity (any/not any/all)",
					run: (on) => on.onAddLinkEntity(node.id),
				},
			]);
		case "condition": {
			const filter = collectAllFilters(fetch).find((f) =>
				f.conditions.some((c) => c.id === node.id),
			);
			return (
				filter &&
				addTo("this filter", [
					{
						key: "condition",
						label: "Add condition",
						run: (on) => on.onAddCondition(filter.id),
					},
					subfilterItem(filter),
				])
			);
		}
		case "attribute":
		case "order": {
			const owner = findNodeContainer(fetch, node.id)?.container;
			if (!owner) return undefined;
			const disabledReason = noAttributesReason(owner);
			return addTo(containerName(owner, displayNameOf), [
				node.type === "attribute"
					? {
							key: "attribute",
							label: "Add attribute",
							disabledReason,
							run: (on) => on.onAddAttribute(owner.id),
						}
					: {
							key: "order",
							label: "Add order",
							disabledReason,
							run: (on) => on.onAddOrder(owner.id),
						},
			]);
		}
		default:
			return undefined;
	}
}

/** Whether a node has a menu: every one but the query itself, which has no commands yet (#285) */
export const hasTreeMenu = (node: TreeRowNode): node is Exclude<TreeRowNode, FetchNode> =>
	node.type !== "fetch";

/** The menu of a tree node, section by section; empty for a node without one */
export function treeMenuFor(
	fetch: FetchNode,
	node: TreeRowNode,
	displayNameOf: DisplayNameOf = () => undefined,
): TreeMenuSection[] {
	if (!hasTreeMenu(node)) return [];
	const add = addSection(fetch, node, displayNameOf);
	const target = deleteTargetOf(node);
	return [
		...(add ? [add] : []),
		...(node.type === "entity"
			? [
					{
						key: "node" as const,
						items: [
							{
								key: "change-entity" as const,
								label: "Change entity…",
								opensDialog: true,
								run: (on: TreeMenuActions) => on.onChangeEntity(),
							},
						],
					},
				]
			: []),
		{
			key: "delete",
			items: [
				{
					key: "delete",
					label: "Delete",
					shortcut: "Del",
					danger: true,
					disabledReason: target ? undefined : ROOT_DELETE_REASON,
					run: (on) => target && on.onDelete(target),
				},
			],
		},
	];
}
