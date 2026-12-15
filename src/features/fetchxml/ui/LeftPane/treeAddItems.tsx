/**
 * What can be added to a tree node (#24): the row's "+" menu, its context menu and the tree
 * toolbar's Add (#283) list the same items from here, until #282's shared tree menu replaces them.
 */
import { Fragment, type ReactElement } from "react";
import { MenuItem } from "@fluentui/react-components";
import {
	ArrowSort20Regular,
	CheckboxChecked20Regular,
	ColumnTriple20Regular,
	Filter20Regular,
	MathSymbols20Regular,
	TableLink20Regular,
	TextAdd20Regular,
} from "@fluentui/react-icons";
import type { EntityNode, FilterNode, LinkEntityNode, NodeId } from "../../model/nodes";
import type { TreeRowNode } from "../../model/treeLabels";
import { NON_RETURNING_LINK_TYPES } from "../../model/fetchxmlRules";
import { withReason } from "../../../../shared/components/WithReason";

/** An item of a node's Add menu (#24) */
export interface AddItem {
	key: string;
	label: string;
	icon: ReactElement;
	/** Why it can't be added here: the item is shown disabled, with this in its Tooltip (#279) */
	disabledReason?: string;
	onClick: () => void;
}

/** What the Add items do */
export interface TreeAddHandlers {
	onAddAttribute: (parentId: NodeId) => void;
	onAddAllAttributes: (parentId: NodeId) => void;
	onAddOrder: (parentId: NodeId) => void;
	onAddFilter: (parentId: NodeId) => void;
	onAddSubfilter: (filterId: NodeId) => void;
	onAddCondition: (filterId: NodeId) => void;
	onAddLinkEntity: (parentId: NodeId) => void;
	/** Select attributes…: opens the tree's attribute picker for the entity or link-entity */
	onSelectAttributes: (entity: EntityNode | LinkEntityNode) => void;
}

/** The Add items of an entity or link-entity, in the order of #24 */
function entityAddItems(entity: EntityNode | LinkEntityNode, on: TreeAddHandlers): AddItem[] {
	// exists / in / any / not any / all / not all return nothing: attributes and orders fail (0x80041121)
	const canHaveAttributes =
		entity.type === "entity" || !NON_RETURNING_LINK_TYPES.has(entity.linkType);
	// Only one top-level filter per entity / link-entity
	const hasFilter = entity.filters.length > 0;
	const noAttributes = canHaveAttributes
		? undefined
		: `This ${entity.type === "link-entity" ? `"${entity.linkType}" ` : ""}link returns no attributes, so it can't have attributes or sorts`;
	const oneFilter = hasFilter
		? `This ${entity.type === "link-entity" ? "link-entity" : "entity"} already has a filter. Add conditions to it, or add a sub-filter`
		: undefined;
	return [
		{
			key: "all",
			label: "All attributes",
			icon: <ColumnTriple20Regular />,
			disabledReason: noAttributes,
			onClick: () => on.onAddAllAttributes(entity.id),
		},
		{
			key: "select",
			label: "Select attributes…",
			icon: <CheckboxChecked20Regular />,
			disabledReason: noAttributes,
			onClick: () => on.onSelectAttributes(entity),
		},
		{
			key: "blank",
			label: "Blank attribute",
			icon: <TextAdd20Regular />,
			disabledReason: noAttributes,
			onClick: () => on.onAddAttribute(entity.id),
		},
		{
			key: "order",
			label: "Order by",
			icon: <ArrowSort20Regular />,
			disabledReason: noAttributes,
			onClick: () => on.onAddOrder(entity.id),
		},
		{
			key: "filter",
			label: "Filter",
			icon: <Filter20Regular />,
			disabledReason: oneFilter,
			onClick: () => on.onAddFilter(entity.id),
		},
		{
			key: "link",
			label: "Link-entity",
			icon: <TableLink20Regular />,
			onClick: () => on.onAddLinkEntity(entity.id),
		},
	];
}

function filterAddItems(filter: FilterNode, on: TreeAddHandlers): AddItem[] {
	return [
		{
			key: "condition",
			label: "Condition",
			icon: <MathSymbols20Regular />,
			onClick: () => on.onAddCondition(filter.id),
		},
		{
			key: "subfilter",
			label: "Sub-filter",
			icon: <Filter20Regular />,
			onClick: () => on.onAddSubfilter(filter.id),
		},
		{
			key: "link",
			label: "Link-entity (any/not any/all)",
			icon: <TableLink20Regular />,
			onClick: () => on.onAddLinkEntity(filter.id),
		},
	];
}

/**
 * The Add items of a node: entities, link-entities and filters have some; undefined for the rest
 * (the query, attributes, sorts and conditions)
 */
export function addItemsFor(node: TreeRowNode, on: TreeAddHandlers): AddItem[] | undefined {
	if (node.type === "entity" || node.type === "link-entity") return entityAddItems(node, on);
	if (node.type === "filter") return filterAddItems(node, on);
	return undefined;
}

/** The items as MenuItems; one that can't be added is disabled and says why (#279) */
export function renderAddMenuItems(items: AddItem[]) {
	return items.map((item) => (
		<Fragment key={item.key}>
			{withReason(
				<MenuItem icon={item.icon} disabled={!!item.disabledReason} onClick={item.onClick}>
					{item.label}
				</MenuItem>,
				item.disabledReason,
				"after",
			)}
		</Fragment>
	));
}
