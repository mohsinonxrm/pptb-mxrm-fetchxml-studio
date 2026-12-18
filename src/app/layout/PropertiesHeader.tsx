/**
 * The Properties header for the selected node (#284): its title, path, errors and menu, read from the
 * query as it is now. The tree's commands run it, so Duplicate, Copy FetchXML and Delete do here what
 * they do on the node's row.
 */
import { useMemo, type ReactNode } from "react";
import type { AttributeMetadata } from "../../features/fetchxml/api/pptbClient";
import type { TreeLabels } from "../../features/fetchxml/model/displaySettings";
import { validateQueryRules } from "../../features/fetchxml/model/fetchxmlRules";
import type { FetchNode, NodeId } from "../../features/fetchxml/model/nodes";
import { nodePath, nodeTitle } from "../../features/fetchxml/model/nodeTitle";
import { headerNames } from "./propertiesTitle";
import {
	NODE_ICONS,
	attributeIcon,
	type TreeIcon,
	type TreeIconStyle,
} from "../../features/fetchxml/model/treeIcons";
import type { TreeRowNode } from "../../features/fetchxml/model/treeLabels";
import { treeMenuFor, type TreeMenuActions } from "../../features/fetchxml/model/treeMenu";
import { nodeEntities } from "../../features/fetchxml/model/advisories";
import { entityDisplayNameOf, sortIssueOf } from "../../features/fetchxml/state/cache";
import { InspectorHeader } from "../../features/fetchxml/ui/LeftPane/PropertiesPanel/InspectorHeader";
import { TreeNodeIcon } from "../../features/fetchxml/ui/LeftPane/TreeNodeIcon";
import { useKnownEntities } from "../../features/fetchxml/state/useKnownEntities";

export interface PropertiesHeaderProps {
	fetchQuery: FetchNode | null;
	selectedNode: TreeRowNode | null;
	attributeMetadata?: Map<string, Map<string, AttributeMetadata>>;
	labels: TreeLabels;
	iconStyle: TreeIconStyle;
	actions: TreeMenuActions;
	onSelect: (id: NodeId) => void;
	pathOnly?: boolean;
	extra?: ReactNode;
}

function iconOf(
	fetch: FetchNode,
	node: TreeRowNode,
	attributeMetadata: PropertiesHeaderProps["attributeMetadata"],
): TreeIcon {
	switch (node.type) {
		case "fetch":
			return NODE_ICONS.fetch;
		case "entity":
			return NODE_ICONS.entity;
		case "link-entity":
			return NODE_ICONS.linkEntity;
		case "all-attributes":
			return NODE_ICONS.allAttributes;
		case "filter":
			return NODE_ICONS.filter;
		case "condition":
			return NODE_ICONS.condition;
		case "order":
			return node.descending ? NODE_ICONS.orderDescending : NODE_ICONS.orderAscending;
		case "attribute": {
			const owner = nodeEntities(fetch).get(node.id)?.name;
			const meta = owner ? attributeMetadata?.get(owner)?.get(node.name) : undefined;
			return { role: "column", icon: attributeIcon(meta) };
		}
	}
}

const KIND: Record<string, string> = {
	entity: "entity",
	"link-entity": "link-entity",
	"all-attributes": "node",
	attribute: "attribute",
	order: "sort",
	filter: "filter",
	condition: "condition",
};

export function PropertiesHeader({
	fetchQuery,
	selectedNode,
	attributeMetadata,
	labels,
	iconStyle,
	actions,
	onSelect,
	pathOnly,
	extra,
}: PropertiesHeaderProps) {
	// Entity names that arrive later are shown, as the tree shows them (#449)
	useKnownEntities();
	const errors = useMemo(
		() =>
			fetchQuery ? validateQueryRules(fetchQuery).filter((f) => f.severity === "error") : [],
		[fetchQuery],
	);
	if (!fetchQuery || !selectedNode) return null;
	const names = headerNames(attributeMetadata, labels);
	const { role, icon } = iconOf(fetchQuery, selectedNode, attributeMetadata);
	return (
		<InspectorHeader
			icon={<TreeNodeIcon role={role} icon={icon} iconStyle={iconStyle} />}
			title={nodeTitle(fetchQuery, selectedNode, names)}
			path={nodePath(fetchQuery, selectedNode.id, names)}
			onSelect={onSelect}
			errorCount={errors.filter((f) => f.nodeId === selectedNode.id).length}
			menu={
				selectedNode.type === "fetch"
					? undefined
					: () =>
							treeMenuFor(
								fetchQuery,
								selectedNode,
								labels === "logical" ? undefined : entityDisplayNameOf,
								sortIssueOf,
							).filter((section) => section.key !== "add")
			}
			menuActions={actions}
			kind={KIND[selectedNode.type]}
			pathOnly={pathOnly}
			extra={extra}
		/>
	);
}
