/**
 * What the Properties header calls the selected node and the nodes above it (#284): "Condition ·
 * Annual Revenue", and the path "Query › Account › Filter (and) › Annual Revenue". Display names,
 * or logical names by Settings › Tree labels (#442), as the tree shows them.
 */
import type { TreeLabels } from "./displaySettings";
import type { FetchNode, NodeId } from "./nodes";
import { nodeEntities } from "./advisories";
import { pathTo } from "../state/builderHistory";
import { findNodeById } from "../state/builderReducer";
import type { TreeRowNode } from "./treeLabels";

export interface NodeNames {
	/** An entity's display name, by its logical name */
	entity: (logicalName: string) => string | undefined;
	/** An attribute's display name, by its entity's and its own logical names */
	attribute: (entityName: string, attributeName: string) => string | undefined;
	labels?: TreeLabels;
}

const prefix = (entityname: string | undefined) => (entityname ? `${entityname}.` : "");

/** What a node is called in the path: "Account", "Contact (pc)", "Filter (and)", "Annual Revenue" */
export function nodeCrumb(fetch: FetchNode, node: TreeRowNode, names: NodeNames): string {
	const logical = names.labels === "logical";
	const entityName = (logicalName: string) =>
		(!logical && logicalName && names.entity(logicalName)) || logicalName || "(no entity)";
	const attributeName = (attribute: string | undefined) => {
		if (!attribute) return "(no attribute)";
		const owner = nodeEntities(fetch).get(node.id)?.name;
		return (!logical && owner && names.attribute(owner, attribute)) || attribute;
	};
	switch (node.type) {
		case "fetch":
			return "Query";
		case "entity":
			return entityName(node.name);
		case "link-entity":
			// An alias that's its name adds nothing
			return `${entityName(node.name)}${node.alias && node.alias !== node.name ? ` (${node.alias})` : ""}`;
		case "all-attributes":
			return "All attributes";
		case "filter":
			return `Filter (${node.conjunction})`;
		// As the tree reads them: "Account Name (as a1)", "pc.Full Name" (#283)
		case "attribute":
			return `${attributeName(node.name)}${node.alias ? ` (as ${node.alias})` : ""}`;
		case "condition":
			return `${prefix(node.entityname)}${attributeName(node.attribute)}`;
		case "order":
			return node.attribute
				? `${prefix(node.entityname)}${attributeName(node.attribute)}`
				: node.alias || "(no attribute)";
	}
}

const KIND: Partial<Record<TreeRowNode["type"], string>> = {
	entity: "Entity",
	"link-entity": "Link-entity",
	attribute: "Attribute",
	condition: "Condition",
	order: "Sort",
};

/** The Properties heading: "Condition · Annual Revenue", "Query options", "Filter (and)" */
export function nodeTitle(fetch: FetchNode, node: TreeRowNode, names: NodeNames): string {
	if (node.type === "fetch") return "Query options";
	const kind = KIND[node.type];
	const crumb = nodeCrumb(fetch, node, names);
	return kind ? `${kind} · ${crumb}` : crumb;
}

/** The nodes from the query down to this one, each with what the path calls it */
export function nodePath(
	fetch: FetchNode,
	nodeId: NodeId,
	names: NodeNames,
): { id: NodeId; label: string }[] {
	return (pathTo(fetch, nodeId) ?? [])
		.slice()
		.reverse()
		.flatMap((id) => {
			const node = findNodeById(fetch, id) as TreeRowNode | null;
			return node ? [{ id, label: nodeCrumb(fetch, node, names) }] : [];
		});
}
