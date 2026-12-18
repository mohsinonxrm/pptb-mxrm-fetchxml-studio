/** What the Properties header and the drawer call the selected node (#284) */
import type { AttributeMetadata } from "../../features/fetchxml/api/pptbClient";
import type { TreeLabels } from "../../features/fetchxml/model/displaySettings";
import type { FetchNode } from "../../features/fetchxml/model/nodes";
import { nodeTitle, type NodeNames } from "../../features/fetchxml/model/nodeTitle";
import { displayNameOf, type TreeRowNode } from "../../features/fetchxml/model/treeLabels";
import { entityDisplayNameOf } from "../../features/fetchxml/state/cache";

/** The names the header reads: display names, or logical ones by Settings › Tree labels */
export const headerNames = (
	attributeMetadata: Map<string, Map<string, AttributeMetadata>> | undefined,
	labels: TreeLabels,
): NodeNames => ({
	entity: entityDisplayNameOf,
	attribute: (entity, attribute) => displayNameOf(attributeMetadata?.get(entity)?.get(attribute)),
	labels,
});

/** The heading for a node, for the drawer's title and the narrow layout's selection bar too */
export function propertiesTitle(
	fetchQuery: FetchNode | null,
	node: TreeRowNode | null,
	names: NodeNames,
): string {
	return fetchQuery && node ? nodeTitle(fetchQuery, node, names) : "Nothing selected";
}
