/**
 * Utility functions for traversing and querying FetchXML tree nodes
 */

import type { FetchNode, EntityNode, LinkEntityNode, NodeId, FilterNode, OrderNode } from "./nodes";

/**
 * What a root condition's or attribute order's `entityname` names, as Dataverse resolves it: the
 * root entity's name means the root entity; otherwise a link-entity's alias, then a link-entity's
 * name. Verified live (#401, 2026-11-26 and 2026-12-14): in a self-join (a link-entity with the root
 * entity's name, such as account to account through parentaccountid), a root order with entityname
 * = the root's name sorts the root; with a contact link-entity aliased "account", entityname="account"
 * is the account root too (fullname fails with 0x80041103, accountnumber works). An aggregate
 * order's alias is looked up differently (aliasOrderLink).
 *
 * `links` are the link-entities the caller lets entityname name. By name, the first one that has it,
 * or none when `uniqueName` is set and more than one has it. Undefined when nothing matches.
 */
export function resolveEntityname(
	fetch: FetchNode,
	links: readonly LinkEntityNode[],
	entityname: string,
	uniqueName = false,
): EntityNode | LinkEntityNode | undefined {
	if (entityname === fetch.entity.name) return fetch.entity;
	const aliased = links.find((l) => l.alias === entityname);
	if (aliased) return aliased;
	const named = links.filter((l) => l.name === entityname);
	return uniqueName && named.length > 1 ? undefined : named[0];
}

/**
 * The link-entity an aggregate `<order alias>` with `entityname` takes its alias from: the one with
 * that alias, else the one with that name, even when it's the root entity's name. Verified live
 * (2026-12-14, #401): with a self-join, aliased or not, a root `<order alias="pname"
 * entityname="account">` finds pname on the account link-entity, and with a contact link-entity
 * aliased "account" it finds the contact's alias. Undefined when no link-entity has that alias or
 * name; the alias is then looked up on the root entity.
 */
export function aliasOrderLink(
	links: readonly LinkEntityNode[],
	entityname: string,
): LinkEntityNode | undefined {
	return links.find((l) => l.alias === entityname) ?? links.find((l) => l.name === entityname);
}

/** The joined link-entities, at any depth, in document order (not link-entities inside filters). */
export function joinedLinkEntities(fetch: FetchNode): LinkEntityNode[] {
	const visit = (container: EntityNode | LinkEntityNode): LinkEntityNode[] =>
		container.links.flatMap((link) => [link, ...visit(link)]);
	return visit(fetch.entity);
}

/**
 * A self-join link-entity (#401): no alias, and the root entity's name. A condition's or attribute
 * order's entityname can't name it, because the root's name means the root entity (resolveEntityname).
 */
export function isUnaliasedSelfJoin(fetch: FetchNode, link: LinkEntityNode): boolean {
	return !link.alias && link.name === fetch.entity.name;
}

/**
 * Information about a link-entity that can be referenced in entityname attribute
 */
export interface LinkEntityReference {
	/** The alias if specified, otherwise the entity logical name */
	identifier: string;
	/** The entity logical name */
	entityName: string;
	/** The alias (if specified) */
	alias?: string;
	/** Display label for the UI (e.g., "contact_alias (contact)") */
	displayLabel: string;
	/** The node ID of the link-entity */
	nodeId: NodeId;
}

/**
 * Recursively collects all link-entity references from the FetchXML tree.
 * These can be used in the entityname attribute of conditions.
 *
 * @param node - The FetchNode to traverse
 * @returns Array of LinkEntityReference objects
 */
export function collectLinkEntityReferences(node: FetchNode | null): LinkEntityReference[] {
	if (!node?.entity) {
		return [];
	}

	const references: LinkEntityReference[] = [];

	function collectFromEntity(entity: EntityNode | LinkEntityNode): void {
		// For link-entities, add them as references
		if (entity.type === "link-entity") {
			const linkEntity = entity as LinkEntityNode;
			const identifier = linkEntity.alias || linkEntity.name;
			references.push({
				identifier,
				entityName: linkEntity.name,
				alias: linkEntity.alias,
				displayLabel: linkEntity.alias
					? `${linkEntity.alias} (${linkEntity.name})`
					: linkEntity.name,
				nodeId: linkEntity.id,
			});
		}

		// Recursively process nested link-entities
		if (entity.links) {
			for (const link of entity.links) {
				collectFromEntity(link);
			}
		}
	}

	// Start from root entity's links
	for (const link of node.entity.links) {
		collectFromEntity(link);
	}

	return references;
}

/**
 * Determines if a condition is within the root entity's filter tree.
 * Conditions in root entity filters can use entityname to reference link-entities.
 *
 * @param fetchNode - The FetchNode to search in
 * @param conditionId - The ID of the condition to find
 * @returns True if the condition is in the root entity's filter tree
 */
export function isConditionInRootEntityFilter(
	fetchNode: FetchNode | null,
	conditionId: NodeId,
): boolean {
	if (!fetchNode?.entity) {
		return false;
	}

	// Check if condition exists in root entity's filters
	function checkInFilters(filters: FilterNode[]): boolean {
		for (const filter of filters) {
			// Check conditions in this filter
			for (const condition of filter.conditions) {
				if (condition.id === conditionId) {
					return true;
				}
			}
			// Recursively check subfilters
			if (checkInFilters(filter.subfilters)) {
				return true;
			}
		}
		return false;
	}

	return checkInFilters(fetchNode.entity.filters);
}

/**
 * Finds the parent entity or link-entity for a given node ID: the logical name of the entity or
 * link-entity that holds it. For a link-entity, that's the one it joins from (#345).
 *
 * @param fetchNode - The FetchNode to search in
 * @param nodeId - The ID of the node to find the parent for
 * @returns The entity/link-entity name or null if not found
 */
export function findParentEntityForNode(
	fetchNode: FetchNode | null,
	nodeId: NodeId,
): string | null {
	if (!fetchNode?.entity) {
		return null;
	}

	function findInEntity(
		entity: EntityNode | LinkEntityNode,
		targetId: NodeId,
		parentName: string,
	): string | null {
		// Check in attributes
		for (const attr of entity.attributes) {
			if (attr.id === targetId) return parentName;
		}

		// Check in orders
		if ("orders" in entity) {
			for (const order of entity.orders) {
				if (order.id === targetId) return parentName;
			}
		}

		// Check in filters and conditions
		for (const filter of entity.filters) {
			const result = findInFilter(filter, targetId, parentName);
			if (result) return result;
		}

		// Check in nested link-entities: a link-entity's own children belong to it, so recurse with
		// its logical name (never its alias, which isn't a table) (#345)
		for (const link of entity.links) {
			if (link.id === targetId) return parentName;
			const result = findInEntity(link, targetId, link.name);
			if (result) return result;
		}

		return null;
	}

	function findInFilter(filter: FilterNode, targetId: NodeId, parentName: string): string | null {
		if (filter.id === targetId) return parentName;

		for (const condition of filter.conditions) {
			if (condition.id === targetId) return parentName;
		}

		for (const subfilter of filter.subfilters) {
			const result = findInFilter(subfilter, targetId, parentName);
			if (result) return result;
		}

		// Link-entities in a filter (any / not any / all / not all) join from the filter's entity
		for (const link of filter.links ?? []) {
			if (link.id === targetId) return parentName;
			const result = findInEntity(link, targetId, link.name);
			if (result) return result;
		}

		return null;
	}

	// Check if it's the fetch or entity node itself
	if (fetchNode.id === nodeId) return null;
	if (fetchNode.entity.id === nodeId) return fetchNode.entity.name;

	return findInEntity(fetchNode.entity, nodeId, fetchNode.entity.name);
}

/**
 * The entity or link-entity a link-entity joins from: the one whose links, or whose filter's
 * links (any / not any / all / not all), hold it. Null when the link-entity isn't in the query.
 */
export function findLinkEntityParent(
	fetchNode: FetchNode | null,
	linkId: NodeId,
): EntityNode | LinkEntityNode | null {
	if (!fetchNode?.entity) return null;
	const inFilter = (
		filter: FilterNode,
		owner: EntityNode | LinkEntityNode,
	): EntityNode | LinkEntityNode | null => {
		for (const sub of filter.subfilters) {
			const found = inFilter(sub, owner);
			if (found) return found;
		}
		for (const link of filter.links ?? []) {
			if (link.id === linkId) return owner;
			const found = inContainer(link);
			if (found) return found;
		}
		return null;
	};
	const inContainer = (
		container: EntityNode | LinkEntityNode,
	): EntityNode | LinkEntityNode | null => {
		for (const filter of container.filters) {
			const found = inFilter(filter, container);
			if (found) return found;
		}
		for (const link of container.links) {
			if (link.id === linkId) return container;
			const found = inContainer(link);
			if (found) return found;
		}
		return null;
	};
	return inContainer(fetchNode.entity);
}

/**
 * A link-entity Add > Link-entity inserted (entity `new_entity`, from `id_field`, to
 * `parent_id_field`) whose entity isn't set yet: still `new_entity` with from or to still at its
 * placeholder (picking only the To attribute doesn't make it a table). Nothing can be loaded for it
 * (#345). A real `new_entity` table with real from / to isn't a placeholder.
 */
export function isPlaceholderLinkEntity(link: LinkEntityNode): boolean {
	return (
		link.name === "new_entity" && (link.from === "id_field" || link.to === "parent_id_field")
	);
}

/** A condition or order that refers to a link-entity by its alias */
export interface LinkAliasReference {
	nodeId: NodeId;
	/** `entityname` (condition or order), or the qualifier of a condition's `valueof` */
	field: "entityname" | "valueof";
	/** For valueof: the attribute after "alias." */
	attribute?: string;
}

/**
 * The conditions (entityname, valueof "alias.attribute") and orders (entityname) anywhere in the
 * query that refer to a link-entity by its alias, so renaming the alias can update them, as Parse
 * to tree does for corrected aliases. Empty when the alias doesn't name that link-entity alone (a
 * duplicate alias, or the root entity's name): those references can't be told apart.
 */
export function findLinkAliasReferences(
	fetchNode: FetchNode | null,
	linkId: NodeId,
	alias: string,
): LinkAliasReference[] {
	if (!fetchNode?.entity || !alias || alias === fetchNode.entity.name) return [];
	if (collectAllLinkEntities(fetchNode).some((l) => l.id !== linkId && l.alias === alias))
		return [];
	const refs: LinkAliasReference[] = [];
	for (const filter of collectAllFilters(fetchNode)) {
		for (const condition of filter.conditions) {
			if (condition.entityname === alias)
				refs.push({ nodeId: condition.id, field: "entityname" });
			if (condition.valueof?.startsWith(`${alias}.`)) {
				refs.push({
					nodeId: condition.id,
					field: "valueof",
					attribute: condition.valueof.slice(alias.length + 1),
				});
			}
		}
	}
	const visitContainer = (container: EntityNode | LinkEntityNode) => {
		for (const order of container.orders) {
			if (order.entityname === alias) refs.push({ nodeId: order.id, field: "entityname" });
		}
		container.links.forEach(visitContainer);
		container.filters.forEach(visitFilter);
	};
	const visitFilter = (filter: FilterNode) => {
		filter.subfilters.forEach(visitFilter);
		filter.links?.forEach(visitContainer);
	};
	visitContainer(fetchNode.entity);
	return refs;
}

/**
 * Entities referenced by a query, used to drive metadata loading.
 */
export interface QueryEntities {
	/** Logical name of the root <entity>, or null when there is no query. */
	rootEntityName: string | null;
	/** Unique entity logical names: the root first, then link-entities in document order. */
	entityNames: string[];
	/**
	 * Stable key for effect dependencies. Includes the root explicitly, so swapping which table
	 * is the root (with the same set of tables) still changes the key.
	 */
	key: string;
}

/**
 * Collect the root entity and all link-entity names (recursively) from a query.
 *
 * The root is always taken from `fetchQuery.entity.name`, never from the position in a sorted
 * list. The returned arrays are fresh copies, so callers may sort them without side effects (#54).
 */
export function getQueryEntities(fetchQuery: FetchNode | null): QueryEntities {
	const rootEntityName = fetchQuery?.entity?.name || null;
	if (!fetchQuery || !rootEntityName) {
		return { rootEntityName: null, entityNames: [], key: "" };
	}

	const names = new Set<string>([rootEntityName]);
	const collectFromLinks = (links: LinkEntityNode[] | undefined) => {
		links?.forEach((link) => {
			if (link.name) names.add(link.name);
			collectFromLinks(link.links);
		});
	};
	collectFromLinks(fetchQuery.entity.links);

	const entityNames = Array.from(names);
	const key = `${rootEntityName}|${[...entityNames].sort().join(",")}`;
	return { rootEntityName, entityNames, key };
}

/** Where a node sits in the query (#90b property editors). */
export interface NodeContainer {
	/** The entity or link-entity whose attributes / orders / filters hold the node */
	container: EntityNode | LinkEntityNode;
	/** The container is the root <entity> */
	isRoot: boolean;
	/** For filters: nesting level within the container, starting at 1 for its own filter */
	filterDepth?: number;
}

/**
 * Find the entity or link-entity that holds a node (attribute, order, filter or condition),
 * including link-entities nested in filters (any / not any / all / not all).
 */
export function findNodeContainer(
	fetchNode: FetchNode | null,
	nodeId: NodeId,
): NodeContainer | null {
	if (!fetchNode?.entity) return null;
	let found: NodeContainer | null = null;

	const visitFilter = (
		filter: FilterNode,
		container: EntityNode | LinkEntityNode,
		isRoot: boolean,
		depth: number,
	) => {
		if (found) return;
		if (filter.id === nodeId || filter.conditions.some((c) => c.id === nodeId)) {
			found = { container, isRoot, filterDepth: depth };
			return;
		}
		filter.subfilters.forEach((f) => visitFilter(f, container, isRoot, depth + 1));
		filter.links?.forEach((l) => visitContainer(l, false));
	};
	const visitContainer = (container: EntityNode | LinkEntityNode, isRoot: boolean) => {
		if (found) return;
		if (
			container.attributes.some((a) => a.id === nodeId) ||
			container.orders.some((o) => o.id === nodeId)
		) {
			found = { container, isRoot };
			return;
		}
		container.filters.forEach((f) => visitFilter(f, container, isRoot, 1));
		container.links.forEach((l) => visitContainer(l, false));
	};
	visitContainer(fetchNode.entity, true);
	return found;
}

/** Every link-entity in the query, including those nested in other links and in filters. */
export function collectAllLinkEntities(fetchNode: FetchNode | null): LinkEntityNode[] {
	if (!fetchNode?.entity) return [];
	const out: LinkEntityNode[] = [];
	const visitFilter = (filter: FilterNode) => {
		filter.subfilters.forEach(visitFilter);
		filter.links?.forEach(visitContainer);
	};
	const visitContainer = (container: EntityNode | LinkEntityNode) => {
		if (container.type === "link-entity") out.push(container);
		container.filters.forEach(visitFilter);
		container.links.forEach(visitContainer);
	};
	visitContainer(fetchNode.entity);
	return out;
}

/** Every filter in the query (any container). */
export function collectAllFilters(fetchNode: FetchNode | null): FilterNode[] {
	if (!fetchNode?.entity) return [];
	const out: FilterNode[] = [];
	const visitFilter = (filter: FilterNode) => {
		out.push(filter);
		filter.subfilters.forEach(visitFilter);
		filter.links?.forEach(visitContainer);
	};
	const visitContainer = (container: EntityNode | LinkEntityNode) => {
		container.filters.forEach(visitFilter);
		container.links.forEach(visitContainer);
	};
	visitContainer(fetchNode.entity);
	return out;
}

/**
 * Orders that sort by `alias` from a container's attributes, using the scope Dataverse applies to
 * aggregate order aliases: orders in the same entity / link-entity, plus root orders whose
 * `entityname` names that link-entity (#90b: renaming an alias updates these orders).
 */
export function findOrdersUsingAlias(
	fetchNode: FetchNode | null,
	container: EntityNode | LinkEntityNode,
	alias: string,
): OrderNode[] {
	if (!fetchNode?.entity || !alias) return [];
	const inScope = container.orders.filter(
		(o) =>
			o.alias === alias &&
			(container.type === "link-entity" ||
				!o.entityname ||
				// The root's name with no joined link-entity of that alias or name: the root's alias (#401)
				(o.entityname === fetchNode.entity.name &&
					!aliasOrderLink(joinedLinkEntities(fetchNode), o.entityname))),
	);
	if (container.type === "link-entity") {
		const names = new Set([container.alias, container.name].filter(Boolean));
		inScope.push(
			...fetchNode.entity.orders.filter(
				(o) => o.alias === alias && o.entityname && names.has(o.entityname),
			),
		);
	}
	return inScope;
}
