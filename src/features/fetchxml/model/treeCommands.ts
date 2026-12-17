/**
 * The tree menu's commands that work from what's already there (#282 part 2, owner decisions of
 * 2026-12-16): Duplicate, Filter on this attribute and Order by this attribute. Pure: they return the
 * changed query, or why they can't act. The menu (treeMenu.ts) shows the reasons; the reducer applies
 * the changes, each as one undo step.
 */
import { generateUniqueAlias, collectTakenAliases } from "./aliasUtils";
import type {
	AttributeNode,
	ConditionNode,
	EntityNode,
	FetchNode,
	FilterNode,
	LinkEntityNode,
	NodeId,
	OrderNode,
} from "./nodes";
import { collectQueryColumns, planSortByColumn, sortedColumns } from "./queryColumns";
import {
	collectAllFilters,
	collectAllLinkEntities,
	findNodeContainer,
	joinedLinkEntities,
	resolveEntityname,
} from "./treeUtils";

export type DuplicableNode = AttributeNode | ConditionNode | FilterNode | LinkEntityNode;

/** An attribute that hasn't been chosen yet */
const isChosen = (attribute: string | undefined): attribute is string =>
	!!attribute && attribute !== "new_attribute";

export const CHOOSE_ATTRIBUTE_REASON = "Choose the attribute first";

// ---- Duplicate

/**
 * Whether a node offers Duplicate: where a copy is of use. An identical attribute in a query that
 * doesn't aggregate returns the same column twice, and an identical sort changes nothing, or fails in
 * an aggregate query (0x80048d16), so those don't.
 */
export function isDuplicable(fetch: FetchNode, node: { type: string }): node is DuplicableNode {
	switch (node.type) {
		case "condition":
		case "filter":
		case "link-entity":
			return true;
		case "attribute":
			return fetch.options.aggregate === true;
		default:
			return false;
	}
}

/** The link-entities in a node, itself included, at any depth */
function linksIn(node: DuplicableNode): LinkEntityNode[] {
	if (node.type === "link-entity")
		return [node, ...node.links.flatMap(linksIn), ...node.filters.flatMap(linksIn)];
	if (node.type === "filter")
		return [...node.links.flatMap(linksIn), ...node.subfilters.flatMap(linksIn)];
	return [];
}

/** Every order in the query, with the container it's in */
const allOrders = (fetch: FetchNode): OrderNode[] => [
	...fetch.entity.orders,
	...collectAllLinkEntities(fetch).flatMap((link) => link.orders),
];

/**
 * Why a node can't be duplicated, if it can't. A filter or a sort can name a join by its entity's name
 * while it's the only join to that entity: with a second one, Dataverse rejects it, whatever aliases
 * the two have (0x80041108, verified live 2026-12-16).
 */
export function duplicateReason(fetch: FetchNode, node: DuplicableNode): string | undefined {
	const joins = joinedLinkEntities(fetch);
	const copied = linksIn(node).filter((link) => link.alias !== link.name && joins.includes(link));
	if (!copied.length) return undefined;
	const used = new Set<string>();
	for (const { conditions } of collectAllFilters(fetch))
		for (const { entityname, valueof } of conditions) {
			if (entityname) used.add(entityname);
			if (valueof?.includes(".")) used.add(valueof.slice(0, valueof.indexOf(".")));
		}
	for (const { entityname } of allOrders(fetch)) if (entityname) used.add(entityname);
	const named = copied.find(
		(link) => used.has(link.name) && resolveEntityname(fetch, joins, link.name, true) === link,
	);
	if (!named) return undefined;
	const which = named === node ? "this link-entity" : `the link-entity ${named.name} inside it`;
	return named.alias
		? `A filter or a sort uses the name of ${which}. Change it there to the alias, ${named.alias}, first`
		: `Give ${which} an alias first: a filter or a sort uses its name`;
}

/** The attribute aliases a new one can't have: they're unique across the query, whatever their case */
function takenAttributeAliases(fetch: FetchNode): Set<string> {
	const links = collectAllLinkEntities(fetch);
	return new Set([
		...[fetch.entity, ...links].flatMap((c) => c.attributes.flatMap((a) => a.alias ?? [])),
		// The root entity's attributes without an alias return under their own name (0x80041130)
		...fetch.entity.attributes.filter((a) => !a.alias).map((a) => a.name),
	]);
}

/**
 * A copy of a node and everything in it: new ids, and new aliases for the link-entities and
 * attributes that have one. What's inside the copy and refers to those aliases follows them; what it
 * refers to outside stays. A join without an alias gets one, so the two can be told apart.
 */
function copyOf<T extends DuplicableNode>(
	fetch: FetchNode,
	original: T,
	generateId: () => NodeId,
): T {
	const joins = new Set(joinedLinkEntities(fetch));
	const taken = collectTakenAliases(fetch);
	const takenAttributes = takenAttributeAliases(fetch);
	const nextAlias = (base: string, used: Set<string>) => {
		// A copy of a copy: c_a1 gives c_b1, not c_a1_a1
		const alias = generateUniqueAlias(base.replace(/(?<=.)_[a-z]\d+$/, ""), used);
		used.add(alias);
		return alias;
	};
	const linkAliases = new Map<string, string>();
	const ownAlias = new Map<LinkEntityNode, string | undefined>();
	for (const link of linksIn(original)) {
		const alias =
			link.alias || joins.has(link) ? nextAlias(link.alias || link.name, taken) : undefined;
		ownAlias.set(link, alias);
		// The root entity's name always means the root entity, also when a link-entity has it as its alias
		if (link.alias && alias && link.alias !== fetch.entity.name)
			linkAliases.set(link.alias, alias);
	}
	const entityname = (name: string | undefined) =>
		name === undefined ? {} : { entityname: linkAliases.get(name) ?? name };
	const valueof = (value: string | undefined) => {
		if (value === undefined) return {};
		const dot = value.indexOf(".");
		const alias = dot > 0 ? linkAliases.get(value.slice(0, dot)) : undefined;
		return { valueof: alias ? alias + value.slice(dot) : value };
	};

	const attribute = (a: AttributeNode): AttributeNode => ({
		...a,
		id: generateId(),
		...(a.alias && { alias: nextAlias(a.alias, takenAttributes) }),
	});
	const condition = (c: ConditionNode): ConditionNode => ({
		...c,
		id: generateId(),
		...entityname(c.entityname),
		...valueof(c.valueof),
	});
	const filter = ({ hint: _hint, ...f }: FilterNode): FilterNode => ({
		// Only one filter in a query can have the union hint (0x80041122): the original keeps it
		...f,
		id: generateId(),
		conditions: f.conditions.map(condition),
		subfilters: f.subfilters.map(filter),
		links: f.links.map(linkEntity),
	});
	const linkEntity = (l: LinkEntityNode): LinkEntityNode => {
		const alias = ownAlias.get(l);
		const attributes = l.attributes.map(attribute);
		// An aggregate query's sorts name an attribute's alias
		const renamed = new Map(l.attributes.map((a, i) => [a.alias, attributes[i].alias]));
		return {
			...l,
			id: generateId(),
			...(alias && { alias }),
			...(l.allAttributes && { allAttributes: { ...l.allAttributes, id: generateId() } }),
			attributes,
			orders: l.orders.map((o) => ({
				...o,
				id: generateId(),
				...(o.alias && { alias: renamed.get(o.alias) ?? o.alias }),
				...entityname(o.entityname),
			})),
			filters: l.filters.map(filter),
			links: l.links.map(linkEntity),
		};
	};
	const copy = {
		attribute: () => attribute(original as AttributeNode),
		condition: () => condition(original as ConditionNode),
		filter: () => filter(original as FilterNode),
		"link-entity": () => linkEntity(original as LinkEntityNode),
	}[original.type]();
	return copy as T;
}

/** The query with a copy of a node right after it, or undefined when it can't be duplicated */
export function duplicateNode(
	fetch: FetchNode,
	nodeId: NodeId,
	generateId: () => NodeId,
): { fetch: FetchNode; copy: DuplicableNode } | undefined {
	let copy: DuplicableNode | undefined;
	/** The list with the copy after the original, or the list itself when it isn't in there */
	const within = <T extends DuplicableNode>(list: T[], inside: (item: T) => T): T[] => {
		const index = list.findIndex((item) => item.id === nodeId);
		if (index < 0) {
			const next = list.map(inside);
			return next.some((item, i) => item !== list[i]) ? next : list;
		}
		const original = list[index];
		if (!isDuplicable(fetch, original) || duplicateReason(fetch, original)) return list;
		const made = copyOf(fetch, original, generateId);
		copy = made;
		return [...list.slice(0, index + 1), made, ...list.slice(index + 1)];
	};
	const same = <T>(item: T) => item;
	const container = <T extends EntityNode | LinkEntityNode>(c: T): T => {
		const attributes = within(c.attributes, same);
		const filters = within(c.filters, filter);
		const links = within(c.links, container);
		return attributes === c.attributes && filters === c.filters && links === c.links
			? c
			: { ...c, attributes, filters, links };
	};
	const filter = (f: FilterNode): FilterNode => {
		const conditions = within(f.conditions, same);
		const subfilters = within(f.subfilters, filter);
		const links = within(f.links, container);
		return conditions === f.conditions && subfilters === f.subfilters && links === f.links
			? f
			: { ...f, conditions, subfilters, links };
	};
	const entity = container(fetch.entity);
	return copy && { fetch: { ...fetch, entity }, copy };
}

// ---- Filter on this attribute

/**
 * The filter a new condition goes into. The tree makes one per entity or link-entity, but FetchXML can
 * hold several, each narrowing the results: an "and" filter first (a condition in an "or" widens
 * them), and never a quick find filter when there's another, since its conditions are searched as one.
 */
export function filterForConditions(entity: EntityNode | LinkEntityNode): FilterNode | undefined {
	const plain = entity.filters.filter((f) => !f.isQuickFindFields);
	return plain.find((f) => f.conjunction === "and") ?? plain[0] ?? entity.filters[0];
}

/**
 * Filters on an attribute: a condition on it in its entity's "and" filter. With only an "or" filter (or
 * quick find's), that one and the condition go into a new "and" filter, so the results narrow (owner
 * decision, 2026-12-15); the filter keeps its own settings. With no filter, a new one. The same for the
 * results grid's column filters (`columnFilterId`): a condition in their filter would be one of them,
 * and go with them when they're cleared.
 */
export function filterOnAttribute(
	fetch: FetchNode,
	attributeId: NodeId,
	generateId: () => NodeId,
	columnFilterId: NodeId | null = null,
): { fetch: FetchNode; condition: ConditionNode } | undefined {
	const owner = findNodeContainer(fetch, attributeId)?.container;
	const attribute = owner?.attributes.find((a) => a.id === attributeId);
	if (!owner || !attribute || !isChosen(attribute.name)) return undefined;
	const condition: ConditionNode = {
		id: generateId(),
		type: "condition",
		attribute: attribute.name,
		operator: "eq",
	};
	const existing = filterForConditions(owner);
	const narrows =
		existing?.conjunction === "and" &&
		!existing.isQuickFindFields &&
		existing.id !== columnFilterId;
	const wrapper = (subfilters: FilterNode[]): FilterNode => ({
		id: generateId(),
		type: "filter",
		conjunction: "and",
		conditions: [condition],
		subfilters,
		links: [],
	});
	const filters = !existing
		? [...owner.filters, wrapper([])]
		: owner.filters.map((f) =>
				f !== existing
					? f
					: narrows
						? { ...f, conditions: [...f.conditions, condition] }
						: wrapper([f]),
			);
	const replace = <T extends EntityNode | LinkEntityNode>(c: T): T => {
		if (c.id === owner.id) return { ...c, filters };
		return { ...c, links: c.links.map(replace), filters: c.filters.map(inFilter) };
	};
	const inFilter = (f: FilterNode): FilterNode => ({
		...f,
		subfilters: f.subfilters.map(inFilter),
		links: f.links.map(replace),
	});
	return { fetch: { ...fetch, entity: replace(fetch.entity) }, condition };
}

/** Why a query can't be filtered on an attribute, if it can't */
export const filterOnReason = (attribute: AttributeNode): string | undefined =>
	isChosen(attribute.name) ? undefined : CHOOSE_ATTRIBUTE_REASON;

// ---- Order by this attribute

/** The order to add, and the entity or link-entity it goes in */
export type OrderByPlan = Pick<OrderNode, "attribute" | "alias" | "entityname"> & {
	parentId: NodeId;
};

/**
 * The sort Order by this attribute adds, or why it can't. It goes where the attribute is, by its name,
 * or in an aggregate query by its alias (0x80041131 otherwise). A matchfirstrowusingcrossapply
 * link-entity can't hold sorts (0x80041121): those go in the root entity, naming the link-entity. A
 * second sort by the same attribute changes nothing, or fails in an aggregate query. `typeIssue` says
 * why the column's type can't be sorted by, once it's known.
 */
export function orderByAttribute(
	fetch: FetchNode,
	attribute: AttributeNode,
	typeIssue?: string,
): OrderByPlan | { reason: string } {
	const owner = findNodeContainer(fetch, attribute.id)?.container;
	if (!owner || !isChosen(attribute.name)) return { reason: CHOOSE_ATTRIBUTE_REASON };
	if (typeIssue) return { reason: typeIssue };
	const aggregate = fetch.options.aggregate === true;
	if (aggregate && !attribute.alias)
		return { reason: "Give the attribute an alias first: an aggregate query sorts by it" };
	const column = collectQueryColumns(fetch).find((c) => c.attribute.id === attribute.id);
	if (column && sortedColumns(fetch).has(column.key))
		return { reason: "The query is already sorted by this attribute" };
	if (
		column &&
		owner.type === "link-entity" &&
		owner.linkType === "matchfirstrowusingcrossapply"
	) {
		const plan = planSortByColumn(fetch, column.key);
		if ("reason" in plan) return plan;
		return plan.insideLink
			? { reason: "Give this link-entity an alias first: a sort has to name it" }
			: { ...plan.spec, parentId: fetch.entity.id };
	}
	return {
		...(aggregate ? { alias: attribute.alias } : { attribute: attribute.name }),
		parentId: owner.id,
	};
}
