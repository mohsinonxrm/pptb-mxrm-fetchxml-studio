/**
 * Where a query tree node can move (#213, owner decisions of 2026-12-16): the one set of rules behind
 * dragging, the gripper's Move menu, Alt+Up / Alt+Down and the keyboard pick-up. Pure.
 *
 * Nodes of one kind reorder among themselves under their parent; conditions and sub-filters also move
 * to another filter of the same entity or link-entity. Anything else is refused with a reason, never
 * guessed. The tree lists a node's children by kind, as FetchXML is written, so a place is an index
 * among the nodes of one kind.
 */
import { valueofScopes } from "./fetchxmlRules";
import { collectAllFilters, collectAllLinkEntities } from "./treeUtils";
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

type Container = EntityNode | LinkEntityNode;
export type MoveParent = Container | FilterNode;
export type MovableNode = AttributeNode | OrderNode | FilterNode | ConditionNode | LinkEntityNode;
type ListKey = "attributes" | "orders" | "filters" | "links" | "conditions" | "subfilters";

/** Before the sibling that is at `index` now (the moving node counted), or last when there's none */
export interface Place {
	parentId: NodeId;
	index: number;
	/** Shown as a drop into the filter, not as a line between two rows */
	into?: boolean;
}

export type Refusal = { reason: string };

/** How rows and the nodes that hold them are called in reasons and places */
export interface MoveNames {
	/** A row as it reads: "Status equals Active" */
	row: (id: NodeId) => string;
	/** What holds it: "Account", "Contact (pc)", "All of these (and)" */
	parent: (node: MoveParent) => string;
}

export interface MoveContext {
	fetch: FetchNode;
	names: MoveNames;
	/** The results grid's column filters live in this filter: nothing else goes in (#469) */
	columnFilterId?: NodeId | null;
}

interface Location {
	node: MovableNode;
	parent: MoveParent;
	/** The entity or link-entity it belongs to: the nearest one around it */
	owner: Container;
	key: ListKey;
	index: number;
}

const listsOf = (parent: MoveParent): [ListKey, MovableNode[]][] =>
	parent.type === "filter"
		? [
				["conditions", parent.conditions],
				["subfilters", parent.subfilters],
				["links", parent.links ?? []],
			]
		: [
				["attributes", parent.attributes],
				["orders", parent.orders],
				["filters", parent.filters],
				["links", parent.links],
			];

const listOf = (parent: MoveParent, key: ListKey): MovableNode[] =>
	listsOf(parent).find(([k]) => k === key)?.[1] ?? [];

const isParent = (node: MovableNode): node is FilterNode | LinkEntityNode =>
	node.type === "filter" || node.type === "link-entity";

/** Every node that can be in a list, with where it is */
function locate(fetch: FetchNode): Map<NodeId, Location> {
	const map = new Map<NodeId, Location>();
	const visit = (parent: MoveParent, owner: Container) => {
		for (const [key, list] of listsOf(parent))
			list.forEach((node, index) => {
				map.set(node.id, { node, parent, owner, key, index });
				if (node.type === "filter") visit(node, owner);
				else if (node.type === "link-entity") visit(node, node);
			});
	};
	visit(fetch.entity, fetch.entity);
	return map;
}

/** A condition, or a filter inside another: the kinds that move between filters */
const movesBetweenFilters = ({ key }: Location) => key === "conditions" || key === "subfilters";

const PLURAL: Record<ListKey, string> = {
	attributes: "Attributes",
	orders: "Sorts",
	conditions: "Conditions",
	filters: "Filters",
	subfilters: "Sub-filters",
	links: "Link-entities",
};

/** The filters of an entity or link-entity in tree order, but not `except` and what's inside it */
function filtersOf(owner: Container, except: NodeId): FilterNode[] {
	const inside = (filter: FilterNode): FilterNode[] =>
		filter.id === except ? [] : [filter, ...filter.subfilters.flatMap(inside)];
	return owner.filters.flatMap(inside);
}

/** Why a condition or sub-filter can't go into this filter of its own entity, if it can't */
function intoReason(ctx: MoveContext, moving: Location, filter: FilterNode): string | undefined {
	if (filter.id === moving.parent.id) return undefined;
	const { fetch, columnFilterId } = ctx;
	if (!columnFilterId) return undefined;
	if (filter.id === columnFilterId)
		return "This filter holds the grid's column filters, and only those";
	// Column filters narrow the results: under an "or" they'd widen them (columnFilters.ts)
	const { node } = moving;
	if (
		node.type === "filter" &&
		[node, ...node.subfilters.flatMap(allInside)].some((f) => f.id === columnFilterId) &&
		isUnderOr(fetch, filter) &&
		!isUnderOr(fetch, moving.parent)
	)
		return "The grid's column filters have to narrow the results, so they can't go into an or filter";
	return undefined;
}

const allInside = (filter: FilterNode): FilterNode[] => [
	filter,
	...filter.subfilters.flatMap(allInside),
];

/** Whether a filter, or one around it, is an "or" */
function isUnderOr(fetch: FetchNode, filter: MoveParent): boolean {
	const nodes = locate(fetch);
	let around: MoveParent | undefined = filter;
	while (around?.type === "filter") {
		if (around.conjunction === "or") return true;
		around = nodes.get(around.id)?.parent;
	}
	return false;
}

/**
 * What moving a link-entity would break, if anything. A condition in a link-entity can only compare
 * with link-entities joined before its own (valueofScopes), so their order matters.
 */
function brokenBy(ctx: MoveContext, moving: Location, place: Place): string | undefined {
	const before = valueofScopes(ctx.fetch);
	const after = valueofScopes(applyMove(ctx.fetch, moving, place));
	for (const { conditions } of collectAllFilters(ctx.fetch))
		for (const { id, valueof } of conditions) {
			const dot = valueof?.indexOf(".") ?? -1;
			if (dot < 1) continue;
			const alias = valueof!.slice(0, dot);
			if (before.get(id)?.aliases.includes(alias) && !after.get(id)?.aliases.includes(alias))
				return `"${ctx.names.row(id)}" compares with a link-entity that has to come before its own`;
		}
	return undefined;
}

const isNoop = (moving: Location, { parentId, index }: Place) =>
	parentId === moving.parent.id && (index === moving.index || index === moving.index + 1);

/** The query with the node at the place; the place has been checked */
function applyMove(fetch: FetchNode, moving: Location, { parentId, index }: Place): FetchNode {
	const { node, parent, key } = moving;
	const same = parentId === parent.id;
	const without = <T extends MovableNode>(list: T[]) => list.filter((n) => n.id !== node.id);
	const withNode = <T extends MovableNode>(list: T[], at: number) => [
		...list.slice(0, at),
		node as T,
		...list.slice(at),
	];
	const change = <T extends MoveParent>(p: T): T => {
		const lists: Partial<Record<ListKey, MovableNode[]>> = {};
		let changed = false;
		for (const [k, list] of listsOf(p)) {
			let next = list.map((n) => (n.id !== node.id && isParent(n) ? change(n) : n));
			if (p.id === parent.id && k === key) next = without(next);
			if (p.id === parentId && k === key)
				next = withNode(next, same && index > moving.index ? index - 1 : index);
			if (next.length === list.length && next.every((n, i) => n === list[i])) continue;
			lists[k] = next;
			changed = true;
		}
		return changed ? { ...p, ...lists } : p;
	};
	return { ...fetch, entity: change(fetch.entity) };
}

/** Checks a place and gives the query after the move; `fetch` is unchanged when it's already there */
export function planMove(
	ctx: MoveContext,
	nodeId: NodeId,
	place: Place,
): { fetch: FetchNode } | Refusal {
	const nodes = locate(ctx.fetch);
	const moving = nodes.get(nodeId);
	if (!moving) return { reason: "This can't be moved" };
	const { key, parent, owner } = moving;
	if (place.parentId !== parent.id) {
		if (!movesBetweenFilters(moving)) return { reason: staysReason(ctx, moving) };
		const target = filtersOf(owner, nodeId).find((f) => f.id === place.parentId);
		if (!target) {
			const to = nodes.get(place.parentId)?.node;
			return {
				reason:
					to?.type !== "filter"
						? `${PLURAL[key]} move only into a filter`
						: nodes.get(to.id)?.owner.id === owner.id
							? "A filter can't move into itself"
							: `${PLURAL[key]} stay in ${possessive(ctx.names.parent(owner))} filters`,
			};
		}
		const reason = intoReason(ctx, moving, target);
		if (reason) return { reason };
		const size = listOf(target, key).length;
		if (place.index < 0 || place.index > size) return { reason: "This can't be moved here" };
	} else {
		if (place.index < 0 || place.index > listOf(parent, key).length)
			return { reason: "This can't be moved here" };
		if (isNoop(moving, place)) return { fetch: ctx.fetch };
		const reason = key === "links" ? brokenBy(ctx, moving, place) : undefined;
		if (reason) return { reason };
	}
	return { fetch: applyMove(ctx.fetch, moving, place) };
}

const possessive = (name: string) => `${name}'s`;

/** Why a node that only reorders doesn't leave its parent */
function staysReason(ctx: MoveContext, { key, parent }: Location): string {
	const name = ctx.names.parent(parent);
	return key === "filters"
		? `This filter stays in ${name}. Only sub-filters move between filters`
		: `${PLURAL[key]} stay ${key === "links" ? "under" : "in"} ${name}`;
}

/**
 * The nodes whose rows have a gripper: not the query, the root entity, All attributes, or an entity's
 * only filter, which can never move (owner decision 4)
 */
export function movableNodes(fetch: FetchNode): Set<NodeId> {
	const ids = new Set<NodeId>();
	for (const [id, at] of locate(fetch))
		if (at.key !== "filters" || listOf(at.parent, "filters").length > 1) ids.add(id);
	return ids;
}

/** Whether a place is where the node already is */
export function isSamePlace(fetch: FetchNode, nodeId: NodeId, place: Place): boolean {
	const moving = locate(fetch).get(nodeId);
	return !!moving && isNoop(moving, place);
}

// ---- The Move menu and Alt+Up / Alt+Down

export type SiblingStep = "up" | "down" | "top" | "bottom";

/** One step, or all the way, among the nodes of its kind */
export function siblingMove(ctx: MoveContext, nodeId: NodeId, step: SiblingStep): Place | Refusal {
	const moving = locate(ctx.fetch).get(nodeId);
	if (!moving) return { reason: "This can't be moved" };
	const { parent, key, index } = moving;
	const size = listOf(parent, key).length;
	const name = ctx.names.parent(parent);
	if (size === 1) return { reason: `The only ${NOUN[key]} in ${name}` };
	const back = step === "up" || step === "top";
	if (back && index === 0) return { reason: `Already first in ${name}` };
	if (!back && index === size - 1) return { reason: `Already last in ${name}` };
	const place: Place = {
		parentId: parent.id,
		index: { up: index - 1, down: index + 2, top: 0, bottom: size }[step],
	};
	const plan = planMove(ctx, nodeId, place);
	return "reason" in plan ? plan : place;
}

const NOUN: Record<ListKey, string> = {
	attributes: "attribute",
	orders: "sort",
	conditions: "condition",
	filters: "filter",
	subfilters: "sub-filter",
	links: "link-entity",
};

/** What the node is called while it moves: 'Moving condition "Status equals Active"' */
export function movingNoun(fetch: FetchNode, nodeId: NodeId): string {
	const at = locate(fetch).get(nodeId);
	return at ? NOUN[at.key] : "node";
}

/** Move to filter: the other filters it can go into, at their end; undefined when its kind never does */
export function filterTargets(
	ctx: MoveContext,
	nodeId: NodeId,
): { filter: FilterNode; place: Place }[] | Refusal | undefined {
	const moving = locate(ctx.fetch).get(nodeId);
	if (!moving || !movesBetweenFilters(moving)) return undefined;
	const others = filtersOf(moving.owner, nodeId).filter((f) => f.id !== moving.parent.id);
	const targets = others
		.filter((f) => !intoReason(ctx, moving, f))
		.map((filter) => ({ filter, place: endOf(filter, moving.key) }));
	if (targets.length) return targets;
	return {
		reason: others.length
			? intoReason(ctx, moving, others[0])!
			: `No other filter in ${ctx.names.parent(moving.owner)}`,
	};
}

const endOf = (filter: FilterNode, key: ListKey): Place => ({
	parentId: filter.id,
	index: listOf(filter, key).length,
	into: true,
});

// ---- Keyboard pick-up

/**
 * The places the arrow keys step through, in tree order, and which one is where it is now. A closed
 * or empty filter is one place: into it, at the end.
 */
export function validPlaces(
	ctx: MoveContext,
	nodeId: NodeId,
	isOpen: (id: NodeId) => boolean,
): { places: Place[]; current: number } {
	const moving = locate(ctx.fetch).get(nodeId);
	if (!moving) return { places: [], current: -1 };
	const { key, parent, owner, index } = moving;
	const places: Place[] = [];
	let current = -1;
	/** The gaps of a list, with what `between` adds after each; where it is now counts once */
	const gaps = (p: MoveParent, between: (node: MovableNode) => void = () => {}) => {
		const list = listOf(p, key);
		for (let i = 0; i <= list.length; i++) {
			const place = { parentId: p.id, index: i };
			if (p.id === parent.id && i === index) {
				current = places.length;
				places.push(place);
			} else if (!(p.id === parent.id && i === index + 1)) places.push(place);
			if (list[i]) between(list[i]);
		}
	};
	const inFilter = (filter: FilterNode) => {
		if (filter.id === nodeId) return;
		if (filter.id !== parent.id) {
			const allowed = !intoReason(ctx, moving, filter);
			if (!isOpen(filter.id) || !listOf(filter, key).length) {
				if (allowed) places.push(endOf(filter, key));
				// An open filter without one of its kind can still have filters inside
				if (isOpen(filter.id)) filter.subfilters.forEach(inFilter);
				return;
			}
			if (!allowed) {
				filter.subfilters.forEach(inFilter);
				return;
			}
		}
		if (key === "subfilters") gaps(filter, (inner) => inFilter(inner as FilterNode));
		else {
			gaps(filter);
			filter.subfilters.forEach(inFilter);
		}
	};
	if (movesBetweenFilters(moving)) owner.filters.forEach(inFilter);
	else gaps(parent);
	if (key !== "links") return { places, current };
	// A link-entity can't go where a condition would lose what it compares with
	const allowed = places.filter((p) => isNoop(moving, p) || !brokenBy(ctx, moving, p));
	return { places: allowed, current: allowed.findIndex((p) => isNoop(moving, p)) };
}

/** A place in words: "Before Annual Revenue is greater than 5, in Any of these (or)" */
export function describePlace(ctx: MoveContext, nodeId: NodeId, place: Place): string {
	const nodes = locate(ctx.fetch);
	const moving = nodes.get(nodeId);
	const parent = parentById(ctx.fetch, nodes, place.parentId);
	if (!moving || !parent) return "";
	const name = ctx.names.parent(parent);
	if (isNoop(moving, place)) return `Where it is now, in ${name}`;
	const list = listOf(parent, moving.key);
	if (place.into) return `Into ${name}, at the ${place.index < list.length ? "start" : "end"}`;
	const next = list[place.index];
	if (next) return `Before ${ctx.names.row(next.id)}, in ${name}`;
	const last = list[list.length - 1];
	return last ? `After ${ctx.names.row(last.id)}, in ${name}` : `Into ${name}`;
}

/** What the toast says: 'Moved "Status equals Active" to "Any of these (or)"' */
export function movedText(ctx: MoveContext, nodeId: NodeId, place: Place): string {
	const nodes = locate(ctx.fetch);
	const moving = nodes.get(nodeId);
	const parent = parentById(ctx.fetch, nodes, place.parentId);
	if (!moving || !parent) return "";
	const moved = `Moved "${ctx.names.row(nodeId)}"`;
	if (parent.id !== moving.parent.id) return `${moved} to "${ctx.names.parent(parent)}"`;
	const next = listOf(parent, moving.key)[place.index];
	if (place.index === 0) return `${moved} to the top`;
	return next ? `${moved} before "${ctx.names.row(next.id)}"` : `${moved} to the bottom`;
}

const parentById = (
	fetch: FetchNode,
	nodes: Map<NodeId, Location>,
	id: NodeId,
): MoveParent | undefined => {
	if (id === fetch.entity.id) return fetch.entity;
	const node = nodes.get(id)?.node;
	return node && isParent(node) ? node : undefined;
};

/** The siblings of a place: where its line is drawn */
export function siblingsAt(fetch: FetchNode, nodeId: NodeId, place: Place): NodeId[] {
	const nodes = locate(fetch);
	const moving = nodes.get(nodeId);
	const parent = parentById(fetch, nodes, place.parentId);
	return moving && parent ? listOf(parent, moving.key).map((n) => n.id) : [];
}

// ---- Dragging

/** Whether waiting over a closed branch opens it: a filter with places for this node inside */
export function opensFor(fetch: FetchNode, nodeId: NodeId, branchId: NodeId): boolean {
	const moving = locate(fetch).get(nodeId);
	return (
		!!moving &&
		movesBetweenFilters(moving) &&
		filtersOf(moving.owner, nodeId).some((filter) => filter.id === branchId)
	);
}

/** The pointer on a row */
export interface Pointer {
	/** The row it's on */
	targetId: NodeId;
	/** How far down that row, 0 to 1 */
	at: number;
	/** Whether it's in the upper half of a node with everything shown inside it */
	inUpperHalf: (id: NodeId) => boolean;
	isOpen: (id: NodeId) => boolean;
}

/** Where a drop would land, or why it can't */
export function dropPlace(ctx: MoveContext, nodeId: NodeId, pointer: Pointer): Place | Refusal {
	const nodes = locate(ctx.fetch);
	const moving = nodes.get(nodeId);
	if (!moving) return { reason: "This can't be moved" };
	const { key, parent, owner, index } = moving;
	const here: Place = { parentId: parent.id, index };
	const { targetId, at } = pointer;
	if (targetId === nodeId) return here;
	const check = (place: Place): Place | Refusal => {
		const plan = planMove(ctx, nodeId, place);
		return "reason" in plan ? plan : place;
	};

	// Its own parent's row: the top of its list. A filter's is below.
	if (targetId === parent.id && parent.type !== "filter")
		return check({ parentId: parent.id, index: 0 });

	// All attributes' row isn't in a list: it's above the first attribute
	const all = [ctx.fetch.entity, ...collectAllLinkEntities(ctx.fetch)].find(
		(container) => container.allAttributes?.id === targetId,
	);
	if (all?.id === parent.id)
		return key === "attributes"
			? check({ parentId: parent.id, index: 0 })
			: { reason: `${PLURAL[key]} move only among ${PLURAL[key].toLowerCase()}` };
	const target = nodes.get(all?.id ?? targetId);
	if (!target) return refuse(ctx, moving, undefined);

	// On a row inside a sibling (a link-entity's attribute): before or after the sibling around it.
	// Not for the kinds that move between filters, where the row itself says more.
	if (!movesBetweenFilters(moving)) {
		let around: Location | undefined = target;
		while (around) {
			if (around.node.id === nodeId) return { reason: "This can't move into itself" };
			if (around.parent.id === parent.id && around.key === key)
				return check({
					parentId: parent.id,
					index: around.index + (pointer.inUpperHalf(around.node.id) ? 0 : 1),
				});
			around = nodes.get(around.parent.id);
		}
	}

	/** The gap above or below the row, when the moving kind can be there */
	const gap = (upper: boolean): Place | undefined => {
		const all = target.parent;
		if (movesBetweenFilters(moving) && all.type !== "filter") return undefined;
		if (!movesBetweenFilters(moving) && all.id !== parent.id) return undefined;
		const lists = listsOf(all);
		const mine = keyIndex(all, key);
		if (mine < 0) return undefined;
		/** The rows of the kinds before this one */
		const rowsBefore = (kind: number) =>
			lists.slice(0, kind).reduce((sum, [, list]) => sum + list.length, 0);
		const row = rowsBefore(keyIndex(all, target.key)) + target.index + (upper ? 0 : 1);
		const i = row - rowsBefore(mine);
		return i >= 0 && i <= lists[mine][1].length ? { parentId: all.id, index: i } : undefined;
	};

	const upper = at < 0.5;
	if (movesBetweenFilters(moving) && target.node.type === "filter") {
		const edge = at < 0.25 ? gap(true) : at > 0.75 ? gap(false) : undefined;
		// An open filter's lower edge is the start of what's inside it
		const open = pointer.isOpen(targetId) && listOf(target.node, key).length > 0;
		if (edge && !(at > 0.75 && open)) return check(edge);
		return check(
			at > 0.75 && open
				? { parentId: targetId, index: 0, into: true }
				: endOf(target.node, key),
		);
	}
	const exact = gap(upper);
	if (exact) return check(exact);
	// On another kind of row in a filter it can go into: into that filter
	if (
		movesBetweenFilters(moving) &&
		target.parent.type === "filter" &&
		target.owner.id === owner.id
	)
		return check(endOf(target.parent, key));
	return refuse(ctx, moving, target);
}

const keyIndex = (parent: MoveParent, key: ListKey) =>
	listsOf(parent).findIndex(([k]) => k === key);

function refuse(ctx: MoveContext, moving: Location, target: Location | undefined): Refusal {
	const { key, owner, parent } = moving;
	if (movesBetweenFilters(moving)) {
		const elsewhere = target && target.parent.type === "filter" && target.owner.id !== owner.id;
		return {
			reason: elsewhere
				? `${PLURAL[key]} stay in ${possessive(ctx.names.parent(owner))} filters`
				: `${PLURAL[key]} move only into a filter`,
		};
	}
	if (key !== "filters" && target?.parent.id === parent.id)
		return { reason: `${PLURAL[key]} move only among ${PLURAL[key].toLowerCase()}` };
	return { reason: staysReason(ctx, moving) };
}
