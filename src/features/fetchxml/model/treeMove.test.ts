/**
 * Where tree nodes can move (#213): the rules behind dragging, the Move menu, Alt+Up / Alt+Down and
 * the keyboard pick-up.
 */
import { describe, expect, it } from "vitest";
import { generateFetchXml } from "./fetchxml";
import { parseFetchXml } from "./fetchxmlParser";
import type { FetchNode, NodeId } from "./nodes";
import {
	describePlace,
	dropPlace,
	filterTargets,
	isSamePlace,
	movableNodes,
	movedText,
	movingNoun,
	planMove,
	siblingMove,
	validPlaces,
	type MoveContext,
	type Place,
	type Refusal,
} from "./treeMove";

const QUERY = `<fetch><entity name="account">
	<attribute name="a1" /><attribute name="a2" /><attribute name="a3" />
	<order attribute="o1" /><order attribute="o2" />
	<filter type="and">
		<condition attribute="c1" operator="null" /><condition attribute="c2" operator="null" />
		<filter type="or"><condition attribute="c3" operator="null" />
			<filter type="and"><condition attribute="c4" operator="null" /></filter>
		</filter>
		<filter type="and" />
		<link-entity name="task" from="regardingobjectid" to="accountid" link-type="any">
			<filter type="and"><condition attribute="t1" operator="null" /></filter>
		</link-entity>
	</filter>
	<link-entity name="contact" from="contactid" to="primarycontactid" alias="pc">
		<attribute name="p1" />
		<filter type="and"><condition attribute="p2" operator="null" /></filter>
	</link-entity>
	<link-entity name="systemuser" from="systemuserid" to="owninguser" alias="ou"><attribute name="u1" /></link-entity>
</entity></fetch>`;

const parse = (xml: string) => parseFetchXml(xml).fetchNode!;

/** Every node by a short name: its attribute, its alias, or "f1", "f2"… for filters in tree order */
function ids(fetch: FetchNode) {
	const byName = new Map<string, NodeId>([["account", fetch.entity.id]]);
	let filters = 0;
	const walk = (node: unknown) => {
		const n = node as Record<string, unknown>;
		const name =
			n.type === "filter"
				? `f${++filters}`
				: ((n.alias ?? n.attribute ?? n.name) as string | undefined);
		if (n.type !== "entity") byName.set(name!, n.id as NodeId);
		for (const key of ["attributes", "orders", "filters", "conditions", "subfilters", "links"])
			(n[key] as unknown[] | undefined)?.forEach(walk);
	};
	walk(fetch.entity);
	const nameOf = new Map([...byName].map(([name, id]) => [id, name]));
	return { id: (name: string) => byName.get(name)!, name: (id: NodeId) => nameOf.get(id)! };
}

function setup(xml = QUERY, columnFilter?: string) {
	const fetch = parse(xml);
	const names = ids(fetch);
	const ctx: MoveContext = {
		fetch,
		names: { row: names.name, parent: (node) => names.name(node.id) },
		columnFilterId: columnFilter ? names.id(columnFilter) : null,
	};
	return { ...names, ctx, fetch };
}
const at = (s: ReturnType<typeof setup>, parent: string, index: number): Place => ({
	parentId: s.id(parent),
	index,
});
/** The attribute or name values in the order the FetchXML has them */
const order = (fetch: FetchNode) =>
	[
		...generateFetchXml(fetch).matchAll(
			/<(\/?)([a-z-]+)(?:[^>]*?(?:alias|attribute|name)="(\w+)")?/g,
		),
	]
		.map(([, close, tag, name]) =>
			tag === "filter" ? (close ? ")" : "(") : close ? "" : (name ?? ""),
		)
		.filter(Boolean)
		.join(" ");
const reason = (result: object) => (result as Partial<Refusal>).reason;

describe("planMove (#213)", () => {
	const moved = (node: string, parent: string, index: number) => {
		const s = setup();
		const plan = planMove(s.ctx, s.id(node), at(s, parent, index));
		return "reason" in plan ? plan.reason : order(plan.fetch);
	};

	it("reorders nodes of a kind in their parent, counting the place as the rows show it", () => {
		expect(order(setup().fetch)).toBe(
			"account a1 a2 a3 o1 o2 ( c1 c2 ( c3 ( c4 ) ) ( ) task ( t1 ) ) contact p1 ( p2 ) systemuser u1",
		);
		expect(moved("a1", "account", 3)).toMatch(/^account a2 a3 a1 o1/);
		expect(moved("a3", "account", 0)).toMatch(/^account a3 a1 a2 o1/);
		expect(moved("a1", "account", 2)).toMatch(/^account a2 a1 a3 o1/);
		expect(moved("o2", "account", 0)).toMatch(/a3 o2 o1 \( c1/);
		expect(moved("c2", "f1", 0)).toMatch(/\( c2 c1 \( c3/);
		expect(moved("f4", "f1", 0)).toMatch(/\( c1 c2 \( \) \( c3/);
		expect(moved("ou", "account", 0)).toMatch(/\) systemuser u1 contact p1 \( p2 \)/);
	});

	it("moves conditions and sub-filters to another filter of the entity, whatever its and / or", () => {
		expect(moved("c1", "f2", 1)).toMatch(/\( c2 \( c3 c1 \( c4/);
		expect(moved("c4", "f1", 0)).toMatch(/\( c4 c1 c2 \( c3 \( \) \)/);
		expect(moved("c1", "f4", 0)).toMatch(/\( c2 \( c3 \( c4 \) \) \( c1 \)/);
		expect(moved("f3", "f1", 2)).toMatch(/\( c3 \) \( \) \( c4 \)/);
		expect(moved("f2", "f4", 0)).toMatch(/\( c1 c2 \( \( c3 \( c4 \) \) \)/);
	});

	it("keeps the ids, and gives the same query back for where it is", () => {
		const s = setup();
		const plan = planMove(s.ctx, s.id("c1"), at(s, "f2", 0)) as { fetch: FetchNode };
		expect(plan.fetch.entity.filters[0].subfilters[0].conditions[0]).toBe(
			s.fetch.entity.filters[0].conditions[0],
		);
		// What the move doesn't touch is the same object
		expect(plan.fetch.entity.links).toBe(s.fetch.entity.links);
		for (const index of [1, 2])
			expect(planMove(s.ctx, s.id("a2"), at(s, "account", index))).toEqual({
				fetch: s.fetch,
			});
		expect(isSamePlace(s.fetch, s.id("a2"), at(s, "account", 2))).toBe(true);
		expect(isSamePlace(s.fetch, s.id("a2"), at(s, "account", 3))).toBe(false);
	});

	it("refuses the rest, with why", () => {
		expect(moved("a1", "pc", 0)).toBe("Attributes stay in account");
		expect(moved("o1", "pc", 0)).toBe("Sorts stay in account");
		expect(moved("ou", "pc", 0)).toBe("Link-entities stay under account");
		expect(moved("f1", "f4", 0)).toBe(
			"This filter stays in account. Only sub-filters move between filters",
		);
		expect(moved("c1", "account", 0)).toBe("Conditions move only into a filter");
		expect(moved("f2", "account", 0)).toBe("Sub-filters move only into a filter");
		// pc's filter, and one in an "any" link-entity, are another entity's
		expect(moved("c1", "f6", 0)).toBe("Conditions stay in account's filters");
		expect(moved("f2", "f5", 0)).toBe("Sub-filters stay in account's filters");
		expect(moved("f2", "f2", 0)).toBe("A filter can't move into itself");
		expect(moved("f2", "f3", 0)).toBe("A filter can't move into itself");
		expect(moved("c1", "f2", 5)).toBe("This can't be moved here");
		expect(moved("a1", "account", 9)).toBe("This can't be moved here");
		const s = setup();
		expect(reason(planMove(s.ctx, s.fetch.entity.id, at(s, "account", 0)))).toBe(
			"This can't be moved",
		);
	});

	it("keeps other nodes out of the column filters' filter, but not its own from moving (#469)", () => {
		const s = setup(QUERY, "f2");
		const why = "This filter holds the grid's column filters, and only those";
		expect(reason(planMove(s.ctx, s.id("c1"), at(s, "f2", 0)))).toBe(why);
		expect(planMove(s.ctx, s.id("c3"), at(s, "f1", 0))).toHaveProperty("fetch");
		expect(planMove(s.ctx, s.id("f3"), at(s, "f2", 1))).toHaveProperty("fetch");
		expect(reason(dropPlace(s.ctx, s.id("c1"), pointer(s, "f2", 0.5)))).toBe(why);
		expect(
			(filterTargets(s.ctx, s.id("c1")) as { place: Place }[]).map(({ place }) =>
				s.name(place.parentId),
			),
		).toEqual(["f3", "f4"]);
		const { places } = validPlaces(s.ctx, s.id("c1"), () => true);
		expect(places.map((p) => s.name(p.parentId))).not.toContain("f2");
	});

	it("doesn't move the column filters' filter under an or, where they'd widen the results", () => {
		const why =
			"The grid's column filters have to narrow the results, so they can't go into an or filter";
		// f2 is the "or", with f3 in it: neither for the group (f4), nor for a filter that holds it
		const s = setup(QUERY, "f4");
		expect(reason(planMove(s.ctx, s.id("f4"), at(s, "f2", 0)))).toBe(why);
		expect(reason(planMove(s.ctx, s.id("f4"), at(s, "f3", 0)))).toBe(why);
		expect(filterTargets(s.ctx, s.id("f4"))).toEqual({ reason: why });
		expect(siblingMove(s.ctx, s.id("f4"), "up")).toEqual(at(s, "f1", 0));
		const held = setup(
			`<fetch><entity name="account"><filter type="and">
				<filter type="or"><condition attribute="c1" operator="null" /></filter>
				<filter type="and"><filter type="and"><condition attribute="c2" operator="null" /></filter></filter>
			</filter></entity></fetch>`,
			"f4",
		);
		expect(reason(planMove(held.ctx, held.id("f3"), at(held, "f2", 0)))).toBe(why);
		// Any other filter may
		expect(planMove(setup().ctx, "x", at(s, "f2", 0))).toHaveProperty("reason");
		const free = setup();
		expect(planMove(free.ctx, free.id("f4"), at(free, "f2", 0))).toHaveProperty("fetch");
	});

	it("doesn't blame a move for errors the query already has", () => {
		const twice = setup(`<fetch><entity name="account">
			<filter type="and">
				<condition attribute="c1" operator="null" />
				<filter type="or" hint="union"><condition attribute="c2" operator="null" /></filter>
				<filter type="or" hint="union"><condition attribute="c3" operator="null" /></filter>
			</filter>
			<link-entity name="contact" from="contactid" to="primarycontactid"><attribute name="fullname" alias="x" /></link-entity>
			<link-entity name="systemuser" from="systemuserid" to="owninguser"><attribute name="fullname" alias="x" /></link-entity>
		</entity></fetch>`);
		expect(siblingMove(twice.ctx, twice.fetch.entity.links[1].id, "up")).toHaveProperty(
			"parentId",
		);
		expect(siblingMove(twice.ctx, twice.id("f3"), "up")).toHaveProperty("parentId");
		expect(planMove(twice.ctx, twice.id("f3"), at(twice, "f2", 0))).toHaveProperty("fetch");
	});

	it("doesn't move a link-entity past one whose alias it compares with", () => {
		const s = setup(`<fetch><entity name="account">
			<link-entity name="contact" from="contactid" to="primarycontactid" alias="pc" />
			<link-entity name="systemuser" from="systemuserid" to="owninguser" alias="ou">
				<filter><condition attribute="u1" operator="eq" valueof="pc.p1" /></filter>
			</link-entity>
			<link-entity name="team" from="teamid" to="owningteam" alias="tm" />
		</entity></fetch>`);
		const why = '"u1" compares with a link-entity that has to come before its own';
		expect(reason(siblingMove(s.ctx, s.id("ou"), "up"))).toBe(why);
		expect(reason(siblingMove(s.ctx, s.id("pc"), "down"))).toBe(why);
		expect(siblingMove(s.ctx, s.id("ou"), "down")).toEqual(at(s, "account", 3));
		expect(siblingMove(s.ctx, s.id("tm"), "top")).toEqual(at(s, "account", 0));
		// The keyboard skips it too, and still knows where it is
		const { places, current } = validPlaces(s.ctx, s.id("ou"), () => true);
		expect(places.map(({ index }) => index)).toEqual([1, 3]);
		expect(current).toBe(0);
	});
});

describe("which rows move (#213, owner decision 4)", () => {
	it("all but the query, the root entity, All attributes and an only filter", () => {
		const s = setup();
		const can = [...movableNodes(s.fetch)].map(s.name);
		expect(can).toEqual(
			expect.arrayContaining(["a1", "o1", "c1", "c4", "t1", "f2", "f3", "task", "pc", "ou"]),
		);
		for (const not of ["account", "f1", "f5", "f6"]) expect(can).not.toContain(not);
		// An only attribute has a gripper: its menu says why nothing moves
		expect(can).toContain("p1");
		const two = setup(
			"<fetch><entity name='account'><all-attributes /><filter /><filter /></entity></fetch>",
		);
		expect([...movableNodes(two.fetch)].map(two.name)).toEqual(["f1", "f2"]);
		expect(movableNodes(two.fetch).has(two.fetch.entity.allAttributes!.id)).toBe(false);
	});
});

describe("the Move menu and Alt+arrows (#213)", () => {
	it("moves one place, or all the way", () => {
		const s = setup();
		const steps = (["up", "down", "top", "bottom"] as const).map((step) =>
			siblingMove(s.ctx, s.id("a2"), step),
		);
		expect(steps).toEqual([0, 3, 0, 3].map((i) => at(s, "account", i)));
	});

	it("says why it can't", () => {
		const s = setup();
		const why = (node: string, step: "up" | "down" | "top" | "bottom") =>
			reason(siblingMove(s.ctx, s.id(node), step));
		expect(why("a1", "up")).toBe("Already first in account");
		expect(why("a1", "top")).toBe("Already first in account");
		expect(why("a3", "down")).toBe("Already last in account");
		expect(why("c2", "bottom")).toBe("Already last in f1");
		expect(why("p1", "up")).toBe("The only attribute in pc");
		expect(why("c3", "down")).toBe("The only condition in f2");
	});

	it("Move to filter: the entity's other filters, at their end; nothing for other kinds", () => {
		const s = setup();
		const targets = (node: string) => {
			const found = filterTargets(s.ctx, s.id(node));
			return Array.isArray(found)
				? found.map(({ place }) => [s.name(place.parentId), place.index])
				: found;
		};
		expect(targets("c1")).toEqual([
			["f2", 1],
			["f3", 1],
			["f4", 0],
		]);
		// Not itself, nor what's inside it
		expect(targets("f2")).toEqual([["f4", 0]]);
		expect(targets("p2")).toEqual({ reason: "No other filter in pc" });
		expect(targets("a1")).toBeUndefined();
		expect(targets("pc")).toBeUndefined();
	});
});

describe("the keyboard's places (#213)", () => {
	const places = (node: string, closed: string[] = []) => {
		const s = setup();
		const found = validPlaces(s.ctx, s.id(node), (id) => !closed.includes(s.name(id)));
		return {
			at: found.current,
			list: found.places.map(
				(p) => `${s.name(p.parentId)}:${p.index}${p.into ? " into" : ""}`,
			),
		};
	};

	it("steps through every filter in tree order; where it is now counts once", () => {
		expect(places("c1")).toEqual({
			at: 0,
			list: ["f1:0", "f1:2", "f2:0", "f2:1", "f3:0", "f3:1", "f4:0 into"],
		});
		expect(places("c4")).toEqual({
			at: 5,
			list: ["f1:0", "f1:1", "f1:2", "f2:0", "f2:1", "f3:0", "f4:0 into"],
		});
	});

	it("goes into a closed filter as a whole", () => {
		expect(places("c1", ["f2"]).list).toEqual(["f1:0", "f1:2", "f2:1 into", "f4:0 into"]);
	});

	it("a sub-filter's are around and inside the others, never in itself", () => {
		expect(places("f2").list).toEqual(["f1:0", "f4:0 into", "f1:2"]);
		expect(places("f3").list).toEqual(["f1:0", "f2:0", "f1:1", "f4:0 into", "f1:2"]);
	});

	it("the other kinds stay in their list", () => {
		expect(places("o1")).toEqual({ at: 0, list: ["account:0", "account:2"] });
		expect(places("p1")).toEqual({ at: 0, list: ["pc:0"] });
	});
});

const pointer = (
	s: ReturnType<typeof setup>,
	target: string,
	y: number,
	{ upper = [] as string[], closed = [] as string[] } = {},
) => ({
	targetId: s.id(target),
	at: y,
	inUpperHalf: (id: NodeId) => upper.includes(s.name(id)),
	isOpen: (id: NodeId) => !closed.includes(s.name(id)),
});

describe("dropping on a row (#213)", () => {
	const drop = (node: string, target: string, y: number, options = {}) => {
		const s = setup();
		const to = dropPlace(s.ctx, s.id(node), pointer(s, target, y, options));
		return "reason" in to
			? to.reason
			: `${s.name(to.parentId)}:${to.index}${to.into ? " into" : ""}`;
	};

	it("lands above or below a row of its kind", () => {
		expect(drop("a1", "a3", 0.4, { upper: ["a3"] })).toBe("account:2");
		expect(drop("a1", "a3", 0.6)).toBe("account:3");
		expect(drop("c1", "c3", 0.4)).toBe("f2:0");
		expect(drop("c1", "c3", 0.6)).toBe("f2:1");
		expect(drop("a1", "a1", 0.5)).toBe("account:0");
	});

	it("lands at the end of its kind on the near half of the row that follows", () => {
		expect(drop("a1", "o1", 0.4)).toBe("account:3");
		expect(drop("a1", "o1", 0.6)).toBe("Attributes move only among attributes");
		expect(drop("o1", "a3", 0.6)).toBe("account:0");
		expect(drop("o1", "a3", 0.4)).toBe("Sorts move only among sorts");
	});

	it("its entity's own row is the top of its list", () => {
		expect(drop("a3", "account", 0.5)).toBe("account:0");
		expect(drop("c1", "account", 0.5)).toBe("Conditions move only into a filter");
	});

	it("All attributes' row is the top of the attributes", () => {
		const s = setup(
			QUERY.replace('<attribute name="a1" />', '<all-attributes /><attribute name="a1" />'),
		);
		const targetId = s.fetch.entity.allAttributes!.id;
		const over = (node: string) =>
			dropPlace(s.ctx, s.id(node), {
				targetId,
				at: 0.5,
				inUpperHalf: () => false,
				isOpen: () => true,
			});
		expect(over("a3")).toEqual(at(s, "account", 0));
		expect(reason(over("o1"))).toBe("Sorts move only among sorts");
		expect(reason(over("p1"))).toBe("Attributes stay in pc");
		expect(reason(over("c1"))).toBe("Conditions move only into a filter");
	});

	it("goes into a filter from its middle, to its start from an open one's lower edge", () => {
		expect(drop("c1", "f2", 0.5)).toBe("f2:1 into");
		expect(drop("c1", "f2", 0.9)).toBe("f2:0 into");
		expect(drop("c1", "f2", 0.9, { closed: ["f2"] })).toBe("f2:1 into");
		// Its upper edge is also the end of the conditions above it
		expect(drop("c1", "f2", 0.1)).toBe("f1:2");
		expect(drop("c1", "f4", 0.1)).toBe("f4:0 into");
		// Its own filter: to the end
		expect(drop("c1", "f1", 0.5)).toBe("f1:2 into");
	});

	it("a sub-filter goes between sub-filters at their edges, into one from its middle or its conditions", () => {
		expect(drop("f4", "f2", 0.1)).toBe("f1:0");
		expect(drop("f2", "f4", 0.9)).toBe("f1:2");
		expect(drop("f2", "f4", 0.5)).toBe("f4:0 into");
		expect(drop("f4", "c3", 0.2)).toBe("f2:1 into");
		expect(drop("f2", "f3", 0.5)).toBe("A filter can't move into itself");
		expect(drop("f2", "c3", 0.2)).toMatch(/itself/);
	});

	it("a link-entity goes before or after another, over any row inside it", () => {
		expect(drop("ou", "p1", 0.9, { upper: ["pc"] })).toBe("account:0");
		expect(drop("ou", "p1", 0.1)).toBe("account:1");
		expect(drop("pc", "u1", 0.1)).toBe("account:2");
		expect(drop("pc", "p1", 0.1)).toBe("This can't move into itself");
		expect(drop("pc", "a1", 0.1)).toBe("Link-entities move only among link-entities");
	});

	it("refuses another entity's rows", () => {
		expect(drop("a1", "p1", 0.5)).toBe("Attributes stay in account");
		expect(drop("c1", "p2", 0.5)).toBe("Conditions stay in account's filters");
		expect(drop("c1", "t1", 0.5)).toBe("Conditions stay in account's filters");
		expect(drop("c1", "a1", 0.5)).toBe("Conditions move only into a filter");
	});
});

describe("what's said about a move (#213)", () => {
	const s = setup();
	const words = (node: string, place: Place) => [
		describePlace(s.ctx, s.id(node), place),
		movedText(s.ctx, s.id(node), place),
	];
	it("names the neighbour and the filter it goes into", () => {
		expect(words("c1", at(s, "f2", 0))).toEqual(["Before c3, in f2", 'Moved "c1" to "f2"']);
		expect(words("c1", at(s, "f2", 1))).toEqual(["After c3, in f2", 'Moved "c1" to "f2"']);
		expect(words("c1", { ...at(s, "f2", 1), into: true })[0]).toBe("Into f2, at the end");
		expect(words("c1", { ...at(s, "f2", 0), into: true })[0]).toBe("Into f2, at the start");
		expect(words("a3", at(s, "account", 0))).toEqual([
			"Before a1, in account",
			'Moved "a3" to the top',
		]);
		expect(words("a1", at(s, "account", 2))[1]).toBe('Moved "a1" before "a3"');
		expect(words("a1", at(s, "account", 3))[1]).toBe('Moved "a1" to the bottom');
		expect(words("a1", at(s, "account", 1))[0]).toBe("Where it is now, in account");
	});

	it("calls each kind what the menus call it", () => {
		expect(
			["a1", "o1", "c1", "f1", "f2", "pc"].map((n) => movingNoun(s.fetch, s.id(n))),
		).toEqual(["attribute", "sort", "condition", "filter", "sub-filter", "link-entity"]);
	});
});
