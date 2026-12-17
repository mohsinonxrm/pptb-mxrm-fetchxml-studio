/**
 * The tree's one menu definition (#282): the items of every kind of row, in order, what each runs,
 * and why the ones that can't act can't. The hosts that render it are covered by treeMenuFlows.test.ts.
 */
import { describe, expect, it, vi } from "vitest";
import { parseFetchXml } from "./fetchxmlParser";
import { NON_RETURNING_LINK_TYPES } from "./fetchxmlRules";
import type { FetchNode } from "./nodes";
import type { TreeRowNode } from "./treeLabels";
import {
	ROOT_DELETE_REASON,
	hasTreeMenu,
	treeMenuFor,
	type TreeMenuActions,
	type TreeMenuItem,
} from "./treeMenu";

const parse = (xml: string): FetchNode => parseFetchXml(xml).fetchNode!;
const FETCH = parse(`<fetch><entity name="account">
	<attribute name="name" />
	<order attribute="name" />
	<filter type="and">
		<condition attribute="statecode" operator="eq" value="0" />
		<filter type="or">
			<condition attribute="name" operator="like" value="a%" />
			<link-entity name="task" from="regardingobjectid" to="accountid" link-type="any" />
		</filter>
	</filter>
	<link-entity name="contact" from="parentcustomerid" to="accountid" alias="pc" link-type="outer">
		<all-attributes />
		<attribute name="fullname" />
		<order attribute="fullname" />
	</link-entity>
</entity></fetch>`);
const ROOT = FETCH.entity;
const FILTER = ROOT.filters[0];
const OR_FILTER = FILTER.subfilters[0];
const ANY_LINK = OR_FILTER.links![0];
const CONTACT = ROOT.links[0];

const NAMES: Record<string, string> = { account: "Account", contact: "Contact", task: "Task" };
const menu = (node: TreeRowNode, fetch = FETCH) => treeMenuFor(fetch, node, (n) => NAMES[n]);
/** "Header: item, item (off)" for each section */
const shape = (node: TreeRowNode, fetch = FETCH) =>
	menu(node, fetch).map(
		(s) =>
			`${s.header ? `${s.header}: ` : ""}${s.items
				.map((i) => `${i.label}${i.disabledReason ? " (off)" : ""}`)
				.join(", ")}`,
	);
const items = (node: TreeRowNode, fetch = FETCH) => menu(node, fetch).flatMap((s) => s.items);
const item = (node: TreeRowNode, key: TreeMenuItem["key"], fetch = FETCH) =>
	items(node, fetch).find((i) => i.key === key)!;
const actions = () =>
	({
		onAddAttribute: vi.fn(),
		onAddAllAttributes: vi.fn(),
		onAddOrder: vi.fn(),
		onAddFilter: vi.fn(),
		onAddSubfilter: vi.fn(),
		onAddCondition: vi.fn(),
		onAddLinkEntity: vi.fn(),
		onSelectAttributes: vi.fn(),
		onChangeEntity: vi.fn(),
		onFilterOnAttribute: vi.fn(),
		onOrderByAttribute: vi.fn(),
		onDuplicate: vi.fn(),
		onCopyFetchXml: vi.fn(),
		onDelete: vi.fn(),
	}) satisfies TreeMenuActions;
/** Runs the item and returns which action it called, with what */
const ran = (node: TreeRowNode, key: TreeMenuItem["key"], fetch = FETCH) => {
	const on = actions();
	item(node, key, fetch).run(on);
	return Object.entries(on).flatMap(([name, fn]) => fn.mock.calls.map((args) => [name, ...args]));
};

const EMPTY = parse(
	`<fetch><entity name="account"><link-entity name="contact" from="parentcustomerid" to="accountid" alias="contact" /></entity></fetch>`,
);

describe("the items of each row (#282)", () => {
	it("the root entity: adds, Change entity…, and a Delete that says why it can't", () => {
		expect(shape(ROOT)).toEqual([
			"Add to Account: All attributes, Select attributes…, Blank attribute, Order by, Condition (in the existing filter), Link-entity",
			"Change entity…, Copy FetchXML for this node",
			"Delete (off)",
		]);
		expect(item(ROOT, "delete").disabledReason).toBe(
			"The root entity can't be deleted. Use Change entity… instead",
		);
		expect(item(ROOT, "delete").disabledReason).toBe(ROOT_DELETE_REASON);
		expect(ran(ROOT, "delete")).toEqual([]);
		expect(ran(ROOT, "change-entity")).toEqual([["onChangeEntity"]]);
	});

	it("an entity or link-entity without a filter offers Filter", () => {
		expect(shape(EMPTY.entity, EMPTY)[0]).toBe(
			"Add to Account: All attributes, Select attributes…, Blank attribute, Order by, Filter, Link-entity",
		);
		expect(ran(EMPTY.entity, "filter", EMPTY)).toEqual([["onAddFilter", EMPTY.entity.id]]);
		// The alias that only repeats the logical name isn't worth saying
		expect(shape(EMPTY.entity.links[0], EMPTY)[0]).toMatch(/^Add to Contact: .*, Filter, /);
	});

	it("with a filter, offers a condition in it, enabled", () => {
		expect(items(ROOT).some((i) => i.key === "filter")).toBe(false);
		expect(item(ROOT, "condition").disabledReason).toBeUndefined();
		expect(ran(ROOT, "condition")).toEqual([["onAddCondition", FILTER.id]]);
	});

	it("with several filters, prefers an and filter, and never quick find when there's another", () => {
		const target = (filters: string) => {
			const fetch = parse(`<fetch><entity name="account">${filters}</entity></fetch>`);
			const [[, id]] = ran(fetch.entity, "condition", fetch) as [string, string][];
			return fetch.entity.filters.findIndex((f) => f.id === id);
		};
		const and = `<filter type="and"><condition attribute="a" operator="null" /></filter>`;
		const or = `<filter type="or"><condition attribute="b" operator="null" /></filter>`;
		const quick = (type: string) =>
			`<filter type="${type}" isquickfindfields="1"><condition attribute="c" operator="like" value="{0}" /></filter>`;
		expect(target(or + and)).toBe(1);
		expect(target(quick("or") + or + and)).toBe(2);
		expect(target(quick("and") + or)).toBe(1);
		expect(target(quick("and") + and)).toBe(1);
		expect(target(or + or)).toBe(0);
		// Nothing else to add to
		expect(target(quick("or") + quick("and"))).toBe(0);
	});

	it("says which items open a dialog", () => {
		const opening = [...items(ROOT), ...items(CONTACT), ...items(FILTER)]
			.filter((i) => i.opensDialog)
			.map((i) => i.key);
		expect(opening).toEqual(["select-attributes", "change-entity", "select-attributes"]);
	});

	it("a link-entity: named with its alias, no Change entity…, and it can be deleted", () => {
		expect(shape(CONTACT)).toEqual([
			"Add to Contact (pc): All attributes, Select attributes…, Blank attribute, Order by, Filter, Link-entity",
			"Duplicate, Copy FetchXML for this node",
			"Delete",
		]);
		expect(ran(CONTACT, "delete")).toEqual([["onDelete", { id: CONTACT.id, descendants: 3 }]]);
	});

	it("a filter: condition, sub-filter and the filter link types", () => {
		expect(shape(FILTER)).toEqual([
			"Add to this filter: Condition, Sub-filter, Link-entity (any/not any/all)",
			"Duplicate, Copy FetchXML for this node",
			"Delete",
		]);
		expect(ran(FILTER, "condition")).toEqual([["onAddCondition", FILTER.id]]);
		expect(ran(FILTER, "sub-filter")).toEqual([["onAddSubfilter", FILTER.id]]);
		expect(ran(FILTER, "link-entity")).toEqual([["onAddLinkEntity", FILTER.id]]);
	});

	it("a condition: both go into the filter that holds it, however deep", () => {
		const nested = OR_FILTER.conditions[0];
		expect(shape(nested)).toEqual([
			"Add to this filter: Add condition, Sub-filter",
			"Duplicate, Copy FetchXML for this node",
			"Delete",
		]);
		expect(ran(nested, "condition")).toEqual([["onAddCondition", OR_FILTER.id]]);
		expect(ran(nested, "sub-filter")).toEqual([["onAddSubfilter", OR_FILTER.id]]);
	});

	it("an attribute and a sort: another one, into what holds them", () => {
		const unsorted = parse(
			`<fetch><entity name="account"><attribute name="name" /></entity></fetch>`,
		);
		expect(shape(unsorted.entity.attributes[0], unsorted)).toEqual([
			"Add to Account: Add attribute, Filter on this attribute, Order by this attribute",
			"Copy FetchXML for this node",
			"Delete",
		]);
		// Sorted by it already
		expect(shape(CONTACT.attributes[0])).toEqual([
			"Add to Contact (pc): Add attribute, Filter on this attribute, Order by this attribute (off)",
			"Copy FetchXML for this node",
			"Delete",
		]);
		expect(ran(CONTACT.attributes[0], "attribute")).toEqual([["onAddAttribute", CONTACT.id]]);
		expect(shape(ROOT.orders[0])).toEqual([
			"Add to Account: Add order",
			"Copy FetchXML for this node",
			"Delete",
		]);
		expect(ran(CONTACT.orders[0], "order")).toEqual([["onAddOrder", CONTACT.id]]);
	});

	it("what starts from an attribute, and the commands on the node", () => {
		const id = ROOT.attributes[0].id;
		expect(ran(ROOT.attributes[0], "filter-on")).toEqual([["onFilterOnAttribute", id]]);
		expect(ran(ROOT.attributes[0], "order-by")).toEqual([["onOrderByAttribute", id]]);
		expect(ran(FILTER, "duplicate")).toEqual([["onDuplicate", FILTER.id]]);
		expect(ran(ROOT.orders[0], "copy")).toEqual([["onCopyFetchXml", ROOT.orders[0].id]]);
		expect(item(FILTER, "duplicate").shortcut).toBe("Ctrl+D");
		expect(item(FILTER, "copy").shortcut).toBe("Ctrl+C");
	});

	it("Duplicate where it's of use: an attribute only in an aggregate query, never a sort", () => {
		const aggregate = { ...FETCH, options: { ...FETCH.options, aggregate: true } };
		const offers = (node: TreeRowNode, fetch = FETCH) =>
			items(node, fetch).some((i) => i.key === "duplicate");
		expect(offers(ROOT.attributes[0])).toBe(false);
		expect(offers(ROOT.attributes[0], aggregate)).toBe(true);
		for (const node of [ROOT, ROOT.orders[0], CONTACT.allAttributes!])
			expect(offers(node, aggregate)).toBe(false);
	});

	it("says why Dataverse can't sort by the attribute's type", () => {
		const attribute = ROOT.attributes[0];
		const menu = treeMenuFor(
			FETCH,
			attribute,
			undefined,
			(entity, name) => `${entity}.${name}`,
		);
		expect(menu[0].items.find((i) => i.key === "order-by")?.disabledReason).toBe(
			"account.name",
		);
	});

	it("All attributes: Copy and Delete; the query: no menu", () => {
		expect(shape(CONTACT.allAttributes!)).toEqual(["Copy FetchXML for this node", "Delete"]);
		expect(menu(FETCH)).toEqual([]);
		expect(hasTreeMenu(FETCH)).toBe(false);
		expect(hasTreeMenu(ROOT)).toBe(true);
	});

	it("before metadata loads, names entities by their logical names", () => {
		expect(treeMenuFor(FETCH, ROOT)[0].header).toBe("Add to account");
		expect(treeMenuFor(FETCH, CONTACT)[0].header).toBe("Add to contact (pc)");
	});
});

describe("link types that return no attributes", () => {
	it.each([...NON_RETURNING_LINK_TYPES])(
		"%s: attributes and sorts say why they can't",
		(type) => {
			const fetch = structuredClone(FETCH);
			const link = fetch.entity.links[0];
			link.linkType = type as typeof link.linkType;
			const reason = `This "${type}" link returns no attributes, so it can't have attributes or sorts`;
			for (const key of [
				"all-attributes",
				"select-attributes",
				"attribute",
				"order",
			] as const)
				expect(item(link, key, fetch).disabledReason, key).toBe(reason);
			for (const key of ["filter", "link-entity", "delete"] as const)
				expect(item(link, key, fetch).disabledReason, key).toBeUndefined();
			// Parsed XML can hold an attribute or a sort there anyway: no more beside it
			expect(item(link.attributes[0], "attribute", fetch).disabledReason).toBe(reason);
			expect(item(link.orders[0], "order", fetch).disabledReason).toBe(reason);
			expect(item(link.attributes[0], "order-by", fetch).disabledReason).toBe(reason);
			expect(item(link.attributes[0], "filter-on", fetch).disabledReason).toBeUndefined();
			expect(item(link.attributes[0], "delete", fetch).disabledReason).toBeUndefined();
		},
	);

	it("matchfirstrowusingcrossapply: attributes, but no sorts in it (#470)", () => {
		const fetch = structuredClone(FETCH);
		const link = fetch.entity.links[0];
		link.linkType = "matchfirstrowusingcrossapply";
		const reason =
			'This "Match first row" link can\'t have sorts. Use Order by this attribute on one of its attributes';
		expect(item(link, "order", fetch).disabledReason).toBe(reason);
		expect(item(link.orders[0], "order", fetch).disabledReason).toBe(reason);
		expect(item(link, "attribute", fetch).disabledReason).toBeUndefined();
		expect(item({ ...link, attributes: [] }, "order", fetch).disabledReason).toBe(
			'This "Match first row" link can\'t have sorts. Add an attribute to it, then use Order by this attribute',
		);
		// What it points to can be used
		link.orders = [];
		expect(item(link.attributes[0], "order-by", fetch).disabledReason).toBeUndefined();
	});

	it("a link-entity inside a filter is one of them", () => {
		expect(item(ANY_LINK, "attribute").disabledReason).toMatch(/^This "any" link/);
	});
});

describe("every menu", () => {
	const all: TreeRowNode[] = [
		ROOT,
		ROOT.attributes[0],
		ROOT.orders[0],
		FILTER,
		FILTER.conditions[0],
		OR_FILTER,
		ANY_LINK,
		CONTACT,
		CONTACT.allAttributes!,
	];
	it("ends with Delete on its own, in danger, with Del", () => {
		for (const node of all) {
			const last = menu(node).at(-1)!;
			expect(last.key).toBe("delete");
			expect(last.items).toHaveLength(1);
			expect(last.items[0]).toMatchObject({ label: "Delete", danger: true, shortcut: "Del" });
			expect(items(node).filter((i) => i.danger)).toHaveLength(1);
		}
	});

	it("has no Move items (#213)", () => {
		const labels = all.flatMap((node) => items(node).map((i) => i.label));
		expect(labels.filter((l) => /move/i.test(l))).toEqual([]);
	});

	it("has each key once, and … only where something opens", () => {
		for (const node of all) {
			const keys = items(node).map((i) => i.key);
			expect(new Set(keys).size).toBe(keys.length);
			for (const i of items(node))
				expect(i.label.endsWith("…"), i.label).toBe(
					i.key === "select-attributes" || i.key === "change-entity",
				);
		}
	});
});
