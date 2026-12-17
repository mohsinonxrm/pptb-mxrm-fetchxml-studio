/**
 * Duplicate, Filter on this attribute and Order by this attribute (#282 part 2). What Dataverse
 * accepts was checked live on 2026-12-16; see treeCommands.ts.
 */
import { describe, expect, it } from "vitest";
import { clearColumnFilters } from "./columnFilters";
import { generateFetchXml, generateNodeFetchXml } from "./fetchxml";
import { parseFetchXml } from "./fetchxmlParser";
import { validateQueryRules } from "./fetchxmlRules";
import type { FetchNode } from "./nodes";
import {
	CHOOSE_ATTRIBUTE_REASON,
	duplicateNode,
	duplicateReason,
	filterOnAttribute,
	orderByAttribute,
} from "./treeCommands";

const parse = (body: string, fetch = ""): FetchNode =>
	parseFetchXml(`<fetch${fetch}><entity name="account">${body}</entity></fetch>`).fetchNode!;
let next = 0;
const newId = () => `new_${++next}`;
/** The query as written, on one line */
const xml = (fetch: FetchNode) =>
	generateFetchXml(fetch)
		.replace(/\s*\n\s*/g, "")
		.replace(/^<fetch[^>]*><entity name="account">|<\/entity><\/fetch>$/g, "");
const duplicated = (fetch: FetchNode, id: string) => xml(duplicateNode(fetch, id, newId)!.fetch);
/** Every node id in a query */
const ids = (node: unknown): string[] =>
	Array.isArray(node)
		? node.flatMap(ids)
		: node && typeof node === "object"
			? Object.entries(node).flatMap(([key, value]) =>
					key === "extraAttributes" || key === "valueAttributes"
						? []
						: key === "id"
							? [value as string]
							: ids(value),
				)
			: [];
const errors = (fetch: FetchNode) =>
	validateQueryRules(fetch).filter((f) => f.severity === "error");

const COND = '<condition attribute="statecode" operator="eq" value="0" />';

describe("Duplicate", () => {
	it("a condition: an equal one right after it, with its value and saved names", () => {
		const own =
			'<condition attribute="primarycontactid" operator="in"><value uiname="Ann">1</value><value>2</value></condition>';
		const fetch = parse(`<filter type="and">${own}${COND}</filter>`);
		expect(duplicated(fetch, fetch.entity.filters[0].conditions[0].id)).toBe(
			`<filter type="and">${own}${own}${COND}</filter>`,
		);
	});

	it("a filter with everything in it, where it is: at the top or inside another", () => {
		const or = `<filter type="or">${COND}<filter type="and">${COND}</filter></filter>`;
		const fetch = parse(
			`<filter type="and">${or}${COND}</filter>`.replace(or + COND, COND + or),
		);
		const root = fetch.entity.filters[0];
		expect(duplicated(fetch, root.subfilters[0].id)).toBe(
			`<filter type="and">${COND}${or}${or}</filter>`,
		);
		expect(duplicated(fetch, root.id)).toBe(
			`<filter type="and">${COND}${or}</filter>`.repeat(2),
		);
	});

	it("only one filter can have the union hint: the original keeps it", () => {
		const union = `<filter type="or" hint="union">${COND}${COND}</filter>`;
		const plain = union.replace(' hint="union"', "");
		const fetch = parse(`<filter type="and">${union}</filter>`);
		const inner = fetch.entity.filters[0].subfilters[0];
		const copied = duplicateNode(fetch, inner.id, newId)!.fetch;
		expect(xml(copied)).toBe(`<filter type="and">${union}${plain}</filter>`);
		expect(errors(copied)).toEqual([]);
		// Also when it's inside the one that's copied
		expect(duplicated(fetch, fetch.entity.filters[0].id)).toBe(
			`<filter type="and">${union}</filter><filter type="and">${plain}</filter>`,
		);
	});

	it("a copy of a copy gets the next alias, not a longer one", () => {
		let fetch = parse('<link-entity name="contact" from="a" to="b" alias="c" />');
		for (let i = 0; i < 3; i++)
			fetch = duplicateNode(fetch, fetch.entity.links.at(-1)!.id, newId)!.fetch;
		expect(fetch.entity.links.map((l) => l.alias)).toEqual(["c", "c_a1", "c_b1", "c_c1"]);
	});

	it("gives every node of the copy an id of its own, and leaves the rest as it was", () => {
		const fetch = parse(
			`<filter type="and">${COND}<filter type="or">${COND}<link-entity name="task" from="a" to="b" link-type="any"><filter type="and">${COND}</filter></link-entity></filter></filter>` +
				`<link-entity name="contact" from="a" to="b" alias="c"><all-attributes /><attribute name="fullname" /><order attribute="fullname" /><filter type="and">${COND}</filter><link-entity name="task" from="a" to="b" alias="t" /></link-entity>`,
		);
		const before = ids(fetch);
		for (const node of [fetch.entity.filters[0], fetch.entity.links[0]]) {
			const result = duplicateNode(fetch, node.id, newId)!;
			const after = ids(result.fetch);
			expect(new Set(after).size).toBe(after.length);
			expect(after.length).toBe(before.length + ids(node).length);
			expect(after.filter((id) => before.includes(id))).toEqual(before);
		}
		expect(ids(fetch)).toEqual(before);
	});

	it("a link-entity: new aliases, which the references inside it follow", () => {
		const fetch = parse(
			`<filter type="and"><condition attribute="lastname" operator="not-null" entityname="c" /></filter>` +
				`<link-entity name="contact" from="a" to="b" alias="c"><filter type="and"><condition attribute="lastname" operator="eq" valueof="c.firstname" /><condition attribute="name" operator="eq" valueof="other.name" /></filter>` +
				`<link-entity name="task" from="a" to="b" alias="t"><order attribute="subject" entityname="t" /></link-entity></link-entity>`,
		);
		const { fetch: after, copy } = duplicateNode(fetch, fetch.entity.links[0].id, newId)!;
		const written = generateNodeFetchXml(copy);
		expect(written).toContain('alias="c_a1"');
		expect(written).toContain('valueof="c_a1.firstname"');
		expect(written).toContain('valueof="other.name"');
		expect(written).toContain('alias="t_a1"');
		expect(written).toContain('entityname="t_a1"');
		// The original and what uses it are as they were
		expect(after.entity.links[0]).toEqual(fetch.entity.links[0]);
		expect(after.entity.filters).toEqual(fetch.entity.filters);
		expect(after.entity.links[1]).toBe(copy);
	});

	it("a join without an alias: the copy gets one, unless something uses the join's name", () => {
		const join = (alias = "") =>
			`<link-entity name="contact" from="a" to="b"${alias && ` alias="${alias}"`}></link-entity>`;
		const plain = parse(join());
		expect(duplicated(plain, plain.entity.links[0].id)).toBe(`${join()}${join("contact_a1")}`);
		const uses = [
			'<filter type="and"><condition attribute="lastname" operator="null" entityname="contact" /></filter>',
			'<filter type="and"><condition attribute="name" operator="eq" valueof="contact.lastname" /></filter>',
			'<order attribute="lastname" entityname="contact" />',
		];
		for (const use of uses) {
			const fetch = parse(`${use}${join()}`);
			const [link] = fetch.entity.links;
			expect(duplicateReason(fetch, link), use).toBe(
				"Give this link-entity an alias first: a filter or a sort uses its name",
			);
			expect(duplicateNode(fetch, link.id, newId), use).toBeUndefined();
			// Inside the one duplicated: the reason says which one
			const outer = parse(
				`${use}<link-entity name="task" from="a" to="b" alias="t">${join()}</link-entity>`,
			);
			expect(duplicateReason(outer, outer.entity.links[0]), use).toBe(
				"Give the link-entity contact inside it an alias first: a filter or a sort uses its name",
			);
			// With an alias, but still named by its entity: that can't stay either
			const aliased = parse(`${use}${join("c")}`);
			expect(duplicateReason(aliased, aliased.entity.links[0]), use).toBe(
				"A filter or a sort uses the name of this link-entity. Change it there to the alias, c, first",
			);
			const byAlias = parse(`${use.replaceAll("contact", "c")}${join("c")}`);
			expect(duplicateReason(byAlias, byAlias.entity.links[0]), use).toBeUndefined();
		}
	});

	it("a name that means something else doesn't count as the join's", () => {
		// A self-join: entityname with the root entity's name is the root entity
		const fetch = parse(
			`<filter type="and"><condition attribute="name" operator="null" entityname="account" /></filter><link-entity name="account" from="a" to="b" />`,
		);
		expect(duplicateReason(fetch, fetch.entity.links[0])).toBeUndefined();
		expect(duplicated(fetch, fetch.entity.links[0].id)).toContain('alias="account_a1"');
	});

	it("one without an entity yet has none to make an alias from (#455)", () => {
		const blank = '<link-entity name=""><link-entity name=""></link-entity></link-entity>';
		const fetch = parse(blank);
		expect(duplicated(fetch, fetch.entity.links[0].id)).toBe(blank + blank);
	});

	it("link-entities in a filter keep having no alias: nothing can name them", () => {
		const any = '<link-entity name="task" from="a" to="b" link-type="any"></link-entity>';
		const fetch = parse(`<filter type="or">${any}</filter>`);
		expect(duplicated(fetch, fetch.entity.filters[0].links[0].id)).toBe(
			`<filter type="or">${any}${any}</filter>`,
		);
	});

	it("an attribute in an aggregate query: a new alias, unique whatever its case", () => {
		const fetch = parse(
			'<attribute name="revenue" alias="total" aggregate="sum" /><attribute name="name" alias="TOTAL_A1" groupby="true" />',
			' aggregate="true"',
		);
		const result = duplicateNode(fetch, fetch.entity.attributes[0].id, newId)!;
		expect(xml(result.fetch)).toBe(
			'<attribute name="revenue" alias="total" aggregate="sum" /><attribute name="revenue" alias="total_b1" aggregate="sum" /><attribute name="name" alias="TOTAL_A1" groupby="true" />',
		);
		expect(errors(result.fetch)).toEqual([]);
	});

	it("aliases inside a copied link-entity are new too, and its sorts follow them", () => {
		const fetch = parse(
			'<attribute name="name" alias="n" aggregate="count" /><link-entity name="contact" from="a" to="b" alias="c"><attribute name="statecode" alias="s" groupby="true" /><order alias="s" /></link-entity>',
			' aggregate="true"',
		);
		const result = duplicateNode(fetch, fetch.entity.links[0].id, newId)!;
		expect(generateNodeFetchXml(result.copy)).toMatch(
			/alias="s_a1"[^]*<order alias="s_a1" \/>/,
		);
		expect(errors(result.fetch)).toEqual([]);
	});

	it("not an attribute in a normal query, a sort, or a node that isn't there", () => {
		const fetch = parse('<attribute name="name" /><order attribute="name" />');
		for (const id of [fetch.entity.attributes[0].id, fetch.entity.orders[0].id, "gone"])
			expect(duplicateNode(fetch, id, newId)).toBeUndefined();
	});
});

describe("Filter on this attribute", () => {
	const NEW = '<condition attribute="revenue" operator="eq" />';
	const ATTRIBUTE = '<attribute name="revenue" />';
	const filtered = (filters: string) => {
		const fetch = parse(ATTRIBUTE + filters);
		return xml(filterOnAttribute(fetch, fetch.entity.attributes[0].id, newId)!.fetch).replace(
			ATTRIBUTE,
			"",
		);
	};

	it("without a filter: a new and filter", () => {
		expect(filtered("")).toBe(`<filter type="and">${NEW}</filter>`);
	});

	it("into the and filter that's there, as its last condition", () => {
		expect(filtered(`<filter type="and">${COND}</filter>`)).toBe(
			`<filter type="and">${COND}${NEW}</filter>`,
		);
	});

	it("an or filter is wrapped with it in a new and filter, and keeps its settings", () => {
		for (const or of [
			`<filter type="or" hint="union">${COND}</filter>`,
			`<filter type="or" isquickfindfields="1">${COND}</filter>`,
			// Quick find's conditions are searched as one, whatever its type
			`<filter type="and" isquickfindfields="1">${COND}</filter>`,
		])
			expect(filtered(or)).toBe(`<filter type="and">${NEW}${or}</filter>`);
	});

	it("not among the grid's column filters, which Clear column filters removes", () => {
		const fetch = parse(`${ATTRIBUTE}<filter type="and">${COND}</filter>`);
		const group = fetch.entity.filters[0];
		const result = filterOnAttribute(fetch, fetch.entity.attributes[0].id, newId, group.id)!;
		expect(xml(result.fetch)).toBe(
			`${ATTRIBUTE}<filter type="and">${NEW}<filter type="and">${COND}</filter></filter>`,
		);
		expect(xml(clearColumnFilters(result.fetch, group.id))).toBe(
			`${ATTRIBUTE}<filter type="and">${NEW}</filter>`,
		);
	});

	it("with several filters: the and one, else the first one is wrapped in place", () => {
		const or = `<filter type="or">${COND}</filter>`;
		const and = `<filter type="and">${COND}</filter>`;
		expect(filtered(or + and)).toBe(`${or}<filter type="and">${COND}${NEW}</filter>`);
		expect(filtered(or + or)).toBe(`<filter type="and">${NEW}${or}</filter>${or}`);
	});

	it("on a link-entity's attribute: into that link-entity, also inside a filter", () => {
		const link = (type: string, filter = "") =>
			`<link-entity name="contact" from="a" to="b" link-type="${type}">${ATTRIBUTE}${filter}</link-entity>`;
		const joined = parse(link("outer"));
		expect(
			xml(filterOnAttribute(joined, joined.entity.links[0].attributes[0].id, newId)!.fetch),
		).toBe(link("outer", `<filter type="and">${NEW}</filter>`));
		const inside = parse(`<filter type="or">${COND}${link("any")}</filter>`);
		const attribute = inside.entity.filters[0].links[0].attributes[0];
		expect(xml(filterOnAttribute(inside, attribute.id, newId)!.fetch)).toBe(
			`<filter type="or">${COND}${link("any", `<filter type="and">${NEW}</filter>`)}</filter>`,
		);
	});

	it("not before the attribute is chosen", () => {
		const fetch = parse('<attribute name="" />');
		expect(filterOnAttribute(fetch, fetch.entity.attributes[0].id, newId)).toBeUndefined();
	});
});

describe("Order by this attribute", () => {
	/** The plan, with the name of what the order goes in */
	const order = (body: string, fetchAttributes = "", typeIssue?: string) => {
		const fetch = parse(body, fetchAttributes);
		const container = fetch.entity.attributes.length ? fetch.entity : fetch.entity.links[0];
		const plan = orderByAttribute(fetch, container.attributes[0], typeIssue);
		if ("reason" in plan) return plan;
		const { parentId, ...sort } = plan;
		const parent = [fetch.entity, ...fetch.entity.links].find((c) => c.id === parentId);
		return { ...sort, in: parent?.name };
	};
	const SORTED = { reason: "The query is already sorted by this attribute" };

	it("by its name; in an aggregate query by its alias, which it needs", () => {
		expect(order('<attribute name="name" alias="n" />')).toEqual({
			attribute: "name",
			in: "account",
		});
		expect(
			order('<attribute name="name" alias="n" groupby="true" />', ' aggregate="true"'),
		).toEqual({ alias: "n", in: "account" });
		expect(order('<attribute name="name" groupby="true" />', ' aggregate="true"')).toEqual({
			reason: "Give the attribute an alias first: an aggregate query sorts by it",
		});
	});

	it("not twice, wherever the sort is", () => {
		expect(order('<attribute name="name" /><order attribute="name" />')).toEqual(SORTED);
		expect(order('<attribute name="name" /><order attribute="revenue" />')).toEqual({
			attribute: "name",
			in: "account",
		});
		const link =
			'<link-entity name="contact" from="a" to="b" alias="c"><attribute name="fullname" /></link-entity>';
		expect(order(`<order attribute="fullname" entityname="c" />${link}`)).toEqual(SORTED);
		expect(order(`<order attribute="fullname" />${link}`)).toEqual({
			attribute: "fullname",
			in: "contact",
		});
	});

	it("from the root for a matchfirstrowusingcrossapply link-entity, which can't hold sorts", () => {
		const link = (alias: string) =>
			`<link-entity name="contact" from="a" to="b"${alias} link-type="matchfirstrowusingcrossapply"><attribute name="fullname" /></link-entity>`;
		const sort = { attribute: "fullname", in: "account" };
		expect(order(link(' alias="c"'))).toEqual({ ...sort, entityname: "c" });
		expect(order(link(""))).toEqual({ ...sort, entityname: "contact" });
		expect(order(link("") + link(""))).toEqual({
			reason: "Give this link-entity an alias to sort by its columns",
		});
		// It has an alias, but that names the root entity
		expect(order(link(' alias="account"'))).toEqual({
			reason: "This link-entity's alias is the root entity's name. Change the alias to sort by its columns",
		});
	});

	it("says why a type can't be sorted by, and asks for an attribute first", () => {
		expect(order('<attribute name="logo" />', "", "No sorting")).toEqual({
			reason: "No sorting",
		});
		expect(order('<attribute name="" />')).toEqual({
			reason: CHOOSE_ATTRIBUTE_REASON,
		});
	});
});

describe("a node's own FetchXML", () => {
	it("is its part of the query, whatever it is", () => {
		const fetch = parse(
			`<attribute name="name" /><order attribute="name" /><filter type="and">${COND}<filter type="or">${COND}</filter></filter><link-entity name="contact" from="a" to="b" alias="c"><all-attributes /></link-entity>`,
		);
		const { entity } = fetch;
		const query = generateFetchXml(fetch).replace(/^\s+/gm, "");
		for (const node of [
			entity,
			entity.attributes[0],
			entity.orders[0],
			entity.filters[0],
			entity.filters[0].conditions[0],
			entity.links[0],
			entity.links[0].allAttributes!,
		]) {
			const own = generateNodeFetchXml(node);
			expect(own).toMatch(/^</);
			expect(query).toContain(own.replace(/^\s+/gm, ""));
		}
	});
});
