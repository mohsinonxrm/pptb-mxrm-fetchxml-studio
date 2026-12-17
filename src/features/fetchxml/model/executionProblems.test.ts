/**
 * What keeps a query from being sent (#462): only what Dataverse is known to reject. Every query here
 * was run on a live environment (2026-12-16), read-only; the error codes are Dataverse's answers.
 */
import { describe, expect, it } from "vitest";
import { getBlockingWarnings, getExecutionErrors, parseFetchXml } from "./fetchxmlParser";
import { executionProblems, validateQueryRules } from "./fetchxmlRules";

const entity = (body: string, fetch = "") =>
	`<fetch${fetch}><entity name="account"><attribute name="name"/>${body}</entity></fetch>`;
const condition = (attributes: string, inner = "") =>
	entity(`<filter><condition ${attributes}>${inner}</condition></filter>`);
const matchFirst = (filter: string) =>
	entity(
		`${filter}<link-entity name="contact" from="parentcustomerid" to="accountid" link-type="matchfirstrowusingcrossapply" alias="c"><attribute name="fullname" alias="fn"/></link-entity>`,
	);
const any = (alias: string) =>
	`<link-entity name="contact" from="parentcustomerid" to="accountid" link-type="any" alias="${alias}"><filter><condition attribute="statecode" operator="eq" value="0"/></filter></link-entity>`;
const named = (entityname: string) =>
	`<filter><condition entityname="${entityname}" attribute="statecode" operator="eq" value="0"/></filter>`;

const problems = (xml: string) => {
	const result = parseFetchXml(xml);
	const tree = executionProblems(result.fetchNode!).map((p) => p.message);
	// Editor mode stops on the same ones, whatever the parser adds
	const editor = getExecutionErrors(result).map((p) => p.message);
	expect(editor).toEqual(expect.arrayContaining(tree));
	return { tree, editor };
};

describe("queries Dataverse runs", () => {
	it.each([
		[
			"neq comparing two attributes",
			condition('attribute="name" operator="neq" valueof="accountnumber"'),
		],
		["an empty text", condition('attribute="name" operator="eq" value=""')],
		["an empty pattern", condition('attribute="name" operator="like" value=""')],
		["an empty number", condition('attribute="numberofemployees" operator="eq" value=""')],
		["an empty choice", condition('attribute="statecode" operator="eq" value=""')],
		["an empty lookup", condition('attribute="primarycontactid" operator="eq" value=""')],
		["an empty <value>", condition('attribute="name" operator="in"', "<value></value>")],
		[
			"a whole number with a plus",
			condition('attribute="createdon" operator="last-x-days" value="+7"'),
		],
		[
			"a whole number with spaces",
			condition('attribute="createdon" operator="last-x-days" value=" 7 "'),
		],
		[
			"a quick find placeholder",
			condition('attribute="createdon" operator="last-x-days" value="{0}"'),
		],
		["a condition naming a match-first-row link by alias", matchFirst(named("c"))],
		["a condition naming it by its entity", matchFirst(named("contact"))],
		[
			"one alias in two filter links",
			entity(`<filter type="or">${any("x")}${any("x")}</filter>`),
		],
		[
			"a joined link's alias in a filter link",
			entity(
				`<filter>${any("x")}</filter><link-entity name="contact" from="contactid" to="primarycontactid" link-type="outer" alias="x"/>`,
			),
		],
		[
			"an empty rowaggregate",
			'<fetch><entity name="account"><attribute name="name" rowaggregate=""/></entity></fetch>',
		],
	])("%s", (_, xml) => {
		expect(problems(xml)).toEqual({ tree: [], editor: [] });
	});

	it("an operator this tool doesn't know: that's a warning, so it can be run", () => {
		for (const value of ["", ' value="1"'])
			expect(problems(condition(`attribute="name" operator="fxs-new"${value}`)).tree).toEqual(
				[],
			);
	});
});

describe("queries Dataverse rejects", () => {
	it.each([
		["no value (0x8004111e)", condition('attribute="name" operator="eq"'), /needs a value/],
		[
			"an empty date (0x80040239)",
			condition('attribute="createdon" operator="on" value=""'),
			/needs a date/,
		],
		[
			"no <value> (0x80040203)",
			condition('attribute="name" operator="in"'),
			/at least one <value>/,
		],
		[
			"an empty whole number (0x80041139)",
			condition('attribute="createdon" operator="last-x-days" value=""'),
			/whole number/,
		],
		[
			"no attribute on a condition (0x80040203)",
			condition('attribute="" operator="eq" value="1"'),
			/^Choose an attribute: a condition/,
		],
		["a match-first-row alias nothing names (0x80044150)", matchFirst(""), /0x80044150/],
		[
			"an attribute without a name (0x80040203)",
			'<fetch><entity name="account"><attribute name=""/></entity></fetch>',
			/^Choose an attribute: this one/,
		],
		[
			"a link-entity without a name (0x80040203)",
			entity('<link-entity name="" from="a" to="b"/>'),
			/^Choose an entity/,
		],
	])("%s", (_, xml, message) => {
		const { tree, editor } = problems(xml);
		expect(tree).toHaveLength(1);
		expect(tree[0]).toMatch(message);
		expect(editor).toEqual(tree);
	});

	it("what isn't chosen is the one thing it says, in an aggregate query too (#455)", () => {
		const { tree, editor } = problems(
			'<fetch aggregate="true"><entity name="account"><attribute name=""/><link-entity name=""/></entity></fetch>',
		);
		expect(tree).toHaveLength(2);
		expect(editor).toEqual(tree);
	});

	it("a link-entity without from or to is a warning, in the tree too: it can be valid (#455)", () => {
		for (const [attributes, missing] of [
			["", "'from' and 'to'"],
			[' from="a"', "'to'"],
			[' to="b"', "'from'"],
		]) {
			const result = parseFetchXml(entity(`<link-entity name="contact"${attributes}/>`));
			expect(executionProblems(result.fetchNode!)).toEqual([]);
			const warnings = validateQueryRules(result.fetchNode!).filter(
				(f) => f.severity === "warning",
			);
			expect(warnings.map((w) => [w.nodeId, w.message])).toEqual([
				[
					result.fetchNode!.entity.links[0].id,
					`Link-entity 'contact' is missing ${missing}. Dataverse can only infer the join for a system many-to-many relationship.`,
				],
			]);
			expect(getBlockingWarnings(result).map((w) => w.message)).toEqual([
				warnings[0].message,
			]);
		}
	});

	it("a sort by nothing (0x80041133), as Properties leaves one whose attribute is cleared", () => {
		for (const [fetch, message] of [
			["", /^Choose what to sort by: a sort needs an attribute/],
			[' aggregate="true"', /^Choose what to sort by: a sort needs an alias/],
		] as const) {
			const query = parseFetchXml(
				`<fetch${fetch}><entity name="account"><attribute name="name" alias="n"${fetch && ' groupby="true"'}/><order attribute="name"/></entity></fetch>`,
			).fetchNode!;
			query.entity.orders = [{ id: "o", type: "order" }];
			const found = executionProblems(query);
			expect(found.map((p) => p.nodeId)).toEqual(["o"]);
			expect(found[0].message).toMatch(message);
		}
	});
});
