import { describe, expect, it } from "vitest";
import {
	inLogicalNames,
	conditionLogicalText,
	countDescendants,
	containerName,
	deleteTargetOf,
	deletedText,
	linkEntityLabel,
	linkEntityLookup,
	readableAttribute,
	readableCondition,
	readableEntity,
	readableFilter,
	readableLink,
	readableOrder,
	showsNoAttributesHint,
	type LabelAttribute,
	type TreeRowNode,
	type ReadableLabel,
	formatLogicalValue,
} from "./treeLabels";
import { parseFetchXml } from "./fetchxmlParser";
import { ALL_OPERATORS, operatorValueShape } from "./operators";
import type { ConditionNode, LinkEntityNode } from "./nodes";

const link = (overrides: Partial<LinkEntityNode>): LinkEntityNode => ({
	id: "l1",
	type: "link-entity",
	name: "contact",
	from: "contactid",
	to: "primarycontactid",
	linkType: "outer",
	attributes: [],
	orders: [],
	filters: [],
	links: [],
	...overrides,
});

describe("linkEntityLabel (#25)", () => {
	it("names the parent's lookup (to) for a many-to-one join", () => {
		expect(linkEntityLabel(link({ relationshipType: "N1" }), "accountid")).toBe(
			"contact via primarycontactid (outer)",
		);
	});

	it("names the related entity's lookup (from) for a one-to-many join", () => {
		const l = link({
			from: "parentcustomerid",
			to: "accountid",
			linkType: "inner",
			relationshipType: "1N",
		});
		expect(linkEntityLabel(l)).toBe("contact via parentcustomerid (inner)");
	});

	it("treats a join to the parent's primary key as one-to-many without a relationship type", () => {
		const l = link({ from: "parentcustomerid", to: "accountid" });
		expect(linkEntityLookup(l, "accountid")).toBe("parentcustomerid");
		expect(linkEntityLookup(l, undefined)).toBe("accountid");
		expect(linkEntityLookup(link({}), "accountid")).toBe("primarycontactid");
	});

	it("keeps the alias label unchanged", () => {
		expect(linkEntityLabel(link({ alias: "owner", linkType: "inner" }), "accountid")).toBe(
			"owner (inner)",
		);
	});

	it("falls back to the name when no attribute is set", () => {
		expect(linkEntityLabel(link({ from: "", to: "" }))).toBe("contact (outer)");
		expect(linkEntityLabel(link({ from: "contactid", to: "", relationshipType: "N1" }))).toBe(
			"contact via contactid (outer)",
		);
	});
});

describe("showsNoAttributesHint (#24)", () => {
	it("shows for a returning link type with no attributes", () => {
		expect(showsNoAttributesHint(link({ linkType: "inner" }))).toBe(true);
		expect(showsNoAttributesHint(link({ linkType: "matchfirstrowusingcrossapply" }))).toBe(
			true,
		);
	});

	it("doesn't show before its entity is chosen (#455)", () => {
		expect(showsNoAttributesHint(link({ name: "" }))).toBe(false);
		expect(readableLink(link({ name: "", from: "", to: "" }), undefined)).toEqual({
			logical: "(no entity) (outer)",
			label: "(no entity) · outer join",
		});
	});

	it("doesn't show for link types that can't return attributes", () => {
		for (const linkType of ["exists", "in", "any", "not any", "all", "not all"] as const) {
			expect(showsNoAttributesHint(link({ linkType }))).toBe(false);
		}
	});

	it("doesn't show with attributes, all-attributes or for an intersect link-entity", () => {
		expect(
			showsNoAttributesHint(
				link({ attributes: [{ id: "a", type: "attribute", name: "fullname" }] }),
			),
		).toBe(false);
		expect(
			showsNoAttributesHint(
				link({ allAttributes: { id: "aa", type: "all-attributes", enabled: true } }),
			),
		).toBe(false);
		expect(
			showsNoAttributesHint(
				link({ allAttributes: { id: "aa", type: "all-attributes", enabled: false } }),
			),
		).toBe(true);
		expect(showsNoAttributesHint(link({ intersect: true }))).toBe(false);
	});
});

describe("countDescendants (#24)", () => {
	const fetch = parseFetchXml(`<fetch>
	<entity name="account">
		<attribute name="name" />
		<filter>
			<condition attribute="statecode" operator="eq" value="0" />
			<filter type="or">
				<condition attribute="name" operator="like" value="a%" />
			</filter>
			<link-entity name="task" from="regardingobjectid" to="accountid" link-type="not any" />
		</filter>
		<link-entity name="contact" from="contactid" to="primarycontactid" link-type="outer">
			<all-attributes />
			<attribute name="fullname" />
			<order attribute="fullname" />
			<link-entity name="systemuser" from="systemuserid" to="owninguser" />
		</link-entity>
		<link-entity name="systemuser" from="systemuserid" to="owninguser" />
	</entity>
</fetch>`).fetchNode!;
	const [filter] = fetch.entity.filters;
	const [contact, empty] = fetch.entity.links;

	it("counts every item at any depth", () => {
		// condition, sub-filter + its condition, link-entity
		expect(countDescendants(filter)).toBe(4);
		// all-attributes, attribute, order, nested link-entity
		expect(countDescendants(contact)).toBe(4);
		expect(countDescendants(fetch.entity)).toBe(1 + 1 + 4 + 1 + 4 + 1);
	});

	it("is 0 for an empty link-entity", () => {
		expect(countDescendants(empty)).toBe(0);
	});

	it("words the delete toast for a row alone, with one item and with many (#282)", () => {
		expect(deletedText("Status equals Active", 0)).toBe('Deleted "Status equals Active"');
		expect(deletedText("Any of these (or)", 1)).toBe(
			'Deleted "Any of these (or)" and 1 item inside it',
		);
		expect(deletedText("All of these (and)", 6)).toBe(
			'Deleted "All of these (and)" and 6 items inside it',
		);
	});

	it("names what holds a node: display name, a telling alias, or the filter's words (#282)", () => {
		const names = (logical: string) => ({ account: "Account", contact: "Contact" })[logical];
		const link = { ...fetch.entity.links[0], name: "contact" };
		expect(containerName(fetch.entity, names)).toBe("Account");
		expect(containerName(fetch.entity, () => undefined)).toBe("account");
		expect(containerName({ ...link, alias: "pc" }, names)).toBe("Contact (pc)");
		expect(containerName({ ...link, alias: "contact" }, names)).toBe("Contact");
		expect(containerName({ ...link, alias: undefined }, names)).toBe("Contact");
		expect(containerName({ ...link, name: "", alias: undefined }, names)).toBe("link-entity");
		const filter = { ...fetch.entity.filters[0] };
		expect(containerName({ ...filter, conjunction: "and" }, names)).toBe("All of these (and)");
		expect(containerName({ ...filter, conjunction: "or" }, names)).toBe("Any of these (or)");
	});
});

// ============ READABLE LABELS (#283) ============

const text = (label: string) => ({ UserLocalizedLabel: { Label: label } });
const option = (Value: number, label: string) => ({ Value, Label: text(label) });

/** Attribute metadata as the tree gets it, by AttributeType (choices with their OptionSet) */
const ATTRIBUTES: Record<string, [logicalName: string, meta: LabelAttribute]> = {
	State: [
		"statecode",
		{
			DisplayName: text("Status"),
			AttributeType: "State",
			OptionSet: { Options: [option(0, "Active"), option(1, "Inactive")] },
		},
	],
	Money: ["revenue", { DisplayName: text("Annual Revenue"), AttributeType: "Money" }],
	String: ["name", { DisplayName: text("Account Name"), AttributeType: "String" }],
	DateTime: ["createdon", { DisplayName: text("Created On"), AttributeType: "DateTime" }],
	Lookup: ["primarycontactid", { DisplayName: text("Primary Contact"), AttributeType: "Lookup" }],
	Uniqueidentifier: [
		"accountid",
		{ DisplayName: text("Account"), AttributeType: "Uniqueidentifier" },
	],
	MultiSelectPicklist: [
		"preferreddays",
		{
			DisplayName: text("Preferred Days"),
			AttributeType: "Virtual",
			AttributeTypeName: { Value: "MultiSelectPicklistType" },
			OptionSet: { Options: [option(1, "Monday"), option(2, "Tuesday")] },
		},
	],
	Integer: ["language", { DisplayName: text("Language"), AttributeType: "Integer" }],
};
const meta = (type: string) => ATTRIBUTES[type][1];
const GUID = "3f2b1c9a-0d4e-4f5a-8b6c-7d8e9f0a1b2c";
const condition = (overrides: Partial<ConditionNode>): ConditionNode => ({
	id: "c1",
	type: "condition",
	attribute: "statecode",
	operator: "eq",
	...overrides,
});
const en = (attribute?: LabelAttribute, extra: { valueofDisplayName?: string } = {}) => ({
	attribute,
	locale: "en-US",
	...extra,
});

describe("readableCondition (#283)", () => {
	it("reads a choice as its option label, with the logical text as caption", () => {
		expect(readableCondition(condition({ value: 0 }), en(meta("State")))).toEqual({
			label: "Status equals Active",
			caption: "statecode eq = 0",
		});
	});

	it("writes numbers in the user's locale, keeping the decimals as written", () => {
		const revenue = (value: ConditionNode["value"]) =>
			readableCondition(
				condition({ attribute: "revenue", operator: "gt", value }),
				en(meta("Money")),
			);
		expect(revenue(1000000)).toEqual({
			label: "Annual Revenue is greater than 1,000,000",
			caption: "revenue gt = 1000000",
		});
		expect(revenue("1000000.50").label).toBe("Annual Revenue is greater than 1,000,000.50");
		expect(
			readableCondition(condition({ attribute: "revenue", operator: "gt", value: 1000000 }), {
				attribute: meta("Money"),
				locale: "de-DE",
			}).label,
		).toBe("Annual Revenue is greater than 1.000.000");
	});

	it("reads between as two values, and lists joined with commas", () => {
		expect(
			readableCondition(
				condition({ attribute: "revenue", operator: "between", value: [1, 5] }),
				en(meta("Money")),
			),
		).toEqual({
			label: "Annual Revenue between 1 and 5",
			caption: "revenue between = 1, 5",
		});
		expect(
			readableCondition(condition({ operator: "in", value: [0, 1] }), en(meta("State")))
				.label,
		).toBe("Status in Active, Inactive");
	});

	it("reads an operator without a value", () => {
		expect(readableCondition(condition({ operator: "not-null" }), en(meta("State")))).toEqual({
			label: "Status contains data",
			caption: "statecode not-null",
		});
	});

	it("reads a lookup as the record's name when the query carries it (uiname)", () => {
		const fetch = parseFetchXml(`<fetch><entity name="account"><filter>
			<condition attribute="primarycontactid" operator="eq" value="{${GUID}}" uiname="Rene Valdes" uitype="contact" />
			<condition attribute="primarycontactid" operator="in">
				<value uiname="Rene Valdes" uitype="contact">{${GUID}}</value>
				<value uiname="Paul Cannon" uitype="contact">{11111111-2222-3333-4444-555555555555}</value>
			</condition>
		</filter></entity></fetch>`).fetchNode!;
		const [single, list] = fetch.entity.filters[0].conditions;
		expect(readableCondition(single, en(meta("Lookup")))).toEqual({
			label: "Primary Contact equals Rene Valdes",
			caption: `primarycontactid eq = {${GUID}}`,
		});
		expect(readableCondition(list, en(meta("Lookup"))).label).toBe(
			"Primary Contact in Rene Valdes, Paul Cannon",
		);
	});

	it("cuts a lookup's GUID to 8 characters without uiname, with the full value kept (owner decision 2)", () => {
		expect(
			readableCondition(
				condition({ attribute: "primarycontactid", value: `{${GUID}}` }),
				en(meta("Lookup")),
			),
		).toEqual({
			label: "Primary Contact equals 3f2b1c9a…",
			caption: `primarycontactid eq = {${GUID}}`,
			fullValue: `{${GUID}}`,
		});
	});

	it("reads two-option columns as their labels", () => {
		const twoOptions: LabelAttribute = {
			DisplayName: text("Do not allow Emails"),
			AttributeType: "Boolean",
			OptionSet: { TrueOption: option(1, "Do Not Allow"), FalseOption: option(0, "Allow") },
		};
		const read = (value: ConditionNode["value"]) =>
			readableCondition(condition({ attribute: "donotemail", value }), en(twoOptions)).label;
		expect(read(1)).toBe("Do not allow Emails equals Do Not Allow");
		expect(read(false)).toBe("Do not allow Emails equals Allow");
	});

	it("reads valueof as the other attribute's display name", () => {
		expect(
			readableCondition(
				condition({ attribute: "revenue", operator: "gt", valueof: "creditlimit" }),
				en(meta("Money"), { valueofDisplayName: "Credit Limit" }),
			),
		).toEqual({
			label: "Annual Revenue is greater than Credit Limit",
			caption: "revenue gt → creditlimit",
		});
	});

	it("keeps the logical text, without a caption, while metadata loads", () => {
		expect(readableCondition(condition({ value: 0 }))).toEqual({
			label: "statecode eq = 0",
		});
		// An option missing from the metadata shows its value
		expect(readableCondition(condition({ value: 7 }), en(meta("State"))).label).toBe(
			"Status equals 7",
		);
	});

	it("keeps today's text for a condition without an attribute or operator", () => {
		const noOperator = condition({ operator: "" as ConditionNode["operator"] });
		expect(readableCondition(noOperator, en(meta("State")))).toEqual({
			label: "statecode (no operator)",
		});
		expect(readableCondition(condition({ attribute: "", value: 0 }))).toEqual({
			label: "(no attribute) eq = 0",
		});
		expect(conditionLogicalText(condition({ attribute: "", operator: "" as never }))).toBe(
			"(no attribute) (no operator)",
		);
	});

	it("writes a decimal as it was read, without extra digits (#284)", () => {
		expect(formatLogicalValue(12345678901.23)).toBe("12345678901.23");
		expect(formatLogicalValue(0.1 + 0.2)).toBe("0.30000000000000004");
		expect(formatLogicalValue(2.5)).toBe("2.5");
		expect(formatLogicalValue(1e-7)).toBe("0.0000001");
	});

	it("reads like as the Operator field does: the text inside %…%, or the pattern (#284)", () => {
		const read = (operator: ConditionNode["operator"], value: string) =>
			readableCondition(
				condition({ attribute: "name", operator, value }),
				en(meta("String")),
			);
		expect(read("like", "%Contoso%")).toEqual({
			label: "Account Name contains Contoso",
			caption: "name like = %Contoso%",
		});
		expect(read("not-like", "%a%").label).toBe("Account Name does not contain a");
		expect(read("like", "Con%").label).toBe("Account Name matches pattern Con%");
		expect(read("like", "%[%]%").label).toBe("Account Name contains %");
	});

	it("labels every operator in the operator table (golden)", () => {
		// The first of these types each operator applies to, with a value of its shape
		const PREFERRED = [
			"State",
			"Money",
			"String",
			"DateTime",
			"Lookup",
			"Uniqueidentifier",
			"MultiSelectPicklist",
			"Integer",
		];
		const single: Record<string, string> = {
			State: "0",
			Money: "1000000",
			String: "Contoso",
			DateTime: "2024-01-31",
			Uniqueidentifier: GUID,
			MultiSelectPicklist: "1",
		};
		const two: Record<string, number[]> = { Money: [1000, 5000] };
		const many: Record<string, number[]> = { State: [0, 1], MultiSelectPicklist: [1, 2] };
		const GOLDEN: [string, string][] = [
			["eq", "Status equals Active"],
			["ne", "Status does not equal Active"],
			["lt", "Annual Revenue is less than 1,000,000"],
			["le", "Annual Revenue is less than or equal to 1,000,000"],
			["gt", "Annual Revenue is greater than 1,000,000"],
			["ge", "Annual Revenue is greater than or equal to 1,000,000"],
			["like", "Account Name matches pattern Contoso"],
			["not-like", "Account Name does not match pattern Contoso"],
			["begins-with", "Account Name begins with Contoso"],
			["ends-with", "Account Name ends with Contoso"],
			["not-begin-with", "Account Name does not begin with Contoso"],
			["not-end-with", "Account Name does not end with Contoso"],
			["in", "Status in Active, Inactive"],
			["not-in", "Status not in Active, Inactive"],
			["between", "Annual Revenue between 1,000 and 5,000"],
			["not-between", "Annual Revenue not between 1,000 and 5,000"],
			["null", "Status does not contain data"],
			["not-null", "Status contains data"],
			["contain-values", "Preferred Days contains values Monday, Tuesday"],
			["not-contain-values", "Preferred Days does not contain values Monday, Tuesday"],
			["yesterday", "Created On yesterday"],
			["today", "Created On today"],
			["tomorrow", "Created On tomorrow"],
			["last-week", "Created On last week"],
			["this-week", "Created On this week"],
			["next-week", "Created On next week"],
			["last-seven-days", "Created On last 7 days"],
			["last-month", "Created On last month"],
			["this-month", "Created On this month"],
			["next-month", "Created On next month"],
			["next-seven-days", "Created On next 7 days"],
			["last-year", "Created On last year"],
			["this-year", "Created On this year"],
			["next-year", "Created On next year"],
			["last-x-hours", "Created On last 3 hours"],
			["next-x-hours", "Created On next 3 hours"],
			["last-x-days", "Created On last 3 days"],
			["next-x-days", "Created On next 3 days"],
			["last-x-weeks", "Created On last 3 weeks"],
			["next-x-weeks", "Created On next 3 weeks"],
			["last-x-months", "Created On last 3 months"],
			["next-x-months", "Created On next 3 months"],
			["last-x-years", "Created On last 3 years"],
			["next-x-years", "Created On next 3 years"],
			["on", "Created On on 2024-01-31"],
			["on-or-before", "Created On on or before 2024-01-31"],
			["on-or-after", "Created On on or after 2024-01-31"],
			["olderthan-x-minutes", "Created On older than 3 minutes"],
			["olderthan-x-hours", "Created On older than 3 hours"],
			["olderthan-x-days", "Created On older than 3 days"],
			["olderthan-x-weeks", "Created On older than 3 weeks"],
			["olderthan-x-months", "Created On older than 3 months"],
			["olderthan-x-years", "Created On older than 3 years"],
			["this-fiscal-year", "Created On this fiscal year"],
			["this-fiscal-period", "Created On this fiscal period"],
			["next-fiscal-year", "Created On next fiscal year"],
			["next-fiscal-period", "Created On next fiscal period"],
			["last-fiscal-year", "Created On last fiscal year"],
			["last-fiscal-period", "Created On last fiscal period"],
			["in-fiscal-year", "Created On in fiscal year 2024"],
			["in-fiscal-period", "Created On in fiscal period 3"],
			["last-x-fiscal-years", "Created On last 3 fiscal years"],
			["last-x-fiscal-periods", "Created On last 3 fiscal periods"],
			["next-x-fiscal-years", "Created On next 3 fiscal years"],
			["next-x-fiscal-periods", "Created On next 3 fiscal periods"],
			["in-fiscal-period-and-year", "Created On in fiscal period and year 3, 2024"],
			[
				"in-or-before-fiscal-period-and-year",
				"Created On in or before fiscal period 3, 2024",
			],
			["in-or-after-fiscal-period-and-year", "Created On in or after fiscal period 3, 2024"],
			["eq-userid", "Primary Contact equals current user"],
			["ne-userid", "Primary Contact does not equal current user"],
			["eq-businessid", "Primary Contact equals current business unit"],
			["ne-businessid", "Primary Contact does not equal current business unit"],
			["eq-userteams", "Primary Contact equals current user's teams"],
			["eq-useroruserteams", "Primary Contact equals current user or user's teams"],
			[
				"eq-useroruserhierarchy",
				"Primary Contact equals current user or their reporting hierarchy",
			],
			[
				"eq-useroruserhierarchyandteams",
				"Primary Contact equals current user and their teams or their reporting hierarchy and their teams",
			],
			["eq-userlanguage", "Language equals user language"],
			["under", "Account under 3f2b1c9a…"],
			["not-under", "Account not under 3f2b1c9a…"],
			["above", "Account above 3f2b1c9a…"],
			["eq-or-under", "Account equals or under 3f2b1c9a…"],
			["eq-or-above", "Account equals or above 3f2b1c9a…"],
		];
		const labels = ALL_OPERATORS.map((op): [string, string] => {
			const type = PREFERRED.find((t) => op.applicableTypes.includes(t))!;
			const [attribute, attributeMeta] = ATTRIBUTES[type];
			const shape = operatorValueShape(op.value);
			const value = {
				none: undefined,
				integer: 3,
				year: 2024,
				fiscalPeriodYear: [3, 2024],
				two: two[type],
				multiple: many[type],
				single: single[type],
			}[shape];
			const { label } = readableCondition(
				condition({ attribute, operator: op.value, value }),
				en(attributeMeta),
			);
			return [op.value, label];
		});
		expect(labels).toEqual(GOLDEN);
		for (const [, label] of labels) expect(label).not.toMatch(/undefined|\(no /);
	});
});

describe("readableOrder (#283)", () => {
	it("reads the direction as words, with the logical name as caption", () => {
		expect(readableOrder({ attribute: "name" }, meta("String"))).toEqual({
			label: "Sort: Account Name ascending",
			caption: "name",
			logical: "order name ascending",
		});
		expect(readableOrder({ attribute: "revenue", descending: true }, meta("Money"))).toEqual({
			label: "Sort: Annual Revenue descending",
			caption: "revenue",
			logical: "order revenue descending",
		});
	});

	it("reads an aggregate alias sort by its alias", () => {
		expect(readableOrder({ alias: "total", descending: true })).toEqual({
			label: "Sort: total descending",
			logical: "order total descending",
		});
	});

	it("keeps a link-entity's entityname, and the logical name while metadata loads", () => {
		expect(
			readableOrder(
				{ attribute: "fullname", entityname: "pc" },
				{ DisplayName: text("Full Name") },
			),
		).toEqual({
			label: "Sort: pc.Full Name ascending",
			caption: "pc.fullname",
			logical: "order pc.fullname ascending",
		});
		expect(readableOrder({ attribute: "name" })).toEqual({
			label: "Sort: name ascending",
			logical: "order name ascending",
		});
	});
});

describe("readableFilter (#283)", () => {
	it("reads the conjunction as words, with 'filter' as caption", () => {
		expect(readableFilter({ conjunction: "and" })).toEqual({
			label: "All of these (and)",
			caption: "filter",
			logical: "filter (and)",
		});
		expect(readableFilter({ conjunction: "or" })).toEqual({
			label: "Any of these (or)",
			caption: "filter",
			logical: "filter (or)",
		});
	});
});

describe("readableLink (#283)", () => {
	it("reads the linked entity, its alias and the join, with linkEntityLabel as caption", () => {
		expect(readableLink(link({ alias: "pc" }), "Contact", "accountid")).toEqual({
			label: "Contact (pc) · outer join",
			caption: "pc (outer)",
			logical: "contact (pc, outer)",
		});
		expect(
			readableLink(
				link({ linkType: "inner", relationshipType: "N1" }),
				"Contact",
				"accountid",
			),
		).toEqual({
			label: "Contact · inner join",
			caption: "contact via primarycontactid (inner)",
			logical: "contact via primarycontactid (inner)",
		});
	});

	it("writes the other link types as FetchXML does", () => {
		for (const linkType of ["any", "not any", "all", "not all", "exists", "in"] as const) {
			expect(readableLink(link({ linkType }), "Contact").label).toBe(`Contact · ${linkType}`);
		}
	});

	it("keeps linkEntityLabel, without a caption, while metadata loads", () => {
		expect(readableLink(link({ alias: "pc" }), undefined)).toEqual({
			label: "pc (outer)",
			logical: "contact (pc, outer)",
		});
	});
});

describe("readableAttribute and readableEntity (#283)", () => {
	it("reads the display name, with the logical name as caption", () => {
		expect(readableAttribute({ name: "name" }, meta("String"))).toEqual({
			label: "Account Name",
			caption: "name",
			logical: "name",
		});
		expect(readableAttribute({ name: "name", alias: "n" }, meta("String"))).toEqual({
			label: "Account Name (as n)",
			caption: "name",
			logical: "name (as n)",
		});
		expect(readableEntity("account", "Account")).toEqual({
			label: "Account",
			caption: "account",
		});
	});

	it("keeps the logical name, without a caption, while metadata loads", () => {
		expect(readableAttribute({ name: "name", alias: "n" })).toEqual({
			label: "name (as n)",
		});
		expect(readableEntity("account")).toEqual({ label: "account" });
	});
});

describe("readableCondition review fixes (#283)", () => {
	it("keeps a link-entity's entityname in the label and the caption, as written", () => {
		expect(
			readableCondition(
				condition({ attribute: "createdon", operator: "today", entityname: "pc" }),
				en(meta("DateTime")),
			),
		).toEqual({ label: "pc.Created On today", caption: "pc.createdon today" });
		// #401: an entityname can be the root entity's own name; it's shown as written
		expect(
			readableCondition(condition({ value: 0, entityname: "account" }), en(meta("State"))),
		).toEqual({ label: "account.Status equals Active", caption: "account.statecode eq = 0" });
		// While metadata loads
		expect(readableCondition(condition({ value: 0, entityname: "pc" }))).toEqual({
			label: "pc.statecode eq = 0",
		});
	});

	it("keeps every digit of a Money or Decimal value", () => {
		expect(
			readableCondition(
				condition({ attribute: "revenue", operator: "gt", value: "922337203685477.5807" }),
				en(meta("Money")),
			).label,
		).toBe("Annual Revenue is greater than 922,337,203,685,477.5807");
	});

	it("doesn't group a whole number column unless its format is None (1033 is a language)", () => {
		const language = readableCondition(
			condition({ attribute: "languagecode", value: 1033 }),
			en({ DisplayName: text("Language"), AttributeType: "Integer", Format: "Language" }),
		);
		expect(language.label).toBe("Language equals 1033");
		// The tree's metadata has no Format: not grouped either
		expect(
			readableCondition(
				condition({ attribute: "numberofemployees", value: 5000 }),
				en({ DisplayName: text("Employees"), AttributeType: "Integer" }),
			).label,
		).toBe("Employees equals 5000");
		expect(
			readableCondition(
				condition({ attribute: "numberofemployees", value: 5000 }),
				en({ DisplayName: text("Employees"), AttributeType: "Integer", Format: "None" }),
			).label,
		).toBe("Employees equals 5,000");
	});

	it("cuts a hierarchy operator's record ID short, with the full value kept", () => {
		expect(
			readableCondition(
				condition({ attribute: "accountid", operator: "under", value: `{${GUID}}` }),
				en(meta("Uniqueidentifier")),
			),
		).toEqual({
			label: "Account under 3f2b1c9a…",
			caption: `accountid under = {${GUID}}`,
			fullValue: `{${GUID}}`,
		});
	});

	it("reads the deprecated neq like ne", () => {
		expect(
			readableCondition(
				condition({ operator: "neq" as ConditionNode["operator"], value: 0 }),
				en(meta("State")),
			).label,
		).toBe("Status does not equal Active");
	});
});

describe("deleteTargetOf (#24, #283)", () => {
	const fetch = parseFetchXml(`<fetch aggregate="true">
	<entity name="account">
		<attribute name="name" alias="n" groupby="true" />
		<order alias="n" />
		<filter type="or">
			<condition attribute="statecode" operator="eq" value="0" />
			<condition attribute="name" operator="like" value="a%" />
		</filter>
		<link-entity name="contact" from="contactid" to="primarycontactid" alias="pc">
			<all-attributes />
			<order attribute="fullname" />
		</link-entity>
	</entity>
</fetch>`).fetchNode!;
	const { entity } = fetch;
	const [filter] = entity.filters;
	const [contact] = entity.links;

	it("says what Delete removes, and how many items inside it", () => {
		const target = (node: TreeRowNode, descendants: number) =>
			expect(deleteTargetOf(node)).toEqual({ id: node.id, descendants });
		target(entity.attributes[0], 0);
		target(entity.orders[0], 0);
		target(filter, 2);
		target(filter.conditions[0], 0);
		target(contact, 2);
		target(contact.allAttributes!, 0);
		target(contact.orders[0], 0);
	});

	it("has nothing for the query and the root entity, which can't be deleted", () => {
		expect(deleteTargetOf(fetch)).toBeUndefined();
		expect(deleteTargetOf(entity)).toBeUndefined();
	});
});

describe("inLogicalNames (#442)", () => {
	const swapped = (text: ReadableLabel) => {
		const { label, caption, ...rest } = inLogicalNames(text);
		expect(rest).toEqual({});
		return [label, caption];
	};
	it("leads with the logical text, with the readable one as caption", () => {
		expect(swapped(readableEntity("account", "Account"))).toEqual(["account", "Account"]);
		expect(swapped(readableAttribute({ name: "name", alias: "n" }, meta("String")))).toEqual([
			"name (as n)",
			"Account Name (as n)",
		]);
		expect(swapped(readableLink(link({ alias: "pc" }), "Contact"))).toEqual([
			"contact (pc, outer)",
			"Contact (pc) · outer join",
		]);
		expect(swapped(readableLink(link({ alias: "pc" }), undefined))).toEqual([
			"contact (pc, outer)",
			"pc (outer)",
		]);
	});

	it("keeps what the caption leaves out: and / or, and a sort's direction", () => {
		expect(swapped(readableFilter({ conjunction: "or" }))).toEqual([
			"filter (or)",
			"Any of these (or)",
		]);
		expect(
			swapped(readableOrder({ attribute: "name", descending: true }, meta("String"))),
		).toEqual(["order name descending", "Sort: Account Name descending"]);
		expect(swapped(readableOrder({ alias: "total", entityname: "pc" }))).toEqual([
			"order pc.total ascending",
			"Sort: pc.total ascending",
		]);
	});

	it("shows a lookup's ID in full, so there's no shortened value to explain", () => {
		const id = "3f2b1c9a-0d4e-4f5a-8b6c-7d8e9f0a1b2c";
		const text = readableCondition(
			{ attribute: "primarycontactid", operator: "eq", value: id },
			{
				attribute: {
					DisplayName: { UserLocalizedLabel: { Label: "Primary Contact" } },
					AttributeType: "Lookup",
				},
			},
		);
		expect(text.fullValue).toBe(id);
		expect(swapped(text)).toEqual([
			`primarycontactid eq = ${id}`,
			"Primary Contact equals 3f2b1c9a…",
		]);
	});

	it("has one text while names load, and for what isn't chosen yet", () => {
		expect(swapped(readableAttribute({ name: "name" }))).toEqual(["name", undefined]);
		expect(swapped(readableAttribute({ name: "" }))).toEqual(["(no attribute)", undefined]);
		expect(swapped(readableOrder({}))).toEqual([
			"order (no attribute) ascending",
			"Sort: (no attribute) ascending",
		]);
		expect(swapped(readableLink(link({ name: "", from: "", to: "" }), undefined))).toEqual([
			"(no entity) (outer)",
			"(no entity) · outer join",
		]);
		expect(swapped(readableLink(link({ name: "", alias: "pc" }), undefined))).toEqual([
			"(no entity) (pc, outer)",
			"(no entity) (pc) · outer join",
		]);
	});

	it("names what holds a node the same way", () => {
		const names = (labels: "display" | "logical") => [
			containerName({ ...link({ alias: "pc" }) }, () => "Contact", labels),
			containerName(
				{
					id: "f",
					type: "filter",
					conjunction: "or",
					conditions: [],
					subfilters: [],
					links: [],
				},
				() => undefined,
				labels,
			),
		];
		expect(names("display")).toEqual(["Contact (pc)", "Any of these (or)"]);
		expect(names("logical")).toEqual(["contact (pc)", "filter (or)"]);
	});
});
