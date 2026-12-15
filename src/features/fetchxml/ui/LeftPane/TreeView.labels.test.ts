/**
 * The tree's readable labels and status icons (#283): rows read as words with the logical form as
 * a caption from 340 px, the caption is read once (as the row's description), and rule errors and
 * warnings are shaped icons whose message is in the accessible name.
 */
import { act, createElement } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { TreeView } from "./TreeView";
import { parseFetchXml } from "../../model/fetchxmlParser";
import type { FetchNode } from "../../model/nodes";
import type { AttributeMetadata, EntityMetadata } from "../../api/pptbClient";
import { metadataCache } from "../../state/cache";
import {
	cleanup,
	click,
	describedBy,
	flush,
	render,
	stubOverflowWidths,
} from "../../../../shared/testing/ui";

const text = (label: string) => ({ UserLocalizedLabel: { Label: label } });
const attribute = (
	LogicalName: string,
	label: string,
	AttributeType: string,
	extra: Partial<AttributeMetadata> = {},
): AttributeMetadata => ({
	LogicalName,
	SchemaName: LogicalName,
	DisplayName: text(label),
	AttributeType,
	MetadataId: LogicalName,
	...extra,
});
const entity = (LogicalName: string, label: string, PrimaryIdAttribute: string) =>
	({
		LogicalName,
		SchemaName: LogicalName,
		DisplayName: text(label),
		EntitySetName: `${LogicalName}s`,
		PrimaryIdAttribute,
		PrimaryNameAttribute: "name",
		MetadataId: LogicalName,
		ObjectTypeCode: 1,
	}) as EntityMetadata;

const METADATA = new Map<string, Map<string, AttributeMetadata>>([
	[
		"account",
		new Map(
			[
				attribute("name", "Account Name", "String"),
				attribute("revenue", "Annual Revenue", "Money"),
				attribute("statecode", "Status", "State"),
				attribute("primarycontactid", "Primary Contact", "Lookup"),
			].map((a) => [a.LogicalName, a]),
		),
	],
	["contact", new Map([["emailaddress1", attribute("emailaddress1", "Email", "String")]])],
]);

const QUERY = `<fetch count="50"><entity name="account">
	<attribute name="name" />
	<order attribute="name" />
	<filter type="and">
		<condition attribute="statecode" operator="eq" value="0" />
		<condition attribute="revenue" operator="gt" value="1000000" />
		<condition attribute="primarycontactid" operator="eq" value="{3f2b1c9a-0d4e-4f5a-8b6c-7d8e9f0a1b2c}" />
	</filter>
	<link-entity name="contact" from="contactid" to="primarycontactid" alias="pc" link-type="outer">
		<attribute name="emailaddress1" />
	</link-entity>
</entity></fetch>`;

const parse = (xml: string) => parseFetchXml(xml).fetchNode!;

/** The tree's width as the browser would measure it (jsdom measures everything as 0) */
let treeWidth = 0;

beforeEach(() => {
	(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
	Element.prototype.scrollIntoView = () => {};
	treeWidth = 0;
	const own = HTMLElement.prototype.getBoundingClientRect;
	vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (
		this: HTMLElement,
	) {
		const rect = own.call(this);
		// The tree's container: the element around the role="tree"
		if (!this.querySelector(':scope > [role="tree"]')) return rect;
		return {
			x: rect.x,
			y: rect.y,
			top: rect.top,
			left: rect.left,
			bottom: rect.bottom,
			right: rect.left + treeWidth,
			width: treeWidth,
			height: rect.height,
			toJSON: () => ({}),
		} as DOMRect;
	});
	metadataCache.clear();
	metadataCache.setAllEntityMetadata([
		entity("account", "Account", "accountid"),
		entity("contact", "Contact", "contactid"),
	]);
	// The choices of statecode, as the value picker's loader caches them
	metadataCache.setEntityAttributes("account_statecode_optionset", [
		attribute("statecode", "Status", "State", {
			OptionSet: {
				Options: [
					{ Value: 0, Label: text("Active") },
					{ Value: 1, Label: text("Inactive") },
				],
			},
		}),
	]);
});

afterEach(() => {
	cleanup();
	metadataCache.clear();
	vi.restoreAllMocks();
});

const show = async (fetchQuery: FetchNode, attributeMetadata = METADATA) => {
	await render(
		createElement(TreeView, {
			fetchQuery,
			attributeMetadata,
			selectedNodeId: null,
			onNodeSelect: () => {},
			onAddAttribute: () => {},
			onAddAllAttributes: () => {},
			onAddOrder: () => {},
			onAddFilter: () => {},
			onAddSubfilter: () => {},
			onAddCondition: () => {},
			onAddLinkEntity: () => {},
			onRemoveNode: () => {},
			onUpdateAttributes: () => {},
		}),
	);
	await flush();
	// Open every branch (the filter and the link-entity start closed)
	for (;;) {
		const closed = document.querySelector<HTMLElement>(
			'[role="treeitem"][aria-expanded="false"] > .fui-TreeItemLayout .fui-TreeItemLayout__expandIcon',
		);
		if (!closed) break;
		await click(closed);
	}
	// No row keeps focus, so each shows its badges rather than its commands
	await act(async () => (document.activeElement as HTMLElement | null)?.blur());
	await flush();
};

const rows = () => [...document.querySelectorAll<HTMLElement>('[role="treeitem"]')];
const main = (row: Element) =>
	row.querySelector<HTMLElement>(":scope > .fui-TreeItemLayout .fui-TreeItemLayout__main")!;
/** The row's label: its main text without the caption */
const label = (row: Element) => {
	const copy = main(row).cloneNode(true) as HTMLElement;
	copy.querySelectorAll('[aria-hidden="true"]').forEach((el) => el.remove());
	return copy.textContent?.trim();
};
const caption = (row: Element) =>
	main(row).querySelector('[aria-hidden="true"]')?.textContent ?? undefined;
const row = (text: string) => rows().find((r) => label(r) === text);
/** The row's status icon */
const status = (row: Element | undefined) =>
	row?.querySelector<HTMLElement>(':scope > .fui-TreeItemLayout [role="img"]') ?? null;

describe("readable tree labels (#283)", () => {
	it("reads each row as words, with the logical form as its description", async () => {
		treeWidth = 1280;
		await show(parse(QUERY));
		const readable = rows().map((r) => [label(r), r.getAttribute("aria-description")]);
		expect(readable).toEqual([
			["Fetch query", null],
			["Account", "account"],
			["Account Name", "name"],
			["Sort: Account Name ascending", "name"],
			["All of these (and)", "filter"],
			["Status equals Active", "statecode eq = 0"],
			["Annual Revenue is greater than 1,000,000", "revenue gt = 1000000"],
			[
				"Primary Contact equals 3f2b1c9a…",
				"primarycontactid eq = {3f2b1c9a-0d4e-4f5a-8b6c-7d8e9f0a1b2c}",
			],
			["Contact (pc) · outer join", "pc (outer)"],
			["Email", "emailaddress1"],
		]);
	});

	it("shows the caption from 340 px, hidden from screen readers (they hear the description)", async () => {
		treeWidth = 340;
		await show(parse(QUERY));
		const sort = row("Sort: Account Name ascending")!;
		expect(caption(sort)).toBe("name");
		expect(main(sort).querySelector('[aria-hidden="true"]')?.getAttribute("aria-hidden")).toBe(
			"true",
		);
		expect(sort.getAttribute("aria-description")).toBe("name");
	});

	it("shows no caption under 340 px, and keeps the description", async () => {
		treeWidth = 339;
		await show(parse(QUERY));
		const sort = row("Sort: Account Name ascending")!;
		expect(caption(sort)).toBeUndefined();
		expect(sort.getAttribute("aria-description")).toBe("name");
		expect(caption(row("Account")!)).toBeUndefined();
	});

	it("shows and hides the captions as the tree is resized", async () => {
		const widths = stubOverflowWidths({ container: 0 });
		treeWidth = 339;
		await show(parse(QUERY));
		expect(caption(row("Account")!)).toBeUndefined();
		treeWidth = 400;
		await widths.resize({});
		expect(caption(row("Account")!)).toBe("account");
		treeWidth = 300;
		await widths.resize({});
		expect(caption(row("Account")!)).toBeUndefined();
	});

	it("keeps the logical names, without captions, while metadata loads", async () => {
		treeWidth = 1280;
		metadataCache.clear();
		await show(parse(QUERY), new Map());
		const readable = rows().map((r) => [label(r), caption(r)]);
		expect(readable).toEqual([
			["Fetch query", undefined],
			["account", undefined],
			["name", undefined],
			["Sort: name ascending", undefined],
			["All of these (and)", "filter"],
			["statecode eq = 0", undefined],
			["revenue gt = 1000000", undefined],
			["primarycontactid eq = {3f2b1c9a-0d4e-4f5a-8b6c-7d8e9f0a1b2c}", undefined],
			["pc (outer)", undefined],
			["emailaddress1", undefined],
		]);
	});

	it("keeps the badges", async () => {
		await show(
			parse(
				`<fetch aggregate="true"><entity name="account"><attribute name="name" groupby="true" alias="n" /><attribute name="revenue" aggregate="sum" alias="total" /><order alias="total" descending="true" /><filter type="or" hint="union"><condition attribute="name" operator="not-null" /></filter></entity></fetch>`,
			),
		);
		const badges = (r: Element | undefined) =>
			[...(r?.querySelectorAll(":scope > .fui-TreeItemLayout .fui-Badge") ?? [])].map(
				(b) => b.textContent,
			);
		expect(badges(row("Fetch query"))).toEqual(["Aggregate"]);
		expect(badges(row("Account Name (as n)"))).toEqual(["Group by"]);
		expect(badges(row("Annual Revenue (as total)"))).toEqual(["Sum"]);
		expect(badges(row("Any of these (or)"))).toEqual(["Union"]);
		expect(row("Sort: total descending")).toBeTruthy();
	});
});

describe("status icons (#283)", () => {
	// rowaggregate without an alias: Dataverse fails, a rule error on the attribute
	const ERROR_QUERY = `<fetch><entity name="account"><attribute name="name" rowaggregate="CountChildren" /></entity></fetch>`;

	it("shows an error as a circle whose message is in its name and tooltip, not a title", async () => {
		await show(parse(ERROR_QUERY));
		const icon = status(row("Account Name"));
		expect(icon).not.toBeNull();
		expect(icon!.getAttribute("aria-label")).toMatch(
			/^Error: Count child records \(rowaggregate\) on 'name' needs an alias/,
		);
		expect(describedBy(icon)).toContain("needs an alias");
		expect(icon!.querySelector("svg")).not.toBeNull();
		// Not the old "Error" badge with a title-only message
		const badges = [...document.querySelectorAll(".fui-Badge")].map((b) => b.textContent);
		expect(badges).toEqual(["Child count"]);
		expect(document.querySelector('[role="tree"] [title*="alias"]')).toBeNull();
		// The other rows have none
		expect(rows().filter((r) => status(r))).toHaveLength(1);
	});

	it("keeps the icon while the row's commands show, so focus still hears the message", async () => {
		await show(parse(ERROR_QUERY));
		const item = row("Account Name")!;
		item.dispatchEvent(new MouseEvent("mouseover", { bubbles: true }));
		item.focus();
		await flush();
		expect(item.querySelector(":scope > .fui-TreeItemLayout .actions")).not.toBeNull();
		expect(status(item)?.getAttribute("aria-label")).toMatch(/^Error: /);
	});

	it("shows a warning as a triangle, and the worst icon with every message when several apply", async () => {
		// A URL over the Web API limit is a warning; more than 500 conditions is an error. Both are on
		// the query node.
		const conditions = (n: number) =>
			Array.from(
				{ length: n },
				(_, i) =>
					`<condition attribute="name" operator="eq" value="a long enough value to make the URL long ${i}" />`,
			).join("");
		await show(
			parse(
				`<fetch><entity name="account"><filter>${conditions(400)}</filter></entity></fetch>`,
			),
		);
		const warning = status(row("Fetch query"));
		expect(warning?.getAttribute("aria-label")).toMatch(/^Warning: The URL-encoded FetchXML/);
		const warningShape = warning?.querySelector("svg")?.innerHTML;

		cleanup();
		await show(
			parse(
				`<fetch><entity name="account"><filter>${conditions(501)}</filter></entity></fetch>`,
			),
		);
		const both = status(row("Fetch query"));
		const name = both?.getAttribute("aria-label") ?? "";
		expect(name).toMatch(/^Error: A query can have at most 500 conditions/);
		expect(name).toContain(" Warning: The URL-encoded FetchXML");
		// The error's circle, not the warning's triangle
		expect(both?.querySelector("svg")?.innerHTML).not.toBe(warningShape);
		expect(describedBy(both)).toContain("at most 500 conditions");
	});
});

describe("a lookup's GUID cut short (#283, owner decision 2)", () => {
	it("gives the full value in a tooltip on the label", async () => {
		await show(parse(QUERY));
		const lookup = row("Primary Contact equals 3f2b1c9a…")!;
		const span = main(lookup).querySelector("span")!;
		expect(span.textContent).toBe("Primary Contact equals 3f2b1c9a…");
		// Pointing at it: Fluent's Tooltip opens after its 250 ms delay
		await act(async () => {
			span.dispatchEvent(new MouseEvent("pointerover", { bubbles: true }));
			await new Promise((resolve) => setTimeout(resolve, 400));
		});
		await flush();
		expect(document.querySelector('[role="tooltip"]')?.textContent).toBe(
			"{3f2b1c9a-0d4e-4f5a-8b6c-7d8e9f0a1b2c}",
		);
		// Screen readers get it in the row's description; the tooltip isn't announced twice
		expect(span.hasAttribute("aria-describedby")).toBe(false);
		expect(lookup.getAttribute("aria-description")).toContain(
			"{3f2b1c9a-0d4e-4f5a-8b6c-7d8e9f0a1b2c}",
		);
	});
});
