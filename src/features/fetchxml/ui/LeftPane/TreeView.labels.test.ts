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
	installHost,
	removeHost,
	render,
	stubOverflowWidths,
} from "../../../../shared/testing/ui";
import { builderReducer, initialState } from "../../state/builderReducer";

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
				attribute("parentaccountid", "Parent Account", "Lookup"),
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

const show = async (
	fetchQuery: FetchNode,
	attributeMetadata = METADATA,
	labels: "display" | "logical" = "display",
) => {
	await render(
		createElement(TreeView, {
			fetchQuery,
			attributeMetadata,
			labels,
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
			onFilterOnAttribute: () => {},
			onOrderByAttribute: () => {},
			onDuplicateNode: () => {},
			onCopyNode: () => {},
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

describe("names after the metadata is 5 minutes old (#449)", () => {
	it("the entity rows keep their display names when the tree renders again", async () => {
		const now = vi.spyOn(Date, "now");
		const start = performance.timeOrigin + performance.now();
		now.mockReturnValue(start);
		metadataCache.clear();
		metadataCache.setAllEntityMetadata([
			entity("account", "Account", "accountid"),
			entity("contact", "Contact", "contactid"),
		]);
		now.mockReturnValue(start + 6 * 60 * 1000);
		await show(parse(QUERY));
		expect(row("Account")).toBeTruthy();
		expect(row("Contact (pc) · outer join")).toBeTruthy();
	});

	it("rows drawn before the entity list loaded get their names when it arrives", async () => {
		metadataCache.clear();
		await show(parse(QUERY));
		expect(row("account")).toBeTruthy();
		expect(row("pc (outer)")).toBeTruthy();
		await act(async () =>
			metadataCache.setAllEntityMetadata([
				entity("account", "Account", "accountid"),
				entity("contact", "Contact", "contactid"),
			]),
		);
		expect(row("Account")).toBeTruthy();
		expect(row("Contact (pc) · outer join")).toBeTruthy();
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
		// Showing the commands sets the slot's state: React doesn't warn about it as a DOM prop (#439)
		const errors = vi.spyOn(console, "error");
		await show(parse(ERROR_QUERY));
		const item = row("Account Name")!;
		item.dispatchEvent(new MouseEvent("mouseover", { bubbles: true }));
		item.focus();
		await flush();
		expect(item.querySelector(":scope > .fui-TreeItemLayout .actions")).not.toBeNull();
		expect(status(item)?.getAttribute("aria-label")).toMatch(/^Error: /);
		const warnings = errors.mock.calls.map((call) => call.map(String).join(" "));
		expect(warnings.filter((w) => /visible|onVisibilityChange/.test(w))).toEqual([]);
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
		// Two trees of about 500 rows: over 5 s on a busy machine
	}, 30000);
});

describe("Tree labels: logical names (#442)", () => {
	it("each row leads with its logical text; the readable one is its caption and description", async () => {
		treeWidth = 1280;
		await show(parse(QUERY), METADATA, "logical");
		const GUID = "{3f2b1c9a-0d4e-4f5a-8b6c-7d8e9f0a1b2c}";
		const expected = [
			["fetch", "Fetch query"],
			["account", "Account"],
			["name", "Account Name"],
			["order name ascending", "Sort: Account Name ascending"],
			["filter (and)", "All of these (and)"],
			// The choice's label isn't loaded for it
			["statecode eq = 0", "Status equals 0"],
			["revenue gt = 1000000", "Annual Revenue is greater than 1,000,000"],
			[`primarycontactid eq = ${GUID}`, "Primary Contact equals 3f2b1c9a…"],
			["contact (pc, outer)", "Contact (pc) · outer join"],
			["emailaddress1", "Email"],
		];
		expect(rows().map((r) => [label(r), r.getAttribute("aria-description")])).toEqual(expected);
		expect(rows().map((r) => caption(r))).toEqual(expected.map(([, readable]) => readable));
		cleanup();
		// Too narrow for captions: the logical text stays
		treeWidth = 300;
		await show(parse(QUERY), METADATA, "logical");
		expect(rows().map((r) => [label(r), caption(r)])).toEqual(
			expected.map(([logical]) => [logical, undefined]),
		);
	});

	it("switches a tree that's showing, both ways, whatever was loaded before", async () => {
		treeWidth = 1280;
		const condition = () => {
			const r = rows()[5];
			return [label(r), r.getAttribute("aria-description")];
		};
		await show(parse(QUERY));
		expect(condition()).toEqual(["Status equals Active", "statecode eq = 0"]);
		await show(parse(QUERY), METADATA, "logical");
		// Not "Active", though its label was loaded for the display names: the same as on a fresh start
		expect(condition()).toEqual(["statecode eq = 0", "Status equals 0"]);
		await show(parse(QUERY));
		expect(condition()).toEqual(["Status equals Active", "statecode eq = 0"]);
	});

	it("names a container in its menu as its row does", async () => {
		await show(parse(QUERY), METADATA, "logical");
		await act(async () => {
			row("account")!
				.querySelector(".fui-TreeItemLayout")!
				.dispatchEvent(
					new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 5 }),
				);
		});
		await flush();
		expect(document.querySelector('[role="menu"]')?.textContent ?? "").toContain(
			"Add to account",
		);
	});

	it("loads no choices for it", async () => {
		const asked: string[] = [];
		installHost({
			dataverseAPI: {
				queryData: async (query: unknown) => {
					asked.push(String(query));
					return { value: [] };
				},
			},
		});
		metadataCache.clear();
		const choices = () => asked.filter((q) => /OptionSet/.test(q));
		await show(parse(QUERY), METADATA, "logical");
		expect(choices()).toEqual([]);
		cleanup();
		await show(parse(QUERY));
		expect(choices()).toHaveLength(1);
		removeHost();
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

/** The style declarations (outside media queries) that apply to the element, in sheet order */
function declared(element: Element): Record<string, string> {
	const out: Record<string, string> = {};
	for (const sheet of [...document.styleSheets])
		for (const rule of [...sheet.cssRules]) {
			if (!(rule instanceof CSSStyleRule)) continue;
			let matches = false;
			try {
				matches = element.matches(rule.selectorText);
			} catch {
				continue;
			}
			if (matches)
				for (const name of [...rule.style]) out[name] = rule.style.getPropertyValue(name);
		}
	return out;
}

describe("rows on one line (#283, owner decision B)", () => {
	it("keeps the label on one line, cut with an ellipsis, taking the room left", async () => {
		await show(parse(QUERY));
		const text = declared(main(row("Status equals Active")!));
		expect(text["white-space"]).toBe("nowrap");
		expect(text["text-overflow"]).toBe("ellipsis");
		expect(text.overflow).toBe("hidden");
		expect(text["min-width"]).toBe("0px");
		expect(text["flex-grow"]).toBe("1");
	});

	it("never squeezes the badges or the status icon, and puts the icon after them", async () => {
		await show(
			parse(
				`<fetch><entity name="account"><attribute name="name" rowaggregate="CountChildren" /></entity></fetch>`,
			),
		);
		const layout = row("Account Name")!.querySelector(":scope > .fui-TreeItemLayout")!;
		const aside = layout.querySelector(":scope > .fui-TreeItemLayout__aside")!;
		const icon = layout.querySelector(":scope > .fui-TreeItemLayout__iconAfter")!;
		expect(aside.textContent).toBe("Child count");
		expect(declared(aside)["flex-shrink"]).toBe("0");
		// After the badges, or the commands that replace them, so it doesn't move when they show
		expect(declared(icon).order).toBe("1");
		expect(declared(icon)["flex-shrink"]).toBe("0");
		expect(declared(icon)["margin-left"]).not.toBe("auto");
	});
});

describe("conditions on a link-entity's attribute (#283)", () => {
	it("keep the entityname in the label and the caption", async () => {
		treeWidth = 1280;
		await show(
			parse(
				`<fetch><entity name="account"><filter><condition entityname="pc" attribute="emailaddress1" operator="not-null" /></filter><link-entity name="contact" from="contactid" to="primarycontactid" alias="pc" /></entity></fetch>`,
			),
		);
		const email = row("pc.Email contains data")!;
		expect(email.getAttribute("aria-description")).toBe("pc.emailaddress1 not-null");
		expect(caption(email)).toBe("pc.emailaddress1 not-null");
	});
});

describe("a saved view's record name after an edit (#283, owner decision A)", () => {
	const GUID = "{3f2b1c9a-0d4e-4f5a-8b6c-7d8e9f0a1b2c}";
	const NAMED = `<fetch><entity name="account"><filter><condition attribute="primarycontactid" operator="eq" value="${GUID}" uiname="Rene Valdes" uitype="contact" /></filter></entity></fetch>`;
	const edit = (updates: Record<string, unknown>) => {
		const loaded = builderReducer(initialState, {
			type: "LOAD_FETCHXML",
			fetchNode: parse(NAMED),
		});
		const id = loaded.fetchQuery!.entity.filters[0].conditions[0].id;
		return builderReducer(loaded, { type: "UPDATE_NODE", nodeId: id, updates }).fetchQuery!;
	};

	it("shows the new value's short ID, not the old name, after a value edit", async () => {
		await show(parse(NAMED));
		expect(row("Primary Contact equals Rene Valdes")).toBeTruthy();
		await show(edit({ value: "{11111111-2222-3333-4444-555555555555}" }));
		expect(row("Primary Contact equals 11111111…")).toBeTruthy();
		expect(document.body.textContent).not.toContain("Rene Valdes");
	});

	it("doesn't name the record under another attribute", async () => {
		await show(edit({ attribute: "parentaccountid" }));
		expect(row("Parent Account equals 3f2b1c9a…")).toBeTruthy();
		expect(document.body.textContent).not.toContain("Rene Valdes");
	});
});

describe("choice labels: the requests (#283)", () => {
	const STATUS = `<fetch><entity name="account"><attribute name="name" /><filter><condition attribute="statecode" operator="eq" value="0" /></filter></entity></fetch>`;
	let queries: string[];
	let answer: (value: unknown) => void;
	let fail: (error: unknown) => void;

	beforeEach(() => {
		// No choices cached: they come from Dataverse
		metadataCache.clear();
		metadataCache.setAllEntityMetadata([entity("account", "Account", "accountid")]);
		queries = [];
		installHost({
			dataverseAPI: {
				queryData: (query: unknown) => {
					// The attribute rows' column formats (#239) aren't choices
					if (String(query).includes("StringAttributeMetadata"))
						return Promise.resolve({ value: [] });
					queries.push(String(query));
					return new Promise((resolve, reject) => {
						answer = resolve;
						fail = reject;
					});
				},
			},
		});
	});
	afterEach(() => removeHost());

	const STATE_OPTIONS = {
		LogicalName: "statecode",
		AttributeType: "State",
		OptionSet: {
			Options: [
				{ Value: 0, Label: text("Active") },
				{ Value: 1, Label: text("Inactive") },
			],
		},
	};
	/** A copy of the metadata: new metadata (another connection) reads the choices again */
	const copy = () => new Map([...METADATA].map(([k, v]) => [k, new Map(v)]));

	it("asks once per attribute, with the type already known, however often the tree renders", async () => {
		await show(parse(STATUS));
		await show(parse(STATUS), copy());
		await show(parse(STATUS), copy());
		expect(queries).toHaveLength(1);
		// The typed request only: no request to read the type first
		expect(queries[0]).toContain(
			"Attributes(LogicalName='statecode')/Microsoft.Dynamics.CRM.StateAttributeMetadata",
		);
		expect(row("Status equals 0")).toBeTruthy();
		await act(async () => answer(STATE_OPTIONS));
		await flush();
		expect(row("Status equals Active")).toBeTruthy();
		// Answered: later renders use the cache
		await show(parse(STATUS), copy());
		expect(queries).toHaveLength(1);
	});

	it("shows the value as written when the choices can't be loaded", async () => {
		await show(parse(STATUS));
		await act(async () => fail(new Error("0x80040220: no privilege")));
		await flush();
		expect(row("Status equals 0")).toBeTruthy();
	});

	it("does nothing once the tree is gone", async () => {
		const error = vi.spyOn(console, "error");
		await show(parse(STATUS));
		cleanup();
		await act(async () => answer(STATE_OPTIONS));
		await flush();
		expect(error).not.toHaveBeenCalled();
	});

	it("asks nothing for a condition without a value to name", async () => {
		await show(
			parse(
				`<fetch><entity name="account"><filter><condition attribute="statecode" operator="not-null" /><condition attribute="statecode" operator="eq" /><condition attribute="statecode" operator="eq" valueof="statuscode" /></filter></entity></fetch>`,
			),
		);
		expect(queries).toEqual([]);
	});

	it("keeps a label when its condition goes and comes back (Undo), before any answer", async () => {
		await show(parse(STATUS));
		await act(async () => answer(STATE_OPTIONS));
		await flush();
		await show(
			parse(`<fetch><entity name="account"><attribute name="name" /></entity></fetch>`),
		);
		metadataCache.clear();
		await show(parse(STATUS));
		// The label is there at once, from what the tree already knew
		expect(row("Status equals Active")).toBeTruthy();
	});
});
