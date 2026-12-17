/**
 * Column formats in the tree (#239): attribute icons refined by format, whole numbers grouped when
 * their format is None, and only the reads the query needs.
 */
import { act, createElement } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { TreeView } from "./TreeView";
import { columnFormatReads } from "./useColumnFormats";
import { parseFetchXml } from "../../model/fetchxmlParser";
import { nodeEntities } from "../../model/advisories";
import type { TreeIconStyle } from "../../model/treeIcons";
import type { AttributeMetadata } from "../../api/pptbClient";
import { metadataCache } from "../../state/cache";
import {
	cleanup,
	click,
	flush,
	installHost,
	removeHost,
	render,
	toasts,
} from "../../../../shared/testing/ui";

const attribute = (
	LogicalName: string,
	label: string,
	AttributeType: string,
	extra: Partial<AttributeMetadata> = {},
): AttributeMetadata => ({
	LogicalName,
	SchemaName: LogicalName,
	DisplayName: { UserLocalizedLabel: { Label: label } },
	AttributeType,
	AttributeTypeName: { Value: `${AttributeType}Type` },
	MetadataId: LogicalName,
	...extra,
});
const byName = (...attributes: AttributeMetadata[]) =>
	new Map(attributes.map((a) => [a.LogicalName, a]));

const METADATA = new Map<string, Map<string, AttributeMetadata>>([
	[
		"account",
		byName(
			attribute("accountid", "Account", "Uniqueidentifier", { IsPrimaryId: true }),
			attribute("name", "Account Name", "String"),
			attribute("telephone1", "Main Phone", "String"),
			attribute("new_mail", "Mailbox", "String"),
			attribute("description", "Description", "Memo"),
			attribute("numberofemployees", "Employees", "Integer"),
			attribute("new_language", "Language", "Integer"),
			attribute("new_minutes", "Minutes", "Integer"),
			attribute("revenue", "Annual Revenue", "Money"),
			attribute("createdon", "Created On", "DateTime"),
			attribute("new_due", "Due", "DateTime"),
		),
	],
	[
		"contact",
		byName(
			attribute("emailaddress1", "Email", "String"),
			attribute("birthdate", "Birthday", "DateTime"),
			attribute("numberofchildren", "Children", "Integer"),
		),
	],
	["systemuser", byName(attribute("timezonecode", "Time Zone", "Integer"))],
	["territory", byName(attribute("territoryid", "Territory", "Uniqueidentifier"))],
]);

/** What Dataverse answers, per "entity/cast" */
const ANSWERS: Record<string, unknown[]> = {
	"account/String": [
		{ LogicalName: "name", MaxLength: 160, FormatName: { Value: "Text" } },
		{ LogicalName: "telephone1", MaxLength: 50, FormatName: { Value: "Phone" } },
		{ LogicalName: "new_mail", MaxLength: 100, FormatName: { Value: "Email" } },
	],
	"account/Integer": [
		{ LogicalName: "numberofemployees", Format: "None" },
		{ LogicalName: "new_language", Format: "Language" },
		{ LogicalName: "new_minutes", Format: "Duration" },
	],
	"account/DateTime": [
		{ LogicalName: "createdon", Format: "DateAndTime" },
		{ LogicalName: "new_due", Format: "DateOnly" },
	],
	"contact/String": [{ LogicalName: "emailaddress1", FormatName: { Value: "Email" } }],
	"contact/Integer": [{ LogicalName: "numberofchildren", Format: "None" }],
	"contact/DateTime": [{ LogicalName: "birthdate", Format: "DateOnly" }],
	"systemuser/Integer": [{ LogicalName: "timezonecode", Format: "TimeZone" }],
};

const parse = (xml: string) => parseFetchXml(xml).fetchNode!;
const account = (inside: string) =>
	parse(`<fetch><entity name="account">${inside}</entity></fetch>`);
const where = (attribute: string, rest: string) =>
	account(`<filter><condition attribute="${attribute}" ${rest} /></filter>`);

describe("the reads a query needs (#239)", () => {
	const reads = (fetchQuery: ReturnType<typeof parse>, metadata = METADATA) =>
		columnFormatReads(fetchQuery, metadata, nodeEntities(fetchQuery));

	it("an account query with three link-entities: only each entity's own base types", () => {
		expect(
			reads(
				account(`
					<attribute name="name" /><attribute name="telephone1" />
					<attribute name="revenue" /><attribute name="createdon" />
					<filter><condition attribute="numberofemployees" operator="ge" value="5000" /></filter>
					<link-entity name="contact" from="contactid" to="primarycontactid" alias="pc">
						<attribute name="emailaddress1" />
					</link-entity>
					<link-entity name="systemuser" from="systemuserid" to="owninguser" alias="u">
						<attribute name="timezonecode" />
					</link-entity>
					<link-entity name="territory" from="territoryid" to="territoryid" alias="t">
						<attribute name="territoryid" />
					</link-entity>`),
			),
		).toEqual([
			"account/DateTime",
			"account/Integer",
			"account/String",
			"contact/String",
			"systemuser/Integer",
		]);
	});

	it("none for types without a format, the primary key, or before the metadata loads", () => {
		expect(
			reads(account(`<attribute name="accountid" /><attribute name="description" />`)),
		).toEqual([]);
		expect(
			reads(
				account(`<attribute name="name" />`),
				new Map([
					["account", byName(attribute("name", "x", "String", { IsPrimaryId: true }))],
				]),
			),
		).toEqual([]);
		expect(reads(account(`<attribute name="name" />`), new Map())).toEqual([]);
	});

	it("a condition needs the whole numbers' read only, and only with a value to show", () => {
		expect(reads(where("numberofemployees", `operator="eq" value="5000"`))).toEqual([
			"account/Integer",
		]);
		expect(reads(where("name", `operator="eq" value="x"`))).toEqual([]);
		expect(reads(where("createdon", `operator="on" value="2026-01-01"`))).toEqual([]);
		expect(reads(where("numberofemployees", `operator="not-null"`))).toEqual([]);
		expect(reads(where("numberofemployees", `operator="eq"`))).toEqual([]);
		expect(reads(where("numberofemployees", `operator="eq" valueof="new_minutes"`))).toEqual(
			[],
		);
	});

	it("a condition's entityname names the link-entity's read", () => {
		expect(
			reads(
				account(`
					<filter><condition entityname="pc" attribute="numberofchildren" operator="eq" value="2" /></filter>
					<link-entity name="contact" from="contactid" to="primarycontactid" alias="pc" />`),
			),
		).toEqual(["contact/Integer"]);
	});

	it("counts link-entities inside filters", () => {
		expect(
			reads(
				account(`<filter><link-entity name="contact" from="parentcustomerid" to="accountid" link-type="any">
					<attribute name="birthdate" />
					<filter><condition attribute="numberofchildren" operator="gt" value="1000" /></filter>
				</link-entity></filter>`),
			),
		).toEqual(["contact/DateTime", "contact/Integer"]);
	});
});

describe("in the tree (#239)", () => {
	interface Read {
		answer: () => void;
		fail: () => void;
	}
	let sent: string[];
	let reads: Map<string, Read>;

	beforeEach(() => {
		Element.prototype.scrollIntoView = () => {};
		metadataCache.clear();
		sent = [];
		reads = new Map();
		installHost({
			dataverseAPI: {
				queryData: (query: unknown) => {
					const [, entity, cast] =
						/LogicalName='(\w+)'\)\/Attributes\/Microsoft\.Dynamics\.CRM\.(\w+)AttributeMetadata/.exec(
							String(query),
						)!;
					const key = `${entity}/${cast}`;
					sent.push(key);
					return new Promise((resolve, reject) => {
						reads.set(key, {
							answer: () => resolve({ value: ANSWERS[key] }),
							fail: () => reject(new Error("0x80040220: no privilege")),
						});
					});
				},
			},
		});
	});
	afterEach(() => {
		cleanup();
		removeHost();
		metadataCache.clear();
		vi.restoreAllMocks();
	});

	const show = async (
		fetchQuery: ReturnType<typeof parse>,
		attributeMetadata = METADATA,
		iconStyle: TreeIconStyle = "tinted",
	) => {
		const noop = () => {};
		await render(
			createElement(TreeView, {
				fetchQuery,
				attributeMetadata,
				iconStyle,
				selectedNodeId: null,
				onNodeSelect: noop,
				onAddAttribute: noop,
				onAddAllAttributes: noop,
				onAddOrder: noop,
				onAddFilter: noop,
				onAddSubfilter: noop,
				onAddCondition: noop,
				onAddLinkEntity: noop,
				onRemoveNode: noop,
				onFilterOnAttribute: () => {},
				onOrderByAttribute: () => {},
				onDuplicateNode: () => {},
				onCopyNode: () => {},
				onUpdateAttributes: noop,
			}),
		);
		for (;;) {
			const closed = document.querySelector<HTMLElement>(
				'[role="treeitem"][aria-expanded="false"] > .fui-TreeItemLayout .fui-TreeItemLayout__expandIcon',
			);
			if (!closed) break;
			await click(closed);
		}
	};
	const settle = async (key: string, how: keyof Read) => {
		const read = reads.get(key);
		if (!read) throw new Error(`${key} wasn't requested`);
		await act(async () => read[how]());
		await flush();
	};
	const rowOf = (label: string) =>
		[...document.querySelectorAll<HTMLElement>('[role="treeitem"]')].find(
			(r) =>
				r
					.querySelector(":scope > .fui-TreeItemLayout .fui-TreeItemLayout__main")
					?.textContent?.trim() === label,
		);
	const iconOf = (label: string) =>
		rowOf(label)?.querySelector(":scope > .fui-TreeItemLayout [data-icon]");
	const icon = (label: string) => iconOf(label)?.getAttribute("data-icon");

	it("shows the base icon first, then each format's as its read returns", async () => {
		await show(
			account(`
				<attribute name="name" /><attribute name="telephone1" /><attribute name="createdon" />
				<attribute name="new_due" /><attribute name="new_minutes" />
				<link-entity name="contact" from="contactid" to="primarycontactid" alias="pc">
					<attribute name="emailaddress1" />
				</link-entity>`),
		);
		const LABELS = ["Account Name", "Main Phone", "Created On", "Due", "Minutes", "Email"];
		expect(LABELS.map(icon)).toEqual([
			"TextT",
			"TextT",
			"CalendarClock",
			"CalendarClock",
			"NumberSymbol",
			"TextT",
		]);
		await settle("account/String", "answer");
		// The others are still on their way
		expect(LABELS.map(icon)).toEqual([
			"TextT",
			"Call",
			"CalendarClock",
			"CalendarClock",
			"NumberSymbol",
			"TextT",
		]);
		for (const key of ["account/DateTime", "account/Integer", "contact/String"])
			await settle(key, "answer");
		expect(LABELS.map(icon)).toEqual([
			"TextT",
			"Call",
			"CalendarClock",
			"CalendarLtr",
			"Timer",
			"Mail",
		]);
		expect([...sent].sort()).toEqual([
			"account/DateTime",
			"account/Integer",
			"account/String",
			"contact/String",
		]);
	});

	// [attribute, label, its cast, the base icon and the refined one; whether each is multicolor in
	// the Color style]. Multicolor icons sit in a span, the others are the svg itself.
	const LAYOUTS = [
		["telephone1", "Main Phone", "account/String", ["TextT", false], ["Call", false]],
		["new_mail", "Mailbox", "account/String", ["TextT", false], ["Mail", true]],
		["new_due", "Due", "account/DateTime", ["CalendarClock", true], ["CalendarLtr", true]],
		["new_minutes", "Minutes", "account/Integer", ["NumberSymbol", false], ["Timer", false]],
	] as const;
	it.each(
		(["tinted", "color"] as const).flatMap((style) =>
			LAYOUTS.map((layout) => [style, ...layout] as const),
		),
	)(
		"in the %s style, %s keeps its icon's size and place",
		async (style, name, label, key, ...icons) => {
			await show(account(`<attribute name="${name}" />`), METADATA, style);
			const look = () => {
				const el = iconOf(label)!;
				const svgs = el.tagName === "SPAN" ? [...el.querySelectorAll("svg")] : [el];
				const shown = svgs.filter((svg) => getComputedStyle(svg).display !== "none");
				return {
					slot: el.parentElement!.className,
					icons: el.parentElement!.childElementCount,
					shown: shown.map((svg) =>
						["width", "height", "viewBox"].map((a) => svg.getAttribute(a)),
					),
					hidden: el.getAttribute("aria-hidden"),
				};
			};
			const drawn = () => [icon(label), iconOf(label)!.tagName === "SPAN"];
			const expected = icons.map(([i, multicolor]) => [i, style === "color" && multicolor]);
			const before = look();
			expect(drawn()).toEqual(expected[0]);
			await settle(key, "answer");
			expect(drawn()).toEqual(expected[1]);
			expect(look()).toEqual(before);
			expect(before.shown).toEqual([["20", "20", "0 0 20 20"]]);
		},
	);

	it("keeps the base icons when a read fails, without a toast, and still refines the others", async () => {
		const error = vi.spyOn(console, "error");
		await show(account(`<attribute name="telephone1" /><attribute name="new_due" />`));
		await settle("account/String", "fail");
		await settle("account/DateTime", "answer");
		expect(icon("Main Phone")).toBe("TextT");
		expect(icon("Due")).toBe("CalendarLtr");
		expect(toasts()).toEqual([]);
		expect(error).not.toHaveBeenCalled();
	});

	it("groups a whole number whose format is None, and leaves a language plain", async () => {
		await show(
			account(`<filter>
				<condition attribute="numberofemployees" operator="eq" value="5000" />
				<condition attribute="new_language" operator="eq" value="1033" />
				<condition attribute="new_minutes" operator="gt" value="1440" />
			</filter>`),
		);
		// Unknown yet: as written
		expect(rowOf("Employees equals 5000")).toBeTruthy();
		expect(sent).toEqual(["account/Integer"]);
		await settle("account/Integer", "answer");
		const grouped = new Intl.NumberFormat().format(5000);
		expect(rowOf(`Employees equals ${grouped}`)).toBeTruthy();
		expect(rowOf("Language equals 1033")).toBeTruthy();
		expect(rowOf("Minutes is greater than 1440")).toBeTruthy();
	});

	it("doesn't ask again when the tree renders again, before or after the answer", async () => {
		const query = `<attribute name="name" />`;
		const copy = () => new Map([...METADATA].map(([k, v]) => [k, new Map(v)]));
		await show(account(query));
		await show(account(query), copy());
		expect(sent).toEqual(["account/String"]);
		await settle("account/String", "answer");
		await show(account(query), copy());
		// Another text attribute is in the same read; a date needs its own
		await show(account(`${query}<attribute name="telephone1" />`));
		expect(icon("Main Phone")).toBe("Call");
		expect(sent).toEqual(["account/String"]);
		await show(account(`${query}<attribute name="new_due" />`));
		expect(sent).toEqual(["account/String", "account/DateTime"]);
	});

	it("past the cache's 5 minutes, an edit asks only for what it adds", async () => {
		const base = `<attribute name="telephone1" /><filter><condition attribute="numberofemployees" operator="eq" value="5000" /></filter>`;
		const grouped = `Employees equals ${new Intl.NumberFormat().format(5000)}`;
		const inSync = () => {
			expect(icon("Main Phone")).toBe("Call");
			expect(rowOf(grouped)).toBeTruthy();
		};
		await show(account(base));
		await settle("account/String", "answer");
		await settle("account/Integer", "answer");
		inSync();
		expect(sent.splice(0)).toEqual(["account/Integer", "account/String"]);

		const now = Date.now();
		vi.spyOn(Date, "now").mockImplementation(() => now + 6 * 60 * 1000);
		expect(metadataCache.getColumnDetails("account", "String")).toBeUndefined();
		// A date: only its read
		await show(account(`<attribute name="new_due" />${base}`));
		inSync();
		expect(sent.splice(0)).toEqual(["account/DateTime"]);
		await settle("account/DateTime", "fail");
		inSync();
		expect(icon("Due")).toBe("CalendarClock");
		// The failed one is asked again on the next change, with what that adds
		const contact = `<link-entity name="contact" from="contactid" to="primarycontactid"><attribute name="emailaddress1" /></link-entity>`;
		await show(account(`<attribute name="new_due" />${base}${contact}`));
		expect(sent.splice(0)).toEqual(["account/DateTime", "contact/String"]);
		await settle("account/DateTime", "answer");
		await settle("contact/String", "answer");
		expect(icon("Due")).toBe("CalendarLtr");
		// Removing attributes asks for nothing, and so does bringing one back
		await show(account(base));
		inSync();
		await show(account(`<attribute name="new_due" />${base}`));
		expect(icon("Due")).toBe("CalendarLtr");
		expect(sent).toEqual([]);
	});

	it("doesn't ask again for a failed read when only the tree renders again", async () => {
		await show(account(`<attribute name="name" />`));
		await settle("account/String", "fail");
		await show(account(`<attribute name="name" /><attribute name="revenue" />`));
		expect(sent).toEqual(["account/String"]);
	});

	it("does nothing once the tree is gone", async () => {
		const error = vi.spyOn(console, "error");
		await show(account(`<attribute name="name" />`));
		cleanup();
		await settle("account/String", "answer");
		expect(error).not.toHaveBeenCalled();
	});
});
