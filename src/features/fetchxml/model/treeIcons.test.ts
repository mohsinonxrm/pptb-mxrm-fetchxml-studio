import { describe, expect, it } from "vitest";
import type { AttributeMetadata } from "../api/pptbClient";
import {
	ATTRIBUTE_TYPE_ICONS,
	NODE_ICONS,
	UNKNOWN_ATTRIBUTE_ICON,
	attributeIcon,
	attributeTypeName,
	columnFormatText,
	normalizeColumnFormat,
	normalizeTreeIconStyle,
	sourceTypeBadge,
} from "./treeIcons";

const attr = (
	typeName: string | undefined,
	extra: Partial<AttributeMetadata> = {},
): AttributeMetadata =>
	({
		LogicalName: "x",
		SchemaName: "X",
		MetadataId: "00000000-0000-0000-0000-000000000000",
		AttributeType: "String",
		AttributeTypeName: typeName ? { Value: typeName } : undefined,
		...extra,
	}) as AttributeMetadata;

// Every AttributeTypeDisplayName on Microsoft Learn's "Column definitions" page
const LEARN_TYPES = [
	"BooleanType",
	"EntityNameType",
	"MultiSelectPicklistType",
	"PicklistType",
	"StateType",
	"StatusType",
	"CalendarRulesType",
	"PartyListType",
	"DateTimeType",
	"FileType",
	"ImageType",
	"ManagedPropertyType",
	"BigIntType",
	"DecimalType",
	"DoubleType",
	"IntegerType",
	"MoneyType",
	"CustomerType",
	"LookupType",
	"OwnerType",
	"MemoType",
	"StringType",
	"UniqueidentifierType",
	"VirtualType",
];

describe("tree icons (#230)", () => {
	it("has an icon for every column type Microsoft Learn lists", () => {
		for (const t of LEARN_TYPES) {
			expect(ATTRIBUTE_TYPE_ICONS[t], t).toBeDefined();
			expect(attributeIcon(attr(t)), t).not.toBe(UNKNOWN_ATTRIBUTE_ICON);
		}
		expect(Object.keys(ATTRIBUTE_TYPE_ICONS).sort()).toEqual([...LEARN_TYPES].sort());
	});

	it("maps the common types to their icons", () => {
		expect(attributeIcon(attr("StringType"))).toBe("TextT");
		expect(attributeIcon(attr("MoneyType"))).toBe("Money");
		expect(attributeIcon(attr("LookupType"))).toBe("TableSearch");
		expect(attributeIcon(attr("PicklistType"))).toBe("RadioButton");
		expect(attributeIcon(attr("MultiSelectPicklistType"))).toBe("MultiselectLtr");
		expect(attributeIcon(attr("BooleanType"))).toBe("ToggleLeft");
		expect(attributeIcon(attr("DateTimeType"))).toBe("CalendarClock");
	});

	it("gives the primary key a key, and other unique identifiers two keys", () => {
		expect(attributeIcon(attr("UniqueidentifierType", { IsPrimaryId: true }))).toBe("Key");
		expect(attributeIcon(attr("UniqueidentifierType"))).toBe("KeyMultiple");
	});

	it("falls back while metadata loads or for an unknown type", () => {
		expect(attributeIcon(undefined)).toBe(UNKNOWN_ATTRIBUTE_ICON);
		expect(attributeIcon(attr("SomeFutureType", { AttributeType: "SomeFuture" }))).toBe(
			UNKNOWN_ATTRIBUTE_ICON,
		);
	});

	it("uses AttributeType when AttributeTypeName is missing", () => {
		expect(attributeIcon(attr(undefined, { AttributeType: "Money" }))).toBe("Money");
	});

	it("badges calculated, rollup, formula and prompt columns", () => {
		expect(sourceTypeBadge(attr("MoneyType", { SourceType: 0 }))).toBeUndefined();
		expect(sourceTypeBadge(attr("MoneyType", { SourceType: 1 }))).toBe("Calculated");
		expect(sourceTypeBadge(attr("MoneyType", { SourceType: 2 }))).toBe("Rollup");
		expect(sourceTypeBadge(attr("StringType", { SourceType: 3 }))).toBe("Formula");
		expect(sourceTypeBadge(attr("StringType", { SourceType: 4 }))).toBe("Prompt");
		expect(sourceTypeBadge(attr("StringType", { SourceType: null }))).toBeUndefined();
		expect(sourceTypeBadge(undefined)).toBeUndefined();
	});

	it("colours nodes by role, and every node type has its own icon", () => {
		expect(NODE_ICONS.entity.role).toBe(NODE_ICONS.linkEntity.role);
		expect(NODE_ICONS.filter.role).toBe(NODE_ICONS.condition.role);
		const icons = Object.values(NODE_ICONS).map((n) => n.icon);
		expect(new Set(icons).size).toBe(icons.length);
		// Fetch and Entity, and Filter and Condition, used to share an icon
		expect(NODE_ICONS.fetch.icon).not.toBe(NODE_ICONS.entity.icon);
		expect(NODE_ICONS.filter.icon).not.toBe(NODE_ICONS.condition.icon);
	});

	it("defaults the icon style to tinted", () => {
		expect(normalizeTreeIconStyle("color")).toBe("color");
		for (const v of ["tinted", "tiles", undefined, null, 1])
			expect(normalizeTreeIconStyle(v)).toBe("tinted");
	});
});

describe("column formats (#239)", () => {
	// [base type, the property's raw value, the icon]
	const FORMATS: [string, unknown, string][] = [
		["StringType", { Value: "Email" }, "Mail"],
		["StringType", { Value: "Phone" }, "Call"],
		["StringType", { Value: "Url" }, "Globe"],
		["StringType", { Value: "TickerSymbol" }, "DataTrending"],
		["IntegerType", "Duration", "Timer"],
		["IntegerType", "TimeZone", "GlobeClock"],
		["IntegerType", "Language", "LocalLanguage"],
		["DateTimeType", "DateOnly", "CalendarLtr"],
	];

	it.each(FORMATS)("%s with %j gets its own icon", (type, raw, icon) => {
		expect(attributeIcon(attr(type), raw)).toBe(icon);
	});

	it("reads the names Learn's Column format table uses too (PhoneNumber, URL)", () => {
		expect(attributeIcon(attr("StringType"), { Value: "PhoneNumber" })).toBe("Call");
		expect(attributeIcon(attr("StringType"), { Value: "URL" })).toBe("Globe");
	});

	it("changes the icon of its own base type only", () => {
		for (const [type, raw] of FORMATS)
			for (const other of LEARN_TYPES.filter((t) => t !== type)) {
				expect(attributeIcon(attr(other), raw), `${JSON.stringify(raw)} on ${other}`).toBe(
					ATTRIBUTE_TYPE_ICONS[other],
				);
				expect(normalizeColumnFormat(other, raw)).toBeUndefined();
			}
		expect(attributeIcon(undefined, { Value: "Email" })).toBe(UNKNOWN_ATTRIBUTE_ICON);
	});

	it("keeps the primary key's icon", () => {
		for (const [type, raw] of FORMATS)
			expect(attributeIcon(attr(type, { IsPrimaryId: true }), raw)).toBe("Key");
	});

	it("keeps the base icon for every other value, and while the format is unknown", () => {
		const names = ["Text", "TextArea", "PhoneticGuide", "VersionNumber", "Json", "RichText"];
		for (const Value of [...names, "SomethingNew", "", null, undefined])
			expect(attributeIcon(attr("StringType"), { Value }), String(Value)).toBe("TextT");
		for (const raw of ["None", "Locale", "", 1, null, undefined])
			expect(attributeIcon(attr("IntegerType"), raw), String(raw)).toBe("NumberSymbol");
		for (const raw of ["DateAndTime", null, undefined])
			expect(attributeIcon(attr("DateTimeType"), raw), String(raw)).toBe("CalendarClock");
	});

	it("reads both raw shapes", () => {
		expect(columnFormatText({ Value: "Email" })).toBe("Email");
		expect(columnFormatText("Duration")).toBe("Duration");
		expect(columnFormatText({})).toBeUndefined();
		expect(columnFormatText(null)).toBeUndefined();
		expect(normalizeColumnFormat("StringType", { Value: "Phone" })).toBe("PhoneNumber");
		expect(normalizeColumnFormat("IntegerType", "Duration")).toBe("Duration");
		expect(normalizeColumnFormat("DateTimeType", "DateOnly")).toBe("DateOnly");
		expect(normalizeColumnFormat(undefined, "DateOnly")).toBeUndefined();
	});

	it("names the type from AttributeType when AttributeTypeName is missing", () => {
		expect(attributeTypeName({ AttributeType: "Integer" })).toBe("IntegerType");
		expect(attributeTypeName(undefined)).toBeUndefined();
		expect(attributeIcon(attr(undefined, { AttributeType: "Integer" }), "Duration")).toBe(
			"Timer",
		);
	});
});
