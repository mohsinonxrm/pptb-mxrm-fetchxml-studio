/**
 * Which icon and colour each query tree node gets (#230). Colour says what the node does (five
 * roles); the icon says what it is. Attributes show their Dataverse column type, from the
 * AttributeTypeName FXS already loads, refined by their column format (#239) once it's read. Pure, so
 * it can be tested; TreeNodeIcon draws it.
 *
 * Column types: https://learn.microsoft.com/power-apps/developer/data-platform/entity-attribute-metadata#column-types
 * Column formats: https://learn.microsoft.com/power-apps/developer/data-platform/entity-attribute-metadata#column-format
 * SourceType: https://learn.microsoft.com/power-apps/developer/data-platform/specialized-columns
 */
import type { AttributeMetadata } from "../api/pptbClient";

/** What a node does: decides its colour */
export type NodeRole = "query" | "table" | "column" | "criteria" | "sort";

/** The Fluent icon names (without size and style) the tree uses */
export type TreeIconName =
	| "Code"
	| "Table"
	| "TableLink"
	| "ColumnTriple"
	| "Filter"
	| "MathSymbols"
	| "ArrowSortUpLines"
	| "ArrowSortDownLines"
	| "TextT"
	| "TextAlignLeft"
	| "NumberSymbol"
	| "DecimalArrowRight"
	| "Money"
	| "ToggleLeft"
	| "CalendarClock"
	| "RadioButton"
	| "MultiselectLtr"
	| "Status"
	| "TagCircle"
	| "TableSearch"
	| "BuildingPeople"
	| "PeopleTeam"
	| "PeopleList"
	| "Key"
	| "KeyMultiple"
	| "Tag"
	| "Image"
	| "Attach"
	| "ShieldLock"
	| "CalendarSettings"
	| "Shapes"
	| "TextColumnOne"
	| "Mail"
	| "Call"
	| "Globe"
	| "DataTrending"
	| "Timer"
	| "GlobeClock"
	| "LocalLanguage"
	| "CalendarLtr";

export interface TreeIcon {
	role: NodeRole;
	icon: TreeIconName;
}

/** Icon per AttributeTypeName (every type Microsoft Learn lists) */
export const ATTRIBUTE_TYPE_ICONS: Record<string, TreeIconName> = {
	StringType: "TextT",
	MemoType: "TextAlignLeft",
	IntegerType: "NumberSymbol",
	BigIntType: "NumberSymbol",
	DecimalType: "DecimalArrowRight",
	DoubleType: "DecimalArrowRight",
	MoneyType: "Money",
	BooleanType: "ToggleLeft",
	DateTimeType: "CalendarClock",
	PicklistType: "RadioButton",
	MultiSelectPicklistType: "MultiselectLtr",
	StateType: "Status",
	StatusType: "TagCircle",
	LookupType: "TableSearch",
	CustomerType: "BuildingPeople",
	OwnerType: "PeopleTeam",
	PartyListType: "PeopleList",
	UniqueidentifierType: "KeyMultiple",
	EntityNameType: "Tag",
	ImageType: "Image",
	FileType: "Attach",
	ManagedPropertyType: "ShieldLock",
	CalendarRulesType: "CalendarSettings",
	VirtualType: "Shapes",
};

/** While metadata loads, or for a type not in the list */
export const UNKNOWN_ATTRIBUTE_ICON: TreeIconName = "TextColumnOne";

/** The column formats that refine an attribute's icon (#239) */
export type ColumnFormat =
	| "Email"
	| "PhoneNumber"
	| "Url"
	| "TickerSymbol"
	| "Duration"
	| "TimeZone"
	| "Language"
	| "DateOnly";

const FORMAT_ICONS: Record<ColumnFormat, TreeIconName> = {
	Email: "Mail",
	PhoneNumber: "Call",
	Url: "Globe",
	TickerSymbol: "DataTrending",
	Duration: "Timer",
	TimeZone: "GlobeClock",
	Language: "LocalLanguage",
	DateOnly: "CalendarLtr",
};

/**
 * The values Dataverse returns, per base type: a format counts on its own type only (a Memo can be
 * Email too). Learn's "Column format" lists PhoneNumber and URL, but the API answers Phone and Url:
 * https://learn.microsoft.com/power-apps/developer/data-platform/format-and-formatname-columns#api-behavior
 */
const TYPE_FORMATS: Record<string, Record<string, ColumnFormat>> = {
	StringType: {
		Email: "Email",
		Phone: "PhoneNumber",
		PhoneNumber: "PhoneNumber",
		Url: "Url",
		URL: "Url",
		TickerSymbol: "TickerSymbol",
	},
	IntegerType: { Duration: "Duration", TimeZone: "TimeZone", Language: "Language" },
	DateTimeType: { DateOnly: "DateOnly" },
};

/** A format property's text: FormatName is `{ Value: "Email" }`, Format is "Duration" */
export function columnFormatText(raw: unknown): string | undefined {
	const value =
		typeof raw === "object" && raw !== null ? (raw as { Value?: unknown }).Value : raw;
	return typeof value === "string" ? value : undefined;
}

/**
 * The format that refines a column type's icon; undefined for every other value (Text, TextArea,
 * None, Locale, DateAndTime…), which keep the type's icon
 */
export function normalizeColumnFormat(
	typeName: string | undefined,
	raw: unknown,
): ColumnFormat | undefined {
	const text = columnFormatText(raw);
	return typeName && text ? TYPE_FORMATS[typeName]?.[text] : undefined;
}

/** The AttributeTypeName; AttributeType + "Type" covers metadata without it */
export function attributeTypeName(
	meta: Pick<AttributeMetadata, "AttributeType" | "AttributeTypeName"> | undefined,
): string | undefined {
	return (
		meta?.AttributeTypeName?.Value ??
		(meta?.AttributeType ? `${meta.AttributeType}Type` : undefined)
	);
}

/**
 * The attribute's column type icon, refined by its format (#239: the raw FormatName or Format) once
 * that's known; the primary key gets the key
 */
export function attributeIcon(meta: AttributeMetadata | undefined, format?: unknown): TreeIconName {
	if (!meta) return UNKNOWN_ATTRIBUTE_ICON;
	if (meta.IsPrimaryId) return "Key";
	const typeName = attributeTypeName(meta);
	const refined = normalizeColumnFormat(typeName, format);
	if (refined) return FORMAT_ICONS[refined];
	return (typeName && ATTRIBUTE_TYPE_ICONS[typeName]) || UNKNOWN_ATTRIBUTE_ICON;
}

/** A badge for calculated, rollup, formula and prompt columns (SourceType 1–4), or undefined */
export function sourceTypeBadge(meta: AttributeMetadata | undefined): string | undefined {
	switch (meta?.SourceType) {
		case 1:
			return "Calculated";
		case 2:
			return "Rollup";
		case 3:
			return "Formula";
		case 4:
			return "Prompt";
		default:
			return undefined;
	}
}

/** The fixed icons of the other node types */
export const NODE_ICONS = {
	fetch: { role: "query", icon: "Code" },
	entity: { role: "table", icon: "Table" },
	linkEntity: { role: "table", icon: "TableLink" },
	allAttributes: { role: "column", icon: "ColumnTriple" },
	filter: { role: "criteria", icon: "Filter" },
	condition: { role: "criteria", icon: "MathSymbols" },
	orderAscending: { role: "sort", icon: "ArrowSortUpLines" },
	orderDescending: { role: "sort", icon: "ArrowSortDownLines" },
} as const satisfies Record<string, TreeIcon>;

/** How tree icons are drawn: one-colour line icons (default) or Fluent's multicolour Color icons */
export type TreeIconStyle = "tinted" | "color";

export function normalizeTreeIconStyle(value: unknown): TreeIconStyle {
	return value === "color" ? "color" : "tinted";
}
