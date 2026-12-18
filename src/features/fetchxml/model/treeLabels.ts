/**
 * Labels and counts for the query tree (#24, #25): link-entity labels that name the lookup, the
 * "(no attributes)" hint, and how many items a delete also removes. Readable labels (#283): each
 * row reads as words ("Status equals Active"), with its logical form as a quieter caption.
 */

import type {
	AllAttributesNode,
	AttributeNode,
	ConditionNode,
	EntityNode,
	FetchNode,
	FilterNode,
	LinkEntityNode,
	NodeId,
	OrderNode,
} from "./nodes";
import type { AttributeMetadata } from "../api/pptbClient";
import type { TreeLabels } from "./displaySettings";
import { NON_RETURNING_LINK_TYPES } from "./fetchxmlRules";
import { ALL_OPERATORS, operatorLabel } from "./operators";
import { LIKE_OPERATORS, parseWildcardValue } from "./wildcards";

/** A link-entity whose entity hasn't been chosen yet (#455), as "(no attribute)" in a condition */
export const NO_ENTITY = "(no entity)";
export const NO_ATTRIBUTE = "(no attribute)";

/**
 * The lookup a link-entity joins on (#25): the parent's `to` attribute for many-to-one, the related
 * entity's `from` attribute for one-to-many. Without a relationship type, a `to` that is the
 * parent's primary key means one-to-many. Empty when neither attribute is set.
 */
export function linkEntityLookup(
	link: Pick<LinkEntityNode, "from" | "to" | "relationshipType">,
	parentPrimaryId?: string,
): string {
	const from = link.from ?? "";
	const to = link.to ?? "";
	if (link.relationshipType === "N1") return to || from;
	if (link.relationshipType === "1N") return from || to;
	if (parentPrimaryId && to && to === parentPrimaryId) return from || to;
	return to || from;
}

/**
 * The tree label of a link-entity (#25): with an alias, "{alias} ({link-type})"; without one,
 * "{name} via {lookup} ({link-type})", or "{name} ({link-type})" when no attribute is set.
 */
export function linkEntityLabel(
	link: Pick<LinkEntityNode, "name" | "alias" | "from" | "to" | "linkType" | "relationshipType">,
	parentPrimaryId?: string,
): string {
	if (link.alias) return `${link.alias} (${link.linkType})`;
	const lookup = linkEntityLookup(link, parentPrimaryId);
	const name = link.name || NO_ENTITY;
	return lookup ? `${name} via ${lookup} (${link.linkType})` : `${name} (${link.linkType})`;
}

/**
 * Show "(no attributes)" after a link-entity (#24): it returns no attributes although its link type
 * could. Not for exists / in / any / not any / all / not all (they can't return any), nor for an
 * intersect link-entity (it returns none on purpose).
 */
export function showsNoAttributesHint(
	link: Pick<LinkEntityNode, "name" | "linkType" | "attributes" | "allAttributes" | "intersect">,
): boolean {
	// Its entity comes first (#455)
	if (!link.name) return false;
	if (NON_RETURNING_LINK_TYPES.has(link.linkType) || link.intersect) return false;
	return link.attributes.length === 0 && !link.allAttributes?.enabled;
}

/** Every item inside a node, at any depth (#24: a delete removes them too) */
export function countDescendants(node: EntityNode | LinkEntityNode | FilterNode): number {
	if (node.type === "filter") {
		return (
			node.conditions.length +
			node.subfilters.reduce((sum, f) => sum + 1 + countDescendants(f), 0) +
			(node.links ?? []).reduce((sum, l) => sum + 1 + countDescendants(l), 0)
		);
	}
	return (
		(node.allAttributes?.enabled ? 1 : 0) +
		node.attributes.length +
		node.orders.length +
		node.filters.reduce((sum, f) => sum + 1 + countDescendants(f), 0) +
		node.links.reduce((sum, l) => sum + 1 + countDescendants(l), 0)
	);
}

/**
 * What a delete's toast says (#282): `Deleted "Status equals Active"`, or `Deleted "All of these
 * (and)" and 6 items inside it` when items went with it
 */
export function deletedText(label: string, descendants: number): string {
	const inside =
		descendants === 0
			? ""
			: descendants === 1
				? " and 1 item inside it"
				: ` and ${descendants} items inside it`;
	return `Deleted "${label}"${inside}`;
}

/** Any node the tree shows as a row */
export type TreeRowNode =
	| FetchNode
	| EntityNode
	| AllAttributesNode
	| AttributeNode
	| OrderNode
	| FilterNode
	| ConditionNode
	| LinkEntityNode;

/** What a delete removes (#24) */
export interface DeleteTarget {
	id: NodeId;
	/** Items inside the node, which go with it */
	descendants: number;
}

/**
 * What deleting a node removes (#24): the tree menu's Delete (#282), the Delete key and the tree
 * toolbar's Delete (#283) all use it. Undefined for the query and the root entity, which can't be
 * deleted (New query and Change entity… replace them).
 */
export function deleteTargetOf(node: TreeRowNode): DeleteTarget | undefined {
	switch (node.type) {
		case "fetch":
		case "entity":
			return undefined;
		case "filter":
		case "link-entity":
			return { id: node.id, descendants: countDescendants(node) };
		default:
			return { id: node.id, descendants: 0 };
	}
}

// ============ READABLE LABELS (#283) ============

/**
 * A tree row's text (#283): what the row reads, and the logical form shown after it, quieter, when
 * the pane is wide enough. No caption when the label already is the logical form (metadata not
 * loaded yet, or no display name).
 */
export interface ReadableLabel {
	label: string;
	caption?: string;
	/** The row's whole logical text, when the caption leaves out what the label says ("filter (and)", #442) */
	logical?: string;
	/** The full value(s) the label cut short (a lookup's GUID, owner decision 2), for a tooltip */
	fullValue?: string;
}

/**
 * The same row led by its logical text, with the readable one as its caption (#442, Settings › Tree
 * labels › Logical names). A value isn't shortened there, so there's none to show in full.
 */
export function inLogicalNames({ label, caption, logical }: ReadableLabel): ReadableLabel {
	const text = logical ?? caption ?? label;
	return text === label ? { label } : { label: text, caption: label };
}

/** The attribute metadata a label reads: the display name, the type and the choices */
export type LabelAttribute = Partial<
	Pick<AttributeMetadata, "DisplayName" | "AttributeType" | "AttributeTypeName" | "OptionSet">
> & {
	/** IntegerAttributeMetadata.Format: None, Duration, TimeZone, Language or Locale */
	Format?: string;
};

/** An attribute's or entity's display name; undefined when it has none */
export const displayNameOf = (meta: Pick<LabelAttribute, "DisplayName"> | undefined) =>
	meta?.DisplayName?.UserLocalizedLabel?.Label?.trim() || undefined;

/** A condition's or order's link-entity, as written: "pc." (#283) */
const entityPrefix = (entityname: string | undefined) => (entityname ? `${entityname}.` : "");

/** An operator's definition; the deprecated neq works like ne (verified), so it reads like ne */
const operatorDefinition = (operator: string) =>
	ALL_OPERATORS.find((o) => o.value === (operator === "neq" ? "ne" : operator));

/** The root entity (#280): its display name, with the logical name as caption */
export function readableEntity(logicalName: string, displayName?: string): ReadableLabel {
	return displayName && displayName !== logicalName
		? { label: displayName, caption: logicalName }
		: { label: logicalName };
}

/** An attribute: its display name ("Account Name (as n)"), with the logical name as caption */
export function readableAttribute(
	attr: Pick<AttributeNode, "name" | "alias">,
	meta?: LabelAttribute,
): ReadableLabel {
	const as = attr.alias ? ` (as ${attr.alias})` : "";
	const display = attr.name ? displayNameOf(meta) : undefined;
	if (!display || display === attr.name) return { label: `${attr.name || NO_ATTRIBUTE}${as}` };
	return { label: `${display}${as}`, caption: attr.name, logical: `${attr.name}${as}` };
}

/**
 * An order: "Sort: Account Name ascending", with the logical name as caption. An aggregate query
 * sorts by alias: "Sort: total descending". A root order on a link-entity's attribute keeps its
 * entityname: "Sort: pc.Full Name ascending".
 */
export function readableOrder(
	order: Pick<OrderNode, "attribute" | "alias" | "descending" | "entityname">,
	meta?: LabelAttribute,
): ReadableLabel {
	const direction = order.descending ? "descending" : "ascending";
	const prefix = entityPrefix(order.entityname);
	const name = order.alias || order.attribute;
	const written = name ? `${prefix}${name}` : NO_ATTRIBUTE;
	const logical = `order ${written} ${direction}`;
	const display = order.alias ? undefined : displayNameOf(meta);
	if (!order.attribute || !display || display === order.attribute)
		return { label: `Sort: ${written} ${direction}`, logical };
	return { label: `Sort: ${prefix}${display} ${direction}`, caption: written, logical };
}

/** A filter: "All of these (and)" or "Any of these (or)", with "filter" as caption */
export function readableFilter(filter: Pick<FilterNode, "conjunction">): ReadableLabel {
	return {
		label: filter.conjunction === "or" ? "Any of these (or)" : "All of these (and)",
		caption: "filter",
		logical: `filter (${filter.conjunction})`,
	};
}

/** The join words of a link type: inner join and outer join; the others as written */
const JOIN_WORDS: Partial<Record<LinkEntityNode["linkType"], string>> = {
	inner: "inner join",
	outer: "outer join",
};

/**
 * A link-entity: "Contact (pc) · outer join", the linked entity's display name, its alias and the
 * join. The caption is linkEntityLabel's ("pc (outer)", "contact via primarycontactid (inner)").
 */
export function readableLink(
	link: Pick<LinkEntityNode, "name" | "alias" | "from" | "to" | "linkType" | "relationshipType">,
	displayName: string | undefined,
	parentPrimaryId?: string,
): ReadableLabel {
	const caption = linkEntityLabel(link, parentPrimaryId);
	const alias = link.alias ? ` (${link.alias})` : "";
	const join = JOIN_WORDS[link.linkType] ?? link.linkType;
	// With an alias the caption leaves the entity out: the label beside it has that
	const logical = link.alias
		? `${link.name || NO_ENTITY} (${link.alias}, ${link.linkType})`
		: caption;
	if (!link.name) return { label: `${NO_ENTITY}${alias} · ${join}`, logical };
	if (!displayName) return { label: caption, logical };
	return { label: `${displayName}${alias} · ${join}`, caption, logical };
}

/** A filter as its row reads, for menus and toasts */
export function filterName(
	filter: Pick<FilterNode, "conjunction">,
	labels: TreeLabels = "display",
): string {
	const text = readableFilter(filter);
	return (labels === "logical" ? inLogicalNames(text) : text).label;
}

/**
 * What holds a node, in a few words (#282): "Add to Account", `Added condition to "All of these
 * (and)"`. An entity by its display name; a link-entity with its alias too, unless the alias is just
 * its logical name; a filter as its row reads. By logical names when the rows are (`labels`, #442).
 */
export function containerName(
	node: EntityNode | LinkEntityNode | FilterNode,
	entityNameOf: (logicalName: string) => string | undefined,
	labels: TreeLabels = "display",
): string {
	const logical = labels === "logical";
	if (node.type === "filter") return filterName(node, labels);
	// A link-entity whose name was just cleared in Properties has none
	const name = (!logical && entityNameOf(node.name)) || node.name || "link-entity";
	return node.type === "link-entity" && node.alias && node.alias !== node.name
		? `${name} (${node.alias})`
		: name;
}

/** A value as written, avoiding scientific notation for numbers */
export function formatLogicalValue(val: unknown): string {
	if (typeof val === "number") {
		if (Math.abs(val) < 1e-10 && val !== 0) {
			// Very small numbers - use high precision
			return val.toFixed(20).replace(/\.?0+$/, "");
		} else if (Number.isInteger(val)) {
			// Integer - no decimal point needed
			return val.toString();
		} else {
			// Decimal: as the number reads, which is how the parser took it (toFixed would add digits
			// to 12345678901.23, #284); toFixed only for what JavaScript writes with an exponent
			const text = String(val);
			return /e/i.test(text) ? val.toFixed(10).replace(/\.?0+$/, "") : text;
		}
	}
	if (Array.isArray(val)) {
		// Format array values (for between, in, etc.)
		return val.map((v) => formatLogicalValue(v)).join(", ");
	}
	return String(val);
}

const hasValue = (value: ConditionNode["value"]) =>
	value !== undefined && value !== null && value !== "";

/**
 * A condition in logical names, as the tree showed it before #283: "revenue gt = 1000000",
 * "revenue gt → creditlimit". Mid-edit a condition can have no attribute or operator yet (picking
 * an attribute clears the operator): it says so instead of printing "undefined" (1.4.3).
 */
export function conditionLogicalText(
	condition: Pick<ConditionNode, "attribute" | "operator" | "value" | "valueof" | "entityname">,
): string {
	const requiresValue = operatorDefinition(condition.operator)?.requiresValue ?? true;
	const attribute = condition.attribute
		? `${entityPrefix(condition.entityname)}${condition.attribute}`
		: NO_ATTRIBUTE;
	const text = `${attribute} ${condition.operator || "(no operator)"}`;
	if (requiresValue && condition.valueof) return `${text} → ${condition.valueof}`;
	if (requiresValue && hasValue(condition.value))
		return `${text} = ${formatLogicalValue(condition.value)}`;
	return text;
}

/** What a condition label needs besides the condition (#283) */
export interface ConditionLabelContext {
	/** The condition attribute's metadata; undefined while it loads. OptionSet for choice labels. */
	attribute?: LabelAttribute;
	/** For valueof: the other attribute's display name */
	valueofDisplayName?: string;
	/** For numbers; the user's locale when omitted */
	locale?: string;
}

const NUMBER_TYPES = new Set(["Integer", "BigInt", "Decimal", "Double", "Money"]);
const CHOICE_TYPES = new Set(["Picklist", "State", "Status"]);
const LOOKUP_TYPES = new Set(["Lookup", "Customer", "Owner"]);
const GUID = /^\{?([0-9a-f]{8})-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\}?$/i;

/**
 * The operator's words in a sentence, as the Operator field reads it for this value (#284): "Does not
 * equal" → "does not equal", like %a% → "contains", "Contains data (any time)" → "contains data"
 */
function operatorWords(
	operator: string,
	context: { value?: unknown; attributeType?: string } = {},
): { words: string; requiresValue: boolean } {
	const op = operatorDefinition(operator);
	if (!op) return { words: operator, requiresValue: true };
	const label = operatorLabel(operator, context).replace(/\s*\([^)]*\)$/, "");
	return {
		words: label.charAt(0).toLowerCase() + label.slice(1),
		requiresValue: op.requiresValue,
	};
}

/** A number as the user's locale writes it, keeping the decimals as written; undefined if not one */
function localeNumber(text: string, locale?: string): string | undefined {
	const trimmed = text.trim();
	if (/^[+-]?\d+$/.test(trimmed)) return new Intl.NumberFormat(locale).format(BigInt(trimmed));
	const decimal = /^[+-]?\d*\.(\d+)$/.exec(trimmed);
	if (!decimal) return undefined;
	const digits = Math.min(decimal[1].length, 20);
	// The string, not Number(): a Money or Decimal value keeps every digit (Intl.NumberFormat
	// formats a decimal string exactly)
	return new Intl.NumberFormat(locale, {
		minimumFractionDigits: digits,
		maximumFractionDigits: digits,
	}).format(trimmed as unknown as number);
}

/**
 * One value in words: a choice's option label, a two-option column's label, a lookup's record name
 * (uiname, else the GUID's first 8 characters: owner decision 2), a number in the user's locale.
 */
function valueWords(
	value: string | number | boolean,
	condition: Pick<ConditionNode, "operator" | "value" | "valueAttributes" | "extraAttributes">,
	ctx: ConditionLabelContext,
): { text: string; shortened?: boolean } {
	const raw = typeof value === "string" ? value : formatLogicalValue(value);
	const meta = ctx.attribute;
	const type = meta?.AttributeType ?? "";
	const shortGuid = () => {
		const guid = GUID.exec(raw.trim());
		return guid ? { text: `${guid[1]}…`, shortened: true } : { text: raw };
	};
	// Hierarchy operators take a record's ID: cut short like a lookup's (owner decision 2)
	if (operatorDefinition(condition.operator)?.hierarchyPrimaryKeyOnly) return shortGuid();
	const optionLabel = (option?: { Label?: { UserLocalizedLabel?: { Label?: string } } }) =>
		option?.Label?.UserLocalizedLabel?.Label || undefined;
	const isMultiSelect = meta?.AttributeTypeName?.Value === "MultiSelectPicklistType";
	if (CHOICE_TYPES.has(type) || isMultiSelect) {
		const option = meta?.OptionSet?.Options?.find((o) => String(o.Value) === raw.trim());
		return { text: optionLabel(option) ?? raw };
	}
	if (type === "Boolean") {
		const truthy = ["1", "true"].includes(raw.trim().toLowerCase());
		const falsy = ["0", "false"].includes(raw.trim().toLowerCase());
		const option = truthy
			? meta?.OptionSet?.TrueOption
			: falsy
				? meta?.OptionSet?.FalseOption
				: undefined;
		return { text: optionLabel(option) ?? raw };
	}
	if (LOOKUP_TYPES.has(type)) {
		// Saved views write the record's name as uiname: on each <value>, or on the condition
		const uiname = Array.isArray(condition.value)
			? condition.valueAttributes?.[raw]?.uiname
			: (condition.extraAttributes?.uiname ?? condition.valueAttributes?.[raw]?.uiname);
		if (uiname) return { text: uiname };
		return shortGuid();
	}
	// A whole number column with a format (Language, Time Zone, Duration, Locale) is a code, not a
	// quantity: 1033 stays 1033. The tree reads the Format separately (#239), so only a known None groups.
	if (type === "Integer" && meta?.Format !== "None") return { text: raw };
	if (NUMBER_TYPES.has(type)) return { text: localeNumber(raw, ctx.locale) ?? raw };
	return { text: raw };
}

/**
 * A condition in words (#283): "Status equals Active", "Annual Revenue is greater than 1,000,000",
 * "Created On last 3 days", "Status contains data". The attribute's display name, the operator's
 * words (the model-driven app's, #231) and the value: option labels, numbers in the user's locale,
 * a lookup's record name, "between 1 and 5", lists joined with ", ", valueof as the other
 * attribute's display name. The caption is the logical text. Without the attribute's display name
 * (metadata loading), or without an attribute or operator, the logical text is the label.
 */
export function readableCondition(
	condition: Pick<
		ConditionNode,
		| "attribute"
		| "operator"
		| "value"
		| "valueof"
		| "valueAttributes"
		| "extraAttributes"
		| "entityname"
	>,
	ctx: ConditionLabelContext = {},
): ReadableLabel {
	const logical = conditionLogicalText(condition);
	const attributeName = displayNameOf(ctx.attribute);
	if (!condition.attribute || !condition.operator || !attributeName) return { label: logical };
	// A link-entity's attribute keeps its entityname, as orders do: "pc.Created On today"
	const display = `${entityPrefix(condition.entityname)}${attributeName}`;
	const { words, requiresValue } = operatorWords(condition.operator, {
		value: condition.value,
		attributeType: ctx.attribute?.AttributeType,
	});
	const subject = `${display} ${words}`;
	if (!requiresValue) return { label: subject, caption: logical };
	if (condition.valueof)
		return {
			label: `${subject} ${ctx.valueofDisplayName ?? condition.valueof}`,
			caption: logical,
		};
	if (!hasValue(condition.value)) return { label: subject, caption: logical };
	// Contains %a%: the text inside the wildcards, as the Text field shows it
	const contained =
		LIKE_OPERATORS.has(condition.operator) && /^(contains|does not contain)$/.test(words)
			? parseWildcardValue(condition.operator, condition.value).text
			: undefined;
	const values =
		contained !== undefined
			? [contained]
			: Array.isArray(condition.value)
				? condition.value
				: [condition.value!];
	const parts = values.map((v) => valueWords(v, condition, ctx));
	const op = operatorDefinition(condition.operator);
	// between / not-between: "between 1 and 5"
	const range = op?.requiresTwoValues && op.valueType === "number" && parts.length === 2;
	const text = range
		? `${parts[0].text} and ${parts[1].text}`
		: parts.map((p) => p.text).join(", ");
	// "Last x days" with 3: "last 3 days"
	const label = /\bx\b/.test(words)
		? `${display} ${words.replace(/\bx\b/, text)}`
		: `${subject} ${text}`;
	const fullValue = parts.some((p) => p.shortened)
		? values.map((v) => formatLogicalValue(v)).join(", ")
		: undefined;
	return { label, caption: logical, ...(fullValue && { fullValue }) };
}
