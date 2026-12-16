/**
 * The column formats the tree needs (#239): Email, Phone, Duration, Date only… refine an attribute
 * row's icon, and a whole number's format says whether a condition's value is a quantity ("5,000") or
 * a code (language 1033). The attribute list can't include them, so each is a read per entity and base
 * type, cached and shared (loadColumnDetails), and only for the types the query's attributes there
 * have (owner decision, 2026-12-15): at most three per entity. The base icon and the plain number show
 * until a read returns, and stay if it fails.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
	loadColumnDetails,
	type AttributeMetadata,
	type ColumnCast,
	type ColumnDetails,
} from "../../api/pptbClient";
import type { AdvisoryEntity } from "../../model/advisories";
import { attributeTypeName, columnFormatText } from "../../model/treeIcons";
import type { EntityNode, FetchNode, FilterNode, LinkEntityNode } from "../../model/nodes";
import { debugWarn } from "../../../../shared/utils/debug";
import { conditionsOf, showsValue } from "./useConditionOptionSets";

/** The cast that has the format of an attribute, for the base types that have formats */
const CASTS: Record<string, ColumnCast> = {
	StringType: "String",
	IntegerType: "Integer",
	DateTimeType: "DateTime",
};
const castOf = (meta: AttributeMetadata | undefined): ColumnCast | undefined =>
	CASTS[attributeTypeName(meta) ?? ""];

const readKey = (entity: string, cast: ColumnCast) => `${entity}/${cast}`;

/** The entity and link-entities of the query, the ones inside filters included */
function containersOf(fetch: FetchNode): (EntityNode | LinkEntityNode)[] {
	const out: (EntityNode | LinkEntityNode)[] = [];
	const visitFilter = (f: FilterNode) => {
		f.subfilters.forEach(visitFilter);
		f.links?.forEach(visit);
	};
	const visit = (c: EntityNode | LinkEntityNode) => {
		out.push(c);
		c.filters.forEach(visitFilter);
		c.links.forEach(visit);
	};
	visit(fetch.entity);
	return out;
}

/**
 * The reads a query needs, sorted: "account/Integer". Attribute rows need their own type's; a
 * condition needs one only for a whole number value it shows.
 */
export function columnFormatReads(
	fetchQuery: FetchNode,
	attributeMetadata: Map<string, Map<string, AttributeMetadata>> | undefined,
	entities: Map<string, AdvisoryEntity>,
): string[] {
	const reads = new Set<string>();
	for (const container of containersOf(fetchQuery))
		for (const { name } of container.attributes) {
			const meta = attributeMetadata?.get(container.name)?.get(name);
			const cast = castOf(meta);
			// The primary key keeps its key icon whatever its format
			if (cast && !meta?.IsPrimaryId) reads.add(readKey(container.name, cast));
		}
	for (const cond of conditionsOf(fetchQuery)) {
		const entity = entities.get(cond.id)?.name;
		if (!entity || !showsValue(cond)) continue;
		if (castOf(attributeMetadata?.get(entity)?.get(cond.attribute)) === "Integer")
			reads.add(readKey(entity, "Integer"));
	}
	return [...reads].sort();
}

/** An attribute's format as Dataverse returns it ("Email", "None"); undefined until it's known */
export type FormatLookup = (
	entity: string,
	meta: AttributeMetadata | undefined,
) => string | undefined;

export function useColumnFormats(
	fetchQuery: FetchNode,
	attributeMetadata: Map<string, Map<string, AttributeMetadata>> | undefined,
	entities: Map<string, AdvisoryEntity>,
): FormatLookup {
	// One string, so an edit that needs nothing new doesn't start the reads again
	const needed = useMemo(
		() => columnFormatReads(fetchQuery, attributeMetadata, entities).join("|"),
		[fetchQuery, attributeMetadata, entities],
	);

	const [details, setDetails] = useState<Map<string, Map<string, ColumnDetails>>>(
		() => new Map(),
	);
	// What's read already, for the effect: an answer arriving mustn't start the reads again
	const known = useRef(details);
	known.current = details;
	useEffect(() => {
		if (!needed) return;
		let cancelled = false;
		// Each read on its own: a slow or failed one doesn't hold back the others
		for (const key of needed.split("|")) {
			// Kept for as long as the tree shows, past the cache's expiry; a failed read isn't here, so
			// the next change tries it again
			if (known.current.has(key)) continue;
			const [entity, cast] = key.split("/") as [string, ColumnCast];
			loadColumnDetails(entity, cast).then(
				(columns) => {
					if (cancelled) return;
					// Kept when the attribute goes, so Undo brings its icon back without a flicker
					setDetails((prev) => new Map(prev).set(key, columns));
				},
				(error: unknown) =>
					debugWarn("metadataAPI", `No ${cast} column formats for '${entity}':`, error),
			);
		}
		return () => {
			cancelled = true;
		};
	}, [needed]);

	return useCallback(
		(entity, meta) => {
			const cast = castOf(meta);
			const column =
				cast && meta && details.get(readKey(entity, cast))?.get(meta.LogicalName);
			return column ? columnFormatText(column.FormatName ?? column.Format) : undefined;
		},
		[details],
	);
}
