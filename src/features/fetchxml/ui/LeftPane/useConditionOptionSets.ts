/**
 * The choices of the choice, status reason, status and two-option attributes the query's conditions
 * use, so the tree can read their values as labels ("Status equals Active", #283). The attribute
 * metadata the tree gets has no OptionSet, so each one is loaded with the cached loader the
 * condition's value picker uses (opening the condition later costs nothing more): one request per
 * attribute, as the type is already known, shared by concurrent and repeated loads. Only for
 * conditions that have a value to name (not null / not-null and the like, not valueof), and only
 * once the attribute metadata says the type; nothing is requested for other attributes. Choices
 * already read are kept when a condition goes, so Undo brings its label back without a flicker.
 */
import { useEffect, useMemo, useState } from "react";
import type { AttributeMetadata } from "../../api/pptbClient";
import { loadAttributeWithOptionSet } from "../../api/dataverseMetadata";
import type { AdvisoryEntity } from "../../model/advisories";
import { operatorRequiresValue } from "../../model/operators";
import type {
	ConditionNode,
	EntityNode,
	FetchNode,
	FilterNode,
	LinkEntityNode,
} from "../../model/nodes";

type OptionSet = NonNullable<AttributeMetadata["OptionSet"]>;

/** The key of an attribute's choices: "account/statecode" */
export const optionSetKey = (entity: string, attribute: string) => `${entity}/${attribute}`;

const CHOICE_TYPES = new Set(["Picklist", "State", "Status", "Boolean"]);
const hasChoices = (meta: AttributeMetadata | undefined) =>
	!!meta &&
	(CHOICE_TYPES.has(meta.AttributeType) ||
		meta.AttributeTypeName?.Value === "MultiSelectPicklistType");

/** Whether the condition has a value its label shows: not null / not-null, valueof or an empty one */
export function showsValue(cond: ConditionNode): boolean {
	if (cond.valueof || !operatorRequiresValue(cond.operator)) return false;
	const value = Array.isArray(cond.value) ? cond.value : [cond.value];
	return value.some((v) => v !== undefined && v !== null && v !== "");
}

/** Every condition in the query */
export function conditionsOf(fetch: FetchNode): ConditionNode[] {
	const out: ConditionNode[] = [];
	const visitFilter = (f: FilterNode) => {
		out.push(...f.conditions);
		f.subfilters.forEach(visitFilter);
		f.links?.forEach(visitContainer);
	};
	const visitContainer = (c: EntityNode | LinkEntityNode) => {
		c.filters.forEach(visitFilter);
		c.links.forEach(visitContainer);
	};
	visitContainer(fetch.entity);
	return out;
}

export function useConditionOptionSets(
	fetchQuery: FetchNode,
	attributeMetadata: Map<string, Map<string, AttributeMetadata>> | undefined,
	entities: Map<string, AdvisoryEntity>,
): Map<string, OptionSet> {
	// The attributes to load, as one string so an edit elsewhere in the query doesn't reload them
	const needed = useMemo(() => {
		const keys = new Set<string>();
		for (const cond of conditionsOf(fetchQuery)) {
			const entity = entities.get(cond.id)?.name;
			if (!entity || !cond.attribute || !showsValue(cond)) continue;
			if (hasChoices(attributeMetadata?.get(entity)?.get(cond.attribute)))
				keys.add(optionSetKey(entity, cond.attribute));
		}
		return [...keys].sort().join("|");
	}, [fetchQuery, attributeMetadata, entities]);

	const [optionSets, setOptionSets] = useState<Map<string, OptionSet>>(() => new Map());
	useEffect(() => {
		if (!needed) return;
		let cancelled = false;
		void Promise.all(
			needed.split("|").map(async (key): Promise<[string, OptionSet] | undefined> => {
				const [entity, attribute] = key.split("/");
				const known = attributeMetadata?.get(entity)?.get(attribute);
				try {
					const meta = await loadAttributeWithOptionSet(
						entity,
						attribute,
						known && {
							AttributeType: known.AttributeType,
							AttributeTypeName: known.AttributeTypeName,
						},
					);
					return meta.LogicalName === attribute && meta.OptionSet
						? [key, meta.OptionSet]
						: undefined;
				} catch {
					// The value shows as written
					return undefined;
				}
			}),
		).then((results) => {
			const loaded = results.filter((r): r is [string, OptionSet] => !!r);
			// Added to what's known, not replacing it: a condition that comes back keeps its labels
			if (!cancelled && loaded.length) setOptionSets((prev) => new Map([...prev, ...loaded]));
		});
		return () => {
			cancelled = true;
		};
		// New attribute metadata (another connection) reads the choices again; the loader caches them
	}, [needed, attributeMetadata]);
	return optionSets;
}
