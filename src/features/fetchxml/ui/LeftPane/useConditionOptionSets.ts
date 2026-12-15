/**
 * The choices of the choice, status reason, status and two-option attributes the query's conditions
 * use, so the tree can read their values as labels ("Status equals Active", #283). The attribute
 * metadata the tree gets has no OptionSet, so each one is loaded with the cached loader the
 * condition's value picker uses (opening the condition later costs nothing more). Only once the
 * attribute metadata says the type; nothing is requested for other attributes.
 */
import { useEffect, useMemo, useState } from "react";
import type { AttributeMetadata } from "../../api/pptbClient";
import { loadAttributeWithOptionSet } from "../../api/dataverseMetadata";
import type { AdvisoryEntity } from "../../model/advisories";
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

/** Every condition in the query */
function conditionsOf(fetch: FetchNode): ConditionNode[] {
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
			if (!entity || !cond.attribute) continue;
			if (hasChoices(attributeMetadata?.get(entity)?.get(cond.attribute)))
				keys.add(optionSetKey(entity, cond.attribute));
		}
		return [...keys].sort().join("|");
	}, [fetchQuery, attributeMetadata, entities]);

	const [optionSets, setOptionSets] = useState<Map<string, OptionSet>>(() => new Map());
	useEffect(() => {
		if (!needed) {
			setOptionSets((prev) => (prev.size ? new Map() : prev));
			return;
		}
		let cancelled = false;
		void Promise.all(
			needed.split("|").map(async (key): Promise<[string, OptionSet] | undefined> => {
				const [entity, attribute] = key.split("/");
				try {
					const meta = await loadAttributeWithOptionSet(entity, attribute);
					return meta.LogicalName === attribute && meta.OptionSet
						? [key, meta.OptionSet]
						: undefined;
				} catch {
					// The value shows as written
					return undefined;
				}
			}),
		).then((results) => {
			if (!cancelled)
				setOptionSets(new Map(results.filter((r): r is [string, OptionSet] => !!r)));
		});
		return () => {
			cancelled = true;
		};
		// New attribute metadata (another connection) reads the choices again; the loader caches them
	}, [needed, attributeMetadata]);
	return optionSets;
}
