/**
 * Lazy metadata loading with caching and promise memoization
 * Prevents duplicate API calls for the same entity
 */

import * as pptbClient from "../api/pptbClient";
import { metadataCache } from "../state/cache";
import { isAttributeInScope, isRelationshipInScope, metadataScope } from "../state/metadataScope";
import { planIntersectEntityJoins, type IntersectRelationship } from "../model/manyToMany";
import type { EntityMetadata, AttributeMetadata, RelationshipMetadata } from "../api/pptbClient";

/**
 * Load all entities (cached and de-duplicated; the same list the Publisher/Solution scopes use).
 * Not filtered: the entity picker applies "Advanced Find only" locally, so toggling it is instant.
 */
export async function loadAllEntities(): Promise<EntityMetadata[]> {
	return pptbClient.getAllEntitiesForScopes();
}

/**
 * Load entity metadata (with caching)
 */
export async function loadEntityMetadata(logicalName: string): Promise<EntityMetadata> {
	// Check cache first
	const cached = metadataCache.getEntityMetadata(logicalName);
	if (cached) {
		return cached;
	}

	// Make request
	const isCurrent = metadataCache.generationGuard();
	const metadata = await pptbClient.getEntityMetadata(logicalName);
	if (isCurrent()) metadataCache.setEntityMetadata(logicalName, metadata);
	return metadata;
}

/**
 * Every attribute of an entity (cached and de-duplicated), for metadata lookups of attributes
 * already in a query: operators, value inputs, capabilities, grid formatting (#57).
 */
export async function loadAllEntityAttributes(logicalName: string): Promise<AttributeMetadata[]> {
	const cacheKey = `${logicalName}__all`;
	const cached = metadataCache.getEntityAttributes(cacheKey);
	if (cached) {
		return cached;
	}

	const inFlight = metadataCache.getAttributesPromise(cacheKey);
	if (inFlight) {
		return inFlight;
	}

	const isCurrent = metadataCache.generationGuard();
	const promise = pptbClient.getEntityAttributes(logicalName, false);
	metadataCache.setAttributesPromise(cacheKey, promise);

	try {
		const attributes = await promise;
		if (isCurrent()) {
			metadataCache.setEntityAttributes(cacheKey, attributes);
			metadataCache.clearAttributesPromise(cacheKey);
		}
		return attributes;
	} catch (error) {
		if (isCurrent()) metadataCache.clearAttributesPromise(cacheKey);
		throw error;
	}
}

/**
 * MaxLength per String attribute of an entity (cached and de-duplicated), for the large text
 * attribute advice (#97).
 */
export async function loadStringMaxLengths(logicalName: string): Promise<Map<string, number>> {
	const cached = metadataCache.getStringMaxLengths(logicalName);
	if (cached) return cached;
	const inFlight = metadataCache.getStringMaxLengthsPromise(logicalName);
	if (inFlight) return inFlight;

	const isCurrent = metadataCache.generationGuard();
	const promise = pptbClient
		.getStringAttributeMaxLengths(logicalName)
		.then(
			(attributes) =>
				new Map(
					attributes.flatMap((a) =>
						typeof a.MaxLength === "number"
							? [[a.LogicalName, a.MaxLength] as const]
							: [],
					),
				),
		);
	metadataCache.setStringMaxLengthsPromise(logicalName, promise);
	try {
		const maxLengths = await promise;
		if (isCurrent()) {
			metadataCache.setStringMaxLengths(logicalName, maxLengths);
			metadataCache.clearStringMaxLengthsPromise(logicalName);
		}
		return maxLengths;
	} catch (error) {
		if (isCurrent()) metadataCache.clearStringMaxLengthsPromise(logicalName);
		throw error;
	}
}

/**
 * The attributes the pickers offer (#57): readable ones, and only those Advanced Find shows while
 * "Advanced Find only" is on.
 * @param advancedFindOnly - Defaults to the current setting
 */
export async function loadEntityAttributes(
	logicalName: string,
	advancedFindOnly: boolean = metadataScope.advancedFindOnly,
): Promise<AttributeMetadata[]> {
	const attributes = await loadAllEntityAttributes(logicalName);
	return attributes.filter((attribute) => isAttributeInScope(attribute, advancedFindOnly));
}

/**
 * Load a single attribute with full metadata including OptionSet expansion
 * Used for loading picklist/boolean options for value pickers, and the tree's choice labels (#283)
 * Cached, and concurrent requests for the same attribute share one (as loadAllEntityAttributes).
 * @param entityLogicalName - Entity logical name
 * @param attributeLogicalName - Attribute logical name
 * @param knownType - The attribute's type when the caller has it: skips the request that reads it
 */
export async function loadAttributeWithOptionSet(
	entityLogicalName: string,
	attributeLogicalName: string,
	knownType?: Pick<AttributeMetadata, "AttributeType" | "AttributeTypeName">,
): Promise<AttributeMetadata> {
	// Check cache first
	const cacheKey = `${entityLogicalName}_${attributeLogicalName}_optionset`;
	const cached = metadataCache.getEntityAttributes(cacheKey);
	if (cached && cached.length > 0) {
		return cached[0];
	}
	const inFlight = metadataCache.getAttributesPromise(cacheKey);
	if (inFlight) return (await inFlight)[0];

	// Make request with OptionSet expansion
	const isCurrent = metadataCache.generationGuard();
	const promise = pptbClient
		.getAttributeWithOptionSet(entityLogicalName, attributeLogicalName, knownType)
		.then((attribute) => [attribute]);
	metadataCache.setAttributesPromise(cacheKey, promise);
	try {
		const [attribute] = await promise;
		// Cache the result
		if (isCurrent()) {
			metadataCache.setEntityAttributes(cacheKey, [attribute]);
			metadataCache.clearAttributesPromise(cacheKey);
		}
		return attribute;
	} catch (error) {
		if (isCurrent()) metadataCache.clearAttributesPromise(cacheKey);
		throw error;
	}
}

/**
 * Load a single attribute with detailed type-specific metadata (MinValue, MaxValue, Precision, Format)
 * Used for numeric and datetime attributes that need validation constraints
 * @param entityLogicalName - Entity logical name
 * @param attributeLogicalName - Attribute logical name
 * @param attributeType - Attribute type (Integer, BigInt, Decimal, Double, DateTime)
 */
export async function loadAttributeDetailedMetadata(
	entityLogicalName: string,
	attributeLogicalName: string,
	attributeType: string,
): Promise<AttributeMetadata> {
	// Check cache first
	const cacheKey = `${entityLogicalName}_${attributeLogicalName}_detailed`;
	const cached = metadataCache.getEntityAttributes(cacheKey);
	if (cached && cached.length > 0) {
		return cached[0];
	}

	// Make request with type casting to get detailed properties
	const isCurrent = metadataCache.generationGuard();
	const attribute = await pptbClient.getAttributeDetailedMetadata(
		entityLogicalName,
		attributeLogicalName,
		attributeType,
	);

	// Cache the result
	if (isCurrent()) metadataCache.setEntityAttributes(cacheKey, [attribute]);
	return attribute;
}

type EntityRelationships = {
	oneToMany: RelationshipMetadata[];
	manyToOne: RelationshipMetadata[];
	manyToMany: RelationshipMetadata[];
};

/**
 * An intersect entity's many-to-many relationship becomes a many-to-one join to each side
 * (planIntersectEntityJoins, #57): joining "through" the intersect entity from itself makes no
 * sense, and Dataverse gives it no many-to-one relationships for those attributes.
 */
async function withIntersectEntityJoins(
	logicalName: string,
	relationships: EntityRelationships,
): Promise<EntityRelationships> {
	const own = relationships.manyToMany.filter((r) => r.IntersectEntityName === logicalName);
	if (!own.length) return relationships;
	const targets = [
		...new Set(
			own
				.flatMap((r) => [r.Entity1LogicalName, r.Entity2LogicalName])
				.filter((e): e is string => !!e),
		),
	];
	const keys = new Map<string, string>();
	await Promise.all(
		targets.map(async (target) => {
			try {
				keys.set(target, (await loadEntityMetadata(target)).PrimaryIdAttribute);
			} catch {
				// No primary key, no join to that side
			}
		}),
	);
	const joins = planIntersectEntityJoins(logicalName, own as IntersectRelationship[], (entity) =>
		keys.get(entity),
	);
	return {
		oneToMany: relationships.oneToMany,
		manyToOne: [...relationships.manyToOne, ...joins],
		manyToMany: relationships.manyToMany.filter((r) => r.IntersectEntityName !== logicalName),
	};
}

/**
 * The relationships the pickers offer (#57): all of them, or only those Advanced Find shows while
 * "Advanced Find only" is on. Every relationship is fetched once and cached; an intersect entity
 * also gets a join to each side of its many-to-many relationship.
 * @param advancedFindOnly - Defaults to the current setting
 */
export async function loadEntityRelationships(
	logicalName: string,
	advancedFindOnly: boolean = metadataScope.advancedFindOnly,
): Promise<EntityRelationships> {
	const cacheKey = `${logicalName}__all`;
	let relationships = metadataCache.getEntityRelationships(cacheKey);
	if (!relationships) {
		const isCurrent = metadataCache.generationGuard();
		relationships = await withIntersectEntityJoins(
			logicalName,
			await pptbClient.getEntityRelationships(logicalName, false),
		);
		if (isCurrent()) metadataCache.setEntityRelationships(cacheKey, relationships);
	}
	const inScope = (r: RelationshipMetadata) => isRelationshipInScope(r, advancedFindOnly);
	return {
		oneToMany: relationships.oneToMany.filter(inScope),
		manyToOne: relationships.manyToOne.filter(inScope),
		manyToMany: relationships.manyToMany.filter(inScope),
	};
}

/**
 * Whether the entity has a hierarchical relationship (cached)
 */
export async function loadIsHierarchical(logicalName: string): Promise<boolean> {
	const cached = metadataCache.getEntityHierarchical(logicalName);
	if (cached !== undefined) return cached;
	const isCurrent = metadataCache.generationGuard();
	const isHierarchical = await pptbClient.getIsHierarchical(logicalName);
	if (isCurrent()) metadataCache.setEntityHierarchical(logicalName, isHierarchical);
	return isHierarchical;
}

/**
 * Clear all metadata cache
 */
export function clearMetadataCache(): void {
	metadataCache.clear();
}

/**
 * Clear cache for specific entity
 */
export function clearEntityCache(logicalName: string): void {
	metadataCache.clearEntity(logicalName);
}
