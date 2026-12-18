/**
 * Metadata cache with promise memoization
 * Prevents duplicate API calls for the same entity
 */

import type {
	EntityMetadata,
	AttributeMetadata,
	RelationshipMetadata,
	Publisher,
	Solution,
	PublisherWithSolutions,
	ColumnCast,
	ColumnDetails,
} from "../api/pptbClient";
import { debugLog } from "../../../shared/utils/debug";
import { getOrderMetadataIssue, toAttributeTypeInfo } from "../model/attributeCapabilities";

interface CachedEntityData {
	metadata?: EntityMetadata;
	/** Has a hierarchical relationship (rowaggregate support, #90b) */
	isHierarchical?: boolean;
	attributes?: AttributeMetadata[];
	relationships?: {
		oneToMany: RelationshipMetadata[];
		manyToOne: RelationshipMetadata[];
		manyToMany: RelationshipMetadata[];
	};
}

interface CacheEntry<T> {
	data?: T;
	promise?: Promise<T>;
	timestamp: number;
}

class MetadataCache {
	private entities: Map<string, CacheEntry<CachedEntityData>> = new Map();
	private allEntitiesCache: CacheEntry<EntityMetadata[]> | null = null;
	private allEntityMetadataCache: CacheEntry<EntityMetadata[]> | null = null; // Global AF-valid entities
	private publishersCache: CacheEntry<Publisher[]> | null = null;
	private publishersWithSolutionsCache: CacheEntry<PublisherWithSolutions[]> | null = null;
	private solutionsCache: Map<string, CacheEntry<Solution[]>> = new Map(); // keyed by sorted publisher IDs
	private filteredEntitiesCache: Map<string, CacheEntry<EntityMetadata[]>> = new Map(); // keyed by sorted solution IDs
	private solutionComponentsCache: Map<string, CacheEntry<string[]>> = new Map(); // Entity names per solution ID
	private columnDetails: Map<string, CacheEntry<Map<string, ColumnDetails>>> = new Map(); // Per entity and cast (#97, #239)

	// Bumped by clear(). A request started before a clear (e.g. on the previous connection, #66)
	// must not write its answer into the cleared cache.
	private generation = 0;

	// Who shows entity names on screen: told when knownEntity may answer differently (#449)
	private nameListeners = new Set<() => void>();
	private namesVersion = 0;

	private namesChanged(): void {
		this.namesVersion++;
		for (const listener of this.nameListeners) listener();
	}

	/** For useSyncExternalStore (useKnownEntities) */
	subscribeNames = (listener: () => void): (() => void) => {
		this.nameListeners.add(listener);
		return () => void this.nameListeners.delete(listener);
	};
	getNamesVersion = (): number => this.namesVersion;

	// Cache TTL: 5 minutes
	private readonly TTL = 5 * 60 * 1000;

	/**
	 * Check if cache entry is stale
	 */
	private isStale(timestamp: number): boolean {
		return Date.now() - timestamp > this.TTL;
	}

	/**
	 * Get or create entity cache entry
	 */
	private getEntityEntry(logicalName: string): CacheEntry<CachedEntityData> {
		if (!this.entities.has(logicalName)) {
			this.entities.set(logicalName, {
				data: {},
				timestamp: Date.now(),
			});
		}
		return this.entities.get(logicalName)!;
	}

	/**
	 * Get all entities from cache
	 */
	getAllEntities(): EntityMetadata[] | undefined {
		if (!this.allEntitiesCache || this.isStale(this.allEntitiesCache.timestamp)) {
			return undefined;
		}
		return this.allEntitiesCache.data;
	}

	/**
	 * Set all entities in cache
	 */
	setAllEntities(entities: EntityMetadata[]): void {
		this.allEntitiesCache = {
			data: entities,
			timestamp: Date.now(),
		};
	}

	/**
	 * Get in-flight promise for all entities
	 */
	getAllEntitiesPromise(): Promise<EntityMetadata[]> | undefined {
		return this.allEntitiesCache?.promise;
	}

	/**
	 * Set in-flight promise for all entities
	 */
	setAllEntitiesPromise(promise: Promise<EntityMetadata[]>): void {
		if (!this.allEntitiesCache) {
			this.allEntitiesCache = { timestamp: Date.now() };
		}
		this.allEntitiesCache.promise = promise;
	}

	/**
	 * Clear in-flight promise for all entities
	 */
	clearAllEntitiesPromise(): void {
		if (this.allEntitiesCache) {
			this.allEntitiesCache.promise = undefined;
		}
	}

	/**
	 * Get global entity metadata cache (all AF-valid entities)
	 */
	getAllEntityMetadata(): EntityMetadata[] | undefined {
		if (!this.allEntityMetadataCache || this.isStale(this.allEntityMetadataCache.timestamp)) {
			return undefined;
		}
		return this.allEntityMetadataCache.data;
	}

	/**
	 * Set global entity metadata cache
	 */
	setAllEntityMetadata(entities: EntityMetadata[]): void {
		this.allEntityMetadataCache = {
			data: entities,
			timestamp: Date.now(),
		};
		this.namesChanged();
		debugLog(
			"metadataAPI",
			"[Cache] Global entity metadata cached:",
			entities.length,
			"entities",
		);
	}

	/**
	 * Get in-flight promise for global entity metadata
	 */
	getAllEntityMetadataPromise(): Promise<EntityMetadata[]> | undefined {
		return this.allEntityMetadataCache?.promise;
	}

	/**
	 * Set in-flight promise for global entity metadata
	 */
	setAllEntityMetadataPromise(promise: Promise<EntityMetadata[]>): void {
		if (!this.allEntityMetadataCache) {
			this.allEntityMetadataCache = { timestamp: Date.now() };
		}
		this.allEntityMetadataCache.promise = promise;
	}

	/**
	 * Clear in-flight promise for global entity metadata
	 */
	clearAllEntityMetadataPromise(): void {
		if (this.allEntityMetadataCache) {
			this.allEntityMetadataCache.promise = undefined;
		}
	}

	/**
	 * Get entity metadata from cache
	 */
	getEntityMetadata(logicalName: string): EntityMetadata | undefined {
		const entry = this.entities.get(logicalName);
		if (!entry || this.isStale(entry.timestamp)) {
			return undefined;
		}
		return entry.data?.metadata;
	}

	/**
	 * What's known about an entity, however old: for names and labels on screen (#449). The other
	 * getters return nothing once an entry is stale, so a loader reads it again; a render that used
	 * them fell back to logical names after 5 minutes, as nothing asked for a reload. clear() still
	 * drops it, so a connection change never shows another environment's names.
	 */
	knownEntity(logicalName: string): EntityMetadata | undefined {
		const entry = this.entities.get(logicalName);
		const list = this.allEntityMetadataCache;
		const own = entry?.data?.metadata;
		const listed = list?.data?.find((e) => e.LogicalName === logicalName);
		// The one read last, so a name changed in Dataverse shows the same everywhere
		if (own && listed) return list!.timestamp > entry!.timestamp ? listed : own;
		return own ?? listed;
	}

	/** What's known about an entity's attributes, however old: for labels, as knownEntity (#449) */
	knownEntityAttributes(cacheKey: string): AttributeMetadata[] | undefined {
		return this.entities.get(cacheKey)?.data?.attributes;
	}

	/**
	 * Set entity metadata in cache
	 */
	setEntityMetadata(logicalName: string, metadata: EntityMetadata): void {
		const entry = this.getEntityEntry(logicalName);
		if (!entry.data) entry.data = {};
		entry.data.metadata = metadata;
		entry.timestamp = Date.now();
		this.namesChanged();
	}

	/**
	 * Get / set whether the entity has a hierarchical relationship
	 */
	getEntityHierarchical(logicalName: string): boolean | undefined {
		const entry = this.entities.get(logicalName);
		if (!entry || this.isStale(entry.timestamp)) {
			return undefined;
		}
		return entry.data?.isHierarchical;
	}

	setEntityHierarchical(logicalName: string, isHierarchical: boolean): void {
		const entry = this.getEntityEntry(logicalName);
		if (!entry.data) entry.data = {};
		entry.data.isHierarchical = isHierarchical;
	}

	/**
	 * Get entity attributes from cache
	 */
	getEntityAttributes(logicalName: string): AttributeMetadata[] | undefined {
		const entry = this.entities.get(logicalName);
		if (!entry || this.isStale(entry.timestamp)) {
			return undefined;
		}
		return entry.data?.attributes;
	}

	/**
	 * Set entity attributes in cache
	 */
	setEntityAttributes(logicalName: string, attributes: AttributeMetadata[]): void {
		const entry = this.getEntityEntry(logicalName);
		if (!entry.data) entry.data = {};
		entry.data.attributes = attributes;
		entry.timestamp = Date.now();
	}

	/**
	 * Get entity relationships from cache
	 */
	getEntityRelationships(logicalName: string):
		| {
				oneToMany: RelationshipMetadata[];
				manyToOne: RelationshipMetadata[];
				manyToMany: RelationshipMetadata[];
		  }
		| undefined {
		const entry = this.entities.get(logicalName);
		if (!entry || this.isStale(entry.timestamp)) {
			return undefined;
		}
		return entry.data?.relationships;
	}

	/**
	 * Set entity relationships in cache
	 */
	setEntityRelationships(
		logicalName: string,
		relationships: {
			oneToMany: RelationshipMetadata[];
			manyToOne: RelationshipMetadata[];
			manyToMany: RelationshipMetadata[];
		},
	): void {
		const entry = this.getEntityEntry(logicalName);
		if (!entry.data) entry.data = {};
		entry.data.relationships = relationships;
		entry.timestamp = Date.now();
	}

	/**
	 * Check if there's an in-flight request for entity attributes
	 */
	getAttributesPromise(logicalName: string): Promise<AttributeMetadata[]> | undefined {
		const entry = this.entities.get(logicalName);
		return entry?.promise as Promise<AttributeMetadata[]> | undefined;
	}

	/**
	 * Set in-flight promise for entity attributes
	 */
	setAttributesPromise(logicalName: string, promise: Promise<AttributeMetadata[]>): void {
		const entry = this.getEntityEntry(logicalName);
		entry.promise = promise as Promise<CachedEntityData>;
	}

	/**
	 * Clear in-flight promise for entity attributes
	 */
	clearAttributesPromise(logicalName: string): void {
		const entry = this.entities.get(logicalName);
		if (entry) {
			entry.promise = undefined;
		}
	}

	/**
	 * What a type cast adds about an entity's columns of that type: MaxLength (#97), formats (#239).
	 * Undefined when it isn't cached or is stale.
	 */
	getColumnDetails(
		logicalName: string,
		cast: ColumnCast,
	): Map<string, ColumnDetails> | undefined {
		const entry = this.columnDetails.get(`${logicalName}/${cast}`);
		if (!entry || this.isStale(entry.timestamp)) return undefined;
		return entry.data;
	}

	/** Also ends the cast's in-flight request */
	setColumnDetails(
		logicalName: string,
		cast: ColumnCast,
		details: Map<string, ColumnDetails>,
	): void {
		this.columnDetails.set(`${logicalName}/${cast}`, {
			data: details,
			timestamp: Date.now(),
		});
	}

	/** In-flight request for a cast of an entity's columns */
	getColumnDetailsPromise(
		logicalName: string,
		cast: ColumnCast,
	): Promise<Map<string, ColumnDetails>> | undefined {
		return this.columnDetails.get(`${logicalName}/${cast}`)?.promise;
	}

	setColumnDetailsPromise(
		logicalName: string,
		cast: ColumnCast,
		promise: Promise<Map<string, ColumnDetails>>,
	): void {
		this.columnDetails.set(`${logicalName}/${cast}`, { promise, timestamp: Date.now() });
	}

	/** After a failed request, so the next one asks again */
	clearColumnDetailsPromise(logicalName: string, cast: ColumnCast): void {
		this.columnDetails.delete(`${logicalName}/${cast}`);
	}

	/**
	 * Call before starting a request; the returned check says whether the cache hasn't been
	 * cleared since, i.e. whether the answer may still be cached.
	 */
	generationGuard(): () => boolean {
		const started = this.generation;
		return () => this.generation === started;
	}

	/**
	 * Clear all cache, including in-flight request promises (#66: everything here belongs to one
	 * connection)
	 */
	clear(): void {
		this.generation++;
		this.entities.clear();
		this.columnDetails.clear();
		this.allEntitiesCache = null;
		this.allEntityMetadataCache = null;
		this.publishersCache = null;
		this.publishersWithSolutionsCache = null;
		this.solutionsCache.clear();
		this.filteredEntitiesCache.clear();
		this.solutionComponentsCache.clear();
		this.namesChanged();
	}

	/**
	 * Clear cache for specific entity
	 */
	clearEntity(logicalName: string): void {
		this.entities.delete(logicalName);
		for (const key of [...this.columnDetails.keys()])
			if (key.startsWith(`${logicalName}/`)) this.columnDetails.delete(key);
	}

	/**
	 * Get publishers from cache
	 */
	getPublishers(): Publisher[] | undefined {
		if (!this.publishersCache || this.isStale(this.publishersCache.timestamp)) {
			return undefined;
		}
		return this.publishersCache.data;
	}

	/**
	 * Set publishers in cache
	 */
	setPublishers(publishers: Publisher[]): void {
		this.publishersCache = {
			data: publishers,
			timestamp: Date.now(),
		};
	}

	/**
	 * Get publishers with solutions from cache (combined response)
	 */
	getPublishersWithSolutions(): PublisherWithSolutions[] | undefined {
		if (
			!this.publishersWithSolutionsCache ||
			this.isStale(this.publishersWithSolutionsCache.timestamp)
		) {
			return undefined;
		}
		return this.publishersWithSolutionsCache.data;
	}

	/**
	 * Set publishers with solutions in cache (combined response)
	 */
	setPublishersWithSolutions(publishersWithSolutions: PublisherWithSolutions[]): void {
		this.publishersWithSolutionsCache = {
			data: publishersWithSolutions,
			timestamp: Date.now(),
		};
	}

	/**
	 * Get solutions from cache by publisher IDs
	 */
	getSolutions(publisherIds: string[]): Solution[] | undefined {
		const key = publisherIds.sort().join(",");
		const entry = this.solutionsCache.get(key);
		if (!entry || this.isStale(entry.timestamp)) {
			return undefined;
		}
		return entry.data;
	}

	/**
	 * Set solutions in cache by publisher IDs
	 */
	setSolutions(publisherIds: string[], solutions: Solution[]): void {
		const key = publisherIds.sort().join(",");
		this.solutionsCache.set(key, {
			data: solutions,
			timestamp: Date.now(),
		});
	}

	/**
	 * Get filtered entities from cache by solution IDs
	 */
	getFilteredEntities(solutionIds: string[]): EntityMetadata[] | undefined {
		const key = solutionIds.sort().join(",");
		const entry = this.filteredEntitiesCache.get(key);
		if (!entry || this.isStale(entry.timestamp)) {
			return undefined;
		}
		return entry.data;
	}

	/**
	 * Set filtered entities in cache by solution IDs
	 */
	setFilteredEntities(solutionIds: string[], entities: EntityMetadata[]): void {
		const key = solutionIds.sort().join(",");
		this.filteredEntitiesCache.set(key, {
			data: entities,
			timestamp: Date.now(),
		});
	}

	/**
	 * Get solution components (entity names) from cache by solution ID
	 */
	getSolutionComponents(solutionId: string): string[] | undefined {
		const entry = this.solutionComponentsCache.get(solutionId);
		if (!entry || this.isStale(entry.timestamp)) {
			return undefined;
		}
		return entry.data;
	}

	/**
	 * Set solution components (entity names) in cache by solution ID
	 */
	setSolutionComponents(solutionId: string, entityNames: string[]): void {
		this.solutionComponentsCache.set(solutionId, {
			data: entityNames,
			timestamp: Date.now(),
		});
		debugLog("metadataAPI", "[Cache] Solution components cached:", {
			solutionId,
			entityCount: entityNames.length,
		});
	}
}

// Singleton instance
export const metadataCache = new MetadataCache();

/** An entity's display name, once its metadata has loaded, however long ago (#280, #449) */
export const entityDisplayNameOf = (logicalName: string): string | undefined =>
	metadataCache.knownEntity(logicalName)?.DisplayName?.UserLocalizedLabel?.Label || undefined;

/** Why Dataverse can't sort by an attribute, once its type has loaded (#282) */
export const sortIssueOf = (entityName: string, attributeName: string): string | undefined => {
	const attribute = metadataCache
		.knownEntityAttributes(entityName)
		?.find((a) => a.LogicalName === attributeName);
	return getOrderMetadataIssue(attribute && toAttributeTypeInfo(attribute));
};
