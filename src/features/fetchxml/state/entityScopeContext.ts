/**
 * The entity scope context (#280): what the scope chip and the entity pickers share. The provider is
 * EntityScopeProvider.tsx.
 */
import { createContext, useContext } from "react";
import type { EntityMetadata } from "../api/pptbClient";
import type { ScopeChipProps } from "../ui/Toolbar/ScopeChip";

export interface EntityScopeValue {
	/** The access check is running: no chip and no entities yet */
	accessLoading: boolean;
	/** No prvReadCustomization: no metadata, so no entities */
	noAccessMode: boolean;
	/** The chip's props; null while access is checked or without access */
	chip: ScopeChipProps | null;
	/** The entities the pickers offer (the scope, then Advanced Find only) */
	entities: readonly EntityMetadata[];
	entitiesLoading: boolean;
	entitiesError: string | null;
	/** All entities, or at least one solution chosen */
	hasScope: boolean;
	/** Change the query's root entity (#280): asks first when the query has content */
	changeEntity: (logicalName: string) => void;
}

export const EntityScopeContext = createContext<EntityScopeValue | null>(null);

/** For tests and stories: a fixed value */
export const EntityScopeContextProvider = EntityScopeContext.Provider;

/** Outside a provider (a component rendered on its own): nothing to pick, and no change */
const NO_SCOPE: EntityScopeValue = {
	accessLoading: false,
	noAccessMode: false,
	chip: null,
	entities: [],
	entitiesLoading: false,
	entitiesError: null,
	hasScope: true,
	changeEntity: () => {},
};

export function useEntityScope(): EntityScopeValue {
	return useContext(EntityScopeContext) ?? NO_SCOPE;
}

/** Why the pickers can't list entities right now, or how many they list (#279: says why) */
export function entityPickerHint(scope: EntityScopeValue): string {
	if (scope.accessLoading) return "Checking access permissions…";
	if (scope.noAccessMode)
		return "You don't have permission to read metadata (prvReadCustomization).";
	if (scope.entitiesLoading) return "Loading entities…";
	if (scope.entities.length > 0)
		return `${scope.entities.length.toLocaleString()} ${scope.entities.length === 1 ? "entity" : "entities"} in scope`;
	if (!scope.hasScope) return "Choose a scope to list entities";
	return scope.entitiesError
		? `Couldn't load the entities: ${scope.entitiesError}`
		: "No entities in this scope";
}

/** "Account", or the logical name when there's no display name */
export const entityDisplayName = (entity: EntityMetadata | undefined, logicalName: string) =>
	entity?.DisplayName?.UserLocalizedLabel?.Label || logicalName;
