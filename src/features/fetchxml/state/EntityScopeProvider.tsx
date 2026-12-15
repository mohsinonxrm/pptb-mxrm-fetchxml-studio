/**
 * The entity scope and the entities it lists, shared by the scope chip in the pane bar (#281) and the
 * entity pickers (#280: the tree's root, the root's properties, the first-run picker). The hooks
 * behind it keep local state, so they run once here, above the builder pane, instead of in each
 * picker. Moved from EntitySelector, which #280 removes.
 *
 * The publisher / solution selection only filters the pickers: the query is never cleared, and an
 * entity outside the selection shows by its logical name (#57). The selection is remembered per
 * environment (#25).
 */
import { useCallback, useEffect, useMemo, useState, type ReactNode } from "react";
import { useAccessMode } from "../../../shared/hooks/useAccessMode";
import { usePublisherFilter } from "../../../shared/hooks/usePublisherFilter";
import { useSolutionFilter } from "../../../shared/hooks/useSolutionFilter";
import { useLazyMetadata } from "../../../shared/hooks/useLazyMetadata";
import { useRememberedScope } from "../../../shared/hooks/useRememberedScope";
import { useScopeTip } from "../../../shared/hooks/useScopeTip";
import type { EntityScopeMode } from "../model/displaySettings";
import type { RememberedScope } from "../model/scopeSelection";
import { isEntityInScope } from "./metadataScope";
import type { EntityMetadata } from "../api/pptbClient";
import type { ScopeChipProps } from "../ui/Toolbar/ScopeChip";
import { EntityScopeContext, type EntityScopeValue } from "./entityScopeContext";

interface EntityScopeProviderProps {
	/** User-preferred entity scope mode (clamped to the privilege ceiling here) */
	entityScopeMode: EntityScopeMode;
	onEntityScopeModeChange: (mode: EntityScopeMode) => void;
	/** Limit entities and attributes to Advanced Find–eligible ones */
	advancedFindOnly: boolean;
	onAdvancedFindOnlyChange: (value: boolean) => void;
	changeEntity: (logicalName: string) => void;
	children?: ReactNode;
}

const NO_ENTITIES: readonly EntityMetadata[] = [];

export function EntityScopeProvider({
	entityScopeMode,
	onEntityScopeModeChange,
	advancedFindOnly,
	onAdvancedFindOnlyChange,
	changeEntity,
	children,
}: EntityScopeProviderProps) {
	const { accessSummary, loading: accessLoading, noAccessMode } = useAccessMode();

	// Effective scope mode: user preference clamped to privilege ceiling
	const effectiveScopeMode = useMemo((): EntityScopeMode => {
		if (accessLoading || noAccessMode || !accessSummary) return "all";
		if (entityScopeMode === "publisher-solution" && accessSummary.fullFilterMode)
			return "publisher-solution";
		if (
			entityScopeMode !== "all" &&
			(accessSummary.fullFilterMode || accessSummary.solutionsOnlyMode)
		)
			return "solution-only";
		return "all";
	}, [entityScopeMode, accessSummary, accessLoading, noAccessMode]);

	// Full filter mode (Publisher → Solution → Entity)
	const publisherFilter = usePublisherFilter();
	// Solutions-only mode (Solution → Entity)
	const solutionFilter = useSolutionFilter();

	// All entities (always fetches everything; Advanced Find only filters locally)
	const { loadEntities } = useLazyMetadata();
	const [allEntities, setAllEntities] = useState<EntityMetadata[]>([]);
	const [allEntitiesLoading, setAllEntitiesLoading] = useState(false);
	// A failed load says so in the pickers, instead of "No entities found" (#280 review)
	const [allEntitiesError, setAllEntitiesError] = useState<string | null>(null);
	useEffect(() => {
		if (effectiveScopeMode !== "all") return;
		setAllEntitiesLoading(true);
		setAllEntitiesError(null);
		loadEntities()
			.then((entities) => setAllEntities(entities))
			.catch((err) => {
				console.error("Failed to load entities:", err);
				setAllEntitiesError(err instanceof Error ? err.message : String(err));
			})
			.finally(() => setAllEntitiesLoading(false));
	}, [effectiveScopeMode, loadEntities]);

	// Advanced Find only is a local filter in every scope, so toggling it is instant (#57)
	// Only the active source counts: an inactive filter's list can be a new array on every render,
	// which made the pickers rebuild ~2,000 options and reset what was typed (PPTB check)
	const sourceEntities =
		effectiveScopeMode === "publisher-solution"
			? publisherFilter.entities
			: effectiveScopeMode === "solution-only"
				? solutionFilter.entities
				: allEntities;
	const entities = useMemo(
		() =>
			advancedFindOnly
				? sourceEntities.filter((e) => isEntityInScope(e, advancedFindOnly))
				: sourceEntities,
		[advancedFindOnly, sourceEntities],
	);

	const currentSolutions =
		effectiveScopeMode === "publisher-solution"
			? publisherFilter.solutions
			: solutionFilter.solutions;
	const currentSelectedSolutionIds =
		effectiveScopeMode === "publisher-solution"
			? publisherFilter.selectedSolutionIds
			: solutionFilter.selectedSolutionIds;

	const onSolutionsChange = useCallback(
		(ids: string[]) => {
			if (effectiveScopeMode === "publisher-solution")
				publisherFilter.updateSelectedSolutions(ids);
			else if (effectiveScopeMode === "solution-only")
				solutionFilter.updateSelectedSolutions(ids);
		},
		[effectiveScopeMode, publisherFilter, solutionFilter],
	);

	// Remember the publisher / solution selection for this environment (#25)
	const {
		publishersWithSolutions,
		updateSelectedPublishers,
		updateSelectedSolutions: updatePublisherSolutions,
	} = publisherFilter;
	const { updateSelectedSolutions: updateOnlySolutions } = solutionFilter;
	const availablePublisherIds = useMemo(
		() => publishersWithSolutions.map((p) => p.publisher.publisherid),
		[publishersWithSolutions],
	);
	const availableSolutionIds = useCallback(
		(publisherIds: string[]) =>
			effectiveScopeMode === "publisher-solution"
				? publishersWithSolutions
						.filter((p) => publisherIds.includes(p.publisher.publisherid))
						.flatMap((p) => p.solutions.map((s) => s.solutionid))
				: solutionFilter.solutions.map((s) => s.solutionid),
		[effectiveScopeMode, publishersWithSolutions, solutionFilter.solutions],
	);
	const applyRememberedScope = useCallback(
		(scope: RememberedScope) => {
			if (effectiveScopeMode === "publisher-solution") {
				updateSelectedPublishers(scope.publisherIds);
				updatePublisherSolutions(scope.solutionIds);
			} else {
				updateOnlySolutions(scope.solutionIds);
			}
		},
		[
			effectiveScopeMode,
			updateSelectedPublishers,
			updatePublisherSolutions,
			updateOnlySolutions,
		],
	);
	const rememberedScope = useRememberedScope({
		mode: accessLoading ? null : effectiveScopeMode,
		ready:
			effectiveScopeMode === "publisher-solution"
				? publisherFilter.publishersLoaded
				: solutionFilter.solutionsLoaded,
		availablePublisherIds,
		availableSolutionIds,
		publisherIds: publisherFilter.selectedPublisherIds,
		solutionIds: currentSelectedSolutionIds,
		apply: applyRememberedScope,
	});

	// The privilege ceiling for the entity source (#227)
	const canUsePublisherSolution = !accessSummary || accessSummary.fullFilterMode;
	const canUseSolutionOnly =
		!accessSummary || accessSummary.fullFilterMode || accessSummary.solutionsOnlyMode;

	// First-run tip (#227): no scope yet, after any remembered one was restored, once per environment
	const scopeTip = useScopeTip();
	const listsReady =
		effectiveScopeMode === "publisher-solution"
			? publisherFilter.publishersLoaded
			: effectiveScopeMode === "solution-only"
				? solutionFilter.solutionsLoaded
				: true;
	const hasScope = effectiveScopeMode === "all" || currentSelectedSolutionIds.length > 0;
	const showScopeTip =
		scopeTip.ready &&
		!scopeTip.dismissed &&
		rememberedScope.restored &&
		listsReady &&
		!hasScope;

	const entitiesLoading =
		effectiveScopeMode === "publisher-solution"
			? publisherFilter.entitiesLoading
			: effectiveScopeMode === "solution-only"
				? solutionFilter.entitiesLoading
				: allEntitiesLoading;
	const entitiesError =
		(effectiveScopeMode === "publisher-solution"
			? publisherFilter.entitiesError
			: effectiveScopeMode === "solution-only"
				? solutionFilter.entitiesError
				: allEntitiesError) ?? null;

	const chip: ScopeChipProps | null =
		accessLoading || noAccessMode
			? null
			: {
					mode: effectiveScopeMode,
					onModeChange: onEntityScopeModeChange,
					canUsePublisherSolution,
					canUseSolutionOnly,
					publishers: publisherFilter.publishers,
					selectedPublisherIds: publisherFilter.selectedPublisherIds,
					publishersLoading: publisherFilter.publishersLoading,
					publishersError: publisherFilter.publishersError,
					onPublishersChange: publisherFilter.updateSelectedPublishers,
					solutions: currentSolutions,
					selectedSolutionIds: currentSelectedSolutionIds,
					solutionsLoading:
						effectiveScopeMode === "solution-only" && solutionFilter.solutionsLoading,
					solutionsError:
						effectiveScopeMode === "solution-only"
							? solutionFilter.solutionsError
							: null,
					onSolutionsChange,
					advancedFindOnly,
					onAdvancedFindOnlyChange,
					showTip: showScopeTip,
					onTipDismiss: scopeTip.dismiss,
				};

	const value: EntityScopeValue = {
		accessLoading,
		noAccessMode,
		chip,
		// The same empty list each time, so the pickers don't reset what's typed while access is checked
		entities: accessLoading || noAccessMode ? NO_ENTITIES : entities,
		entitiesLoading: !accessLoading && !noAccessMode && entitiesLoading,
		entitiesError,
		hasScope,
		changeEntity,
	};
	return <EntityScopeContext.Provider value={value}>{children}</EntityScopeContext.Provider>;
}
