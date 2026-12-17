/**
 * The builder's reducer and state (moved from builderStore.tsx for #192, so the undo history can
 * wrap it and tests can use it directly). Pure: node IDs come from `generateId`, a module counter.
 */

import type {
	FetchNode,
	EntityNode,
	AttributeNode,
	AllAttributesNode,
	OrderNode,
	FilterNode,
	ConditionNode,
	LinkEntityNode,
	NodeId,
} from "../model/nodes";
import type { LayoutXmlConfig } from "../model/layoutxml";
import {
	generateLayoutFromFetchXml,
	mergeLayoutWithFetchXml,
	updateColumnWidth as updateLayoutColumnWidth,
	reorderColumns as reorderLayoutColumns,
	parseLayoutXml,
} from "../model/layoutxml";
import type { SortPlan } from "../model/queryColumns";
import { collectTakenAliases, generateUniqueAlias } from "../model/aliasUtils";
import {
	addColumnFilter,
	addConditionBesideColumnFilters,
	columnFilterConditions,
	clearColumnFilters,
	relocateColumnFilterGroup,
	relocateColumnFilterWrapper,
	removeColumnFilter,
	type NewCondition,
} from "../model/columnFilters";
import { duplicateNode, filterOnAttribute } from "../model/treeCommands";
import { planMove, type Place } from "../model/treeMove";

// Temporary ID generator
let idCounter = 0;
export const generateId = (): string => `node_${++idCounter}`;

export type SelectedNode =
	| FetchNode
	| EntityNode
	| AttributeNode
	| AllAttributesNode
	| OrderNode
	| FilterNode
	| ConditionNode
	| LinkEntityNode
	| null;

/**
 * Information about a loaded view for execution optimization
 * Used to determine if the view can be executed via savedQuery/userQuery
 */
export interface LoadedViewState {
	/** View ID (savedqueryid or userqueryid) */
	id: string;
	/** View type for determining execution method */
	type: "system" | "personal";
	/**
	 * The view's FetchXML as generated from the tree (generateFetchXml), compared with the query
	 * about to run to decide whether the view runs by its ID (savedViews.ts isUnmodifiedView, #93)
	 */
	originalFetchXml: string;
	/** Entity set name for the execution URL */
	entitySetName: string;
	/** View name for display purposes */
	name: string;
	/** The view's querytype (0 = public view); overwriting a view keeps it (#93) */
	queryType?: number;
	/** System views: false when the iscustomizable managed property doesn't allow updates (#93) */
	isCustomizable?: boolean;
	/** The view's description, pre-filled when it's overwritten (#142) */
	description?: string;
	/** System views: the default view of its query type (isdefault, #142) */
	isDefault?: boolean;
	/** System views: managed (ismanaged) and its solution, for the overwrite warning (#142) */
	isManaged?: boolean;
	solutionId?: string;
	/** Personal views: the owner, for views shared with the user (#142) */
	ownerId?: string;
	ownerName?: string;
}

/**
 * The view the query is (#278): its name for the app bar, and what it was when loaded or last saved,
 * to tell whether it has unsaved changes (viewDirty.ts). Unlike loadedView, edits keep it: the view
 * is still the one being changed. A new entity or New clears it.
 */
export interface ViewIdentity {
	name: string;
	/**
	 * The view's details as loaded or saved (id, type, owner, customizable…): what Save overwrites
	 * (#278 PR 3). Kept across edits, unlike loadedView, which only means "unchanged, run by ID".
	 */
	view: LoadedViewState;
	/** The view's FetchXML when loaded or saved, in generated form */
	baselineFetchXml: string;
	/** The view's LayoutXML when loaded or saved; null when it had none */
	baselineLayoutXml: string | null;
}

export interface BuilderState {
	fetchQuery: FetchNode | null;
	selectedNodeId: NodeId | null;
	selectedNode: SelectedNode;
	/** Bumped by revealNode so the tree re-expands and scrolls to the node even if it is already selected */
	revealSeq: number;
	/** Loaded view info - null if query was not loaded from a view or has been modified */
	loadedView: LoadedViewState | null;
	/** The view the query is, kept across edits (#278); null for a query that isn't a view */
	viewIdentity: ViewIdentity | null;
	/** Column layout configuration - generated from FetchXML or loaded from view */
	columnConfig: LayoutXmlConfig | null;
	/** Track if layout needs regeneration due to FetchXML changes */
	layoutNeedsSync: boolean;
	/** When enabled, execution fetches all pages of results progressively */
	retrieveAllRecords: boolean;
	/** The <filter> holding the results grid's column filters, if any (#23, columnFilters.ts) */
	columnFilterId: NodeId | null;
	/** The "and" filter the column filters wrapped around an "or" root filter, to unwrap it later */
	columnFilterWrapperId: NodeId | null;
}

export type BuilderAction =
	| { type: "SET_ENTITY"; entityName: string }
	| { type: "SELECT_NODE"; nodeId: NodeId }
	| { type: "REVEAL_NODE"; nodeId: NodeId }
	| { type: "ADD_ATTRIBUTE"; parentId: NodeId }
	| { type: "ADD_ATTRIBUTE_BY_NAME"; parentId: NodeId; attributeName: string }
	| { type: "UPDATE_ATTRIBUTES"; parentId: NodeId; attributeNames: string[] }
	| { type: "ADD_ALL_ATTRIBUTES"; parentId: NodeId }
	| {
			type: "ADD_ORDER";
			parentId: NodeId;
			attribute?: string;
			alias?: string;
			entityname?: string;
	  }
	/** A copy right after the original (#282), by duplicateNode */
	| { type: "DUPLICATE_NODE"; nodeId: NodeId }
	/** `stepped`: Alt+Up / Alt+Down, where steps close together are one undo step (#213) */
	| { type: "MOVE_NODE"; nodeId: NodeId; place: Place; stepped?: boolean }
	/** A condition on the attribute in its entity's filter (#282), by filterOnAttribute */
	| { type: "FILTER_ON_ATTRIBUTE"; attributeId: NodeId }
	| { type: "ADD_FILTER"; parentId: NodeId }
	| { type: "ADD_SUBFILTER"; filterId: NodeId }
	| { type: "ADD_CONDITION"; filterId: NodeId }
	| { type: "ADD_LINK_ENTITY"; parentId: NodeId }
	| {
			type: "ADD_LINK_ENTITY_WITH_CONFIG";
			id: NodeId;
			parentId: NodeId;
			name: string;
			from: string;
			to: string;
			linkType: "inner" | "outer";
			relationshipType?: "N1" | "1N" | "NN";
	  }
	| { type: "REMOVE_NODE"; nodeId: NodeId }
	| { type: "UPDATE_NODE"; nodeId: NodeId; updates: Record<string, unknown> }
	| { type: "NEW_QUERY" }
	| {
			type: "LOAD_FETCHXML";
			fetchNode: FetchNode;
			/** Keep the current column layout and merge new attributes into it (editor sync, #102) */
			preserveLayout?: boolean;
	  }
	| { type: "LOAD_VIEW"; fetchNode: FetchNode; viewInfo: LoadedViewState; layoutXml?: string }
	| { type: "CLEAR_LOADED_VIEW" }
	| {
			type: "SET_LOADED_VIEW";
			viewInfo: LoadedViewState;
			/** The LayoutXML that was saved, the view's baseline for unsaved changes (#278) */
			layoutXml?: string;
	  }
	| { type: "SET_COLUMN_CONFIG"; config: LayoutXmlConfig }
	| { type: "UPDATE_COLUMN_WIDTH"; columnName: string; width: number }
	| { type: "REORDER_COLUMNS"; fromIndex: number; toIndex: number }
	| {
			type: "SYNC_LAYOUT_WITH_FETCHXML";
			attributeTypeMap?: Map<string, string>;
			primaryIdAttribute?: string;
	  }
	| {
			type: "SET_SORT";
			plan: SortPlan;
			descending: boolean;
			isMultiSort: boolean;
	  }
	| { type: "SET_RETRIEVE_ALL_RECORDS"; enabled: boolean }
	| { type: "ADD_COLUMN_FILTER"; condition: NewCondition }
	| { type: "REMOVE_COLUMN_FILTER"; conditionId: NodeId }
	| { type: "CLEAR_COLUMN_FILTERS" };

export const initialState: BuilderState = {
	fetchQuery: null,
	selectedNodeId: null,
	selectedNode: null,
	revealSeq: 0,
	loadedView: null,
	viewIdentity: null,
	columnConfig: null,
	layoutNeedsSync: false,
	retrieveAllRecords: false,
	columnFilterId: null,
	columnFilterWrapperId: null,
};

/** State with a changed query from the results grid's column filters: selection kept if still there */
function withColumnFilterQuery(
	state: BuilderState,
	fetchQuery: FetchNode,
	columnFilterId: NodeId | null,
	columnFilterWrapperId: NodeId | null,
): BuilderState {
	const selectedNode = state.selectedNodeId
		? findNodeById(fetchQuery, state.selectedNodeId)
		: null;
	return {
		...state,
		fetchQuery,
		columnFilterId,
		columnFilterWrapperId: columnFilterId ? columnFilterWrapperId : null,
		selectedNodeId: selectedNode ? state.selectedNodeId : fetchQuery.entity.id,
		selectedNode: selectedNode ?? fetchQuery.entity,
		loadedView: null, // Query modified
	};
}

/**
 * The selection in a changed query (#283 review): the selected node's copy in the new tree, so what
 * acts on the selection (Properties, the tree toolbar's Add and Delete) never sees the old copy.
 * A selected node the change removed is no longer selected, as after a delete; with `toRoot`, the
 * root entity is selected instead, as after the results grid's column filters.
 */
function reselect(
	state: BuilderState,
	fetchQuery: FetchNode,
	toRoot = false,
): Pick<BuilderState, "selectedNodeId" | "selectedNode"> {
	const selectedNode = state.selectedNodeId
		? findNodeById(fetchQuery, state.selectedNodeId)
		: null;
	if (selectedNode) return { selectedNodeId: state.selectedNodeId, selectedNode };
	if (toRoot && state.selectedNodeId)
		return { selectedNodeId: fetchQuery.entity.id, selectedNode: fetchQuery.entity };
	return { selectedNodeId: null, selectedNode: null };
}

// Helper to find node by ID in the tree
export function findNodeById(node: unknown, targetId: NodeId): SelectedNode {
	if (!node || typeof node !== "object") return null;

	const n = node as Record<string, unknown>;
	if (n.id === targetId) return node as SelectedNode;

	// Search in arrays
	const arrayProps = ["attributes", "orders", "filters", "conditions", "subfilters", "links"];
	for (const prop of arrayProps) {
		if (Array.isArray(n[prop])) {
			for (const item of n[prop]) {
				const found = findNodeById(item, targetId);
				if (found) return found;
			}
		}
	}

	// Search in nested objects
	if (n.entity) {
		const found = findNodeById(n.entity, targetId);
		if (found) return found;
	}

	if (n.allAttributes) {
		const found = findNodeById(n.allAttributes, targetId);
		if (found) return found;
	}

	return null;
}

// Helper to update a node in the tree immutably
function updateNodeInTree<T extends { id: NodeId }>(
	node: T,
	targetId: NodeId,
	updater: (node: unknown) => unknown,
): T {
	// If this is the target node, apply the updater
	if (node.id === targetId) {
		return updater(node) as T;
	}

	// Clone the node
	const updated = { ...node } as Record<string, unknown>;
	let changed = false;

	// Update arrays
	const arrayProps = ["attributes", "orders", "filters", "conditions", "subfilters", "links"];
	for (const prop of arrayProps) {
		const value = (node as Record<string, unknown>)[prop];
		if (Array.isArray(value)) {
			const updatedArray = (value as Array<{ id: NodeId }>).map((item) => {
				const result = updateNodeInTree(item, targetId, updater);
				if (result !== item) changed = true;
				return result;
			});
			if (changed) {
				updated[prop] = updatedArray;
			}
		}
	}

	// Update nested objects
	const nodeRecord = node as Record<string, unknown>;
	if (nodeRecord.entity) {
		const updatedEntity = updateNodeInTree(nodeRecord.entity as EntityNode, targetId, updater);
		if (updatedEntity !== nodeRecord.entity) {
			updated.entity = updatedEntity;
			changed = true;
		}
	}

	if (nodeRecord.allAttributes) {
		const updatedAllAttrs = updateNodeInTree(
			nodeRecord.allAttributes as AllAttributesNode,
			targetId,
			updater,
		);
		if (updatedAllAttrs !== nodeRecord.allAttributes) {
			updated.allAttributes = updatedAllAttrs;
			changed = true;
		}
	}

	return (changed ? updated : node) as T;
}

// Helper to remove a node from the tree immutably
function removeNodeFromTree<T extends { id: NodeId }>(node: T, targetId: NodeId): T | null {
	const nodeRecord = node as Record<string, unknown>;

	// Can't remove the root fetch node or its entity
	if (node.id === targetId && (nodeRecord.type === "fetch" || nodeRecord.type === "entity")) {
		return node;
	}

	// Clone the node
	const updated = { ...node } as Record<string, unknown>;
	let changed = false;

	// Remove from arrays
	const arrayProps = ["attributes", "orders", "filters", "conditions", "subfilters", "links"];
	for (const prop of arrayProps) {
		const value = nodeRecord[prop];
		if (Array.isArray(value)) {
			const filteredArray = (value as Array<{ id: NodeId }>)
				.filter((item) => item.id !== targetId)
				.map((item) => removeNodeFromTree(item, targetId))
				.filter((item) => item !== null) as Array<{ id: NodeId }>;

			// Check if anything changed (length or nested changes)
			if (
				filteredArray.length !== value.length ||
				filteredArray.some((item, i) => item !== value[i])
			) {
				updated[prop] = filteredArray;
				changed = true;
			}
		}
	}

	// Remove from nested objects
	if (nodeRecord.entity) {
		const updatedEntity = removeNodeFromTree(nodeRecord.entity as EntityNode, targetId);
		if (updatedEntity !== nodeRecord.entity) {
			updated.entity = updatedEntity;
			changed = true;
		}
	}

	// Handle allAttributes removal
	if (
		nodeRecord.allAttributes &&
		(nodeRecord.allAttributes as AllAttributesNode).id === targetId
	) {
		delete updated.allAttributes;
		changed = true;
	}

	return (changed ? updated : node) as T;
}

/**
 * Updates a condition, dropping the record names that no longer match its value (#283, owner
 * decision A). Saved views write the record's name as `uiname` (and `uitype`) on a lookup
 * condition; the tree reads it as the value's name. When the attribute or the value changes, the
 * condition's own uiname and uitype go, and each `<value>`'s attributes go with its value. Every
 * other attribute is kept.
 */
export function dropStaleRecordNames(
	condition: ConditionNode,
	updates: Record<string, unknown>,
): ConditionNode {
	const next = { ...condition, ...updates } as ConditionNode;
	const attributeChanged = "attribute" in updates && updates.attribute !== condition.attribute;
	const valueChanged =
		"value" in updates && JSON.stringify(updates.value) !== JSON.stringify(condition.value);
	if (!attributeChanged && !valueChanged) return next;
	// The caller set them itself: keep what it wrote
	const writesNames = "extraAttributes" in updates;
	if (!writesNames && next.extraAttributes) {
		const { uiname, uitype, ...rest } = next.extraAttributes;
		if (uiname !== undefined || uitype !== undefined)
			next.extraAttributes = Object.keys(rest).length ? rest : undefined;
	}
	if (!("valueAttributes" in updates) && next.valueAttributes) {
		const values = Array.isArray(next.value) ? next.value : [next.value];
		// Keyed by the value's text, as parsed (#181)
		const keys = new Set(values.map((v) => String(v)));
		const kept = Object.entries(next.valueAttributes).filter(
			([key]) => !attributeChanged && keys.has(key),
		);
		next.valueAttributes = kept.length ? Object.fromEntries(kept) : undefined;
	}
	if (next.extraAttributes === undefined) delete next.extraAttributes;
	if (next.valueAttributes === undefined) delete next.valueAttributes;
	return next;
}

/**
 * A new condition (#282): no attribute yet, so the tree, Properties and Advisories ask for one
 * ("Choose an attribute") instead of the query naming an attribute that doesn't exist
 */
const blankCondition = (): ConditionNode => ({
	id: generateId(),
	type: "condition",
	attribute: "",
	operator: "eq",
});

/**
 * A new filter or sub-filter with one blank condition inside (#305): a filter is added to put a
 * condition in it, so the condition comes with it, selected, as one step
 */
function filterWithCondition(): { filter: FilterNode; condition: ConditionNode } {
	const condition = blankCondition();
	return {
		condition,
		filter: {
			id: generateId(),
			type: "filter",
			conjunction: "and",
			conditions: [condition],
			subfilters: [],
			links: [],
		},
	};
}

export function builderReducer(state: BuilderState, action: BuilderAction): BuilderState {
	switch (action.type) {
		case "NEW_QUERY":
			return initialState;

		case "LOAD_FETCHXML": {
			// Load a pre-parsed FetchNode tree (from parser or editor)
			// This clears loadedView since it's a manual load, not from a saved view
			const fetchNode = action.fetchNode;
			// Editor sync keeps the user's column widths and order; the layout is merged with the
			// new attributes afterwards. Otherwise generate the initial layout from the FetchXML.
			const keepLayout = action.preserveLayout === true && state.columnConfig !== null;
			const newConfig = keepLayout
				? state.columnConfig
				: generateLayoutFromFetchXml(fetchNode);
			// Every node has a new ID: keep the column filters if they're still there (#23)
			const columnFilterId = relocateColumnFilterGroup(
				state.fetchQuery,
				fetchNode,
				state.columnFilterId,
			);
			return {
				fetchQuery: fetchNode,
				selectedNodeId: fetchNode.entity.id,
				selectedNode: fetchNode.entity,
				revealSeq: state.revealSeq,
				loadedView: null, // Clear view info - this was manual edit
				// Still the same view, now changed (#278); a query of another entity isn't that view
				viewIdentity:
					state.fetchQuery?.entity.name === fetchNode.entity.name
						? state.viewIdentity
						: null,
				columnConfig: newConfig,
				layoutNeedsSync: keepLayout,
				retrieveAllRecords: state.retrieveAllRecords, // Preserve execution option
				columnFilterId,
				columnFilterWrapperId: relocateColumnFilterWrapper(
					state.fetchQuery,
					fetchNode,
					state.columnFilterWrapperId,
					columnFilterId,
				),
			};
		}

		case "LOAD_VIEW": {
			// Load a pre-parsed FetchNode tree from a saved view
			// Preserves view info for execution optimization
			const fetchNode = action.fetchNode;

			// If layoutXml is provided, parse it; otherwise generate from FetchXML
			let newConfig: LayoutXmlConfig;
			if (action.layoutXml) {
				try {
					newConfig = parseLayoutXml(action.layoutXml);
				} catch (e) {
					console.warn("Failed to parse view layoutxml, generating from FetchXML:", e);
					newConfig = generateLayoutFromFetchXml(fetchNode);
				}
			} else {
				newConfig = generateLayoutFromFetchXml(fetchNode);
			}

			return {
				fetchQuery: fetchNode,
				selectedNodeId: fetchNode.entity.id,
				selectedNode: fetchNode.entity,
				revealSeq: state.revealSeq,
				loadedView: action.viewInfo, // Track the loaded view
				viewIdentity: {
					name: action.viewInfo.name,
					view: action.viewInfo,
					baselineFetchXml: action.viewInfo.originalFetchXml,
					baselineLayoutXml: action.layoutXml ?? null,
				},
				columnConfig: newConfig,
				layoutNeedsSync: false,
				retrieveAllRecords: state.retrieveAllRecords, // Preserve execution option
				columnFilterId: null,
				columnFilterWrapperId: null,
			};
		}

		case "CLEAR_LOADED_VIEW": {
			// Called when FetchXML is edited in the editor
			return {
				...state,
				loadedView: null,
				layoutNeedsSync: true, // May need to regenerate layout
			};
		}

		case "SET_LOADED_VIEW": {
			// Called after successfully saving a view - update the loadedView state
			// This allows subsequent saves to overwrite the same view
			return {
				...state,
				loadedView: action.viewInfo,
				// What was saved is the view now: no unsaved changes (#278)
				viewIdentity: {
					name: action.viewInfo.name,
					view: action.viewInfo,
					baselineFetchXml: action.viewInfo.originalFetchXml,
					baselineLayoutXml: action.layoutXml ?? null,
				},
			};
		}

		case "SET_ENTITY": {
			const entityNode: EntityNode = {
				id: generateId(),
				type: "entity",
				name: action.entityName,
				attributes: [],
				orders: [],
				filters: [],
				links: [],
			};

			const fetchNode: FetchNode = {
				id: generateId(),
				type: "fetch",
				entity: entityNode,
				options: {
					count: 50, // Default to top 50
				},
			};

			return {
				fetchQuery: fetchNode,
				selectedNodeId: entityNode.id,
				selectedNode: entityNode,
				revealSeq: state.revealSeq,
				loadedView: null, // Clear view info - entity changed
				viewIdentity: null, // A new query for this entity (#278)
				columnConfig: null, // Reset layout - no attributes yet
				layoutNeedsSync: false,
				retrieveAllRecords: state.retrieveAllRecords, // Preserve execution option
				columnFilterId: null,
				columnFilterWrapperId: null,
			};
		}

		case "SELECT_NODE": {
			if (!state.fetchQuery) return state;
			const node = findNodeById(state.fetchQuery, action.nodeId);
			return {
				...state,
				selectedNodeId: action.nodeId,
				selectedNode: node,
			};
		}

		case "REVEAL_NODE": {
			if (!state.fetchQuery) return state;
			const node = findNodeById(state.fetchQuery, action.nodeId);
			return {
				...state,
				selectedNodeId: action.nodeId,
				selectedNode: node,
				revealSeq: state.revealSeq + 1,
			};
		}

		case "ADD_ATTRIBUTE": {
			if (!state.fetchQuery) return state;

			// Find parent node (entity or link-entity)
			const parent = findNodeById(state.fetchQuery, action.parentId);
			if (!parent || (parent.type !== "entity" && parent.type !== "link-entity")) {
				return state;
			}

			// Create new attribute node
			const newAttribute: AttributeNode = {
				id: generateId(),
				type: "attribute",
				name: "", // Chosen next: the tree, Properties and Advisories ask for it (#455)
			};

			// Update the tree immutably
			const updatedFetch = updateNodeInTree(state.fetchQuery, action.parentId, (node) => {
				const n = node as EntityNode | LinkEntityNode;
				return {
					...n,
					attributes: [...n.attributes, newAttribute],
				};
			});

			return {
				...state,
				fetchQuery: updatedFetch,
				selectedNodeId: newAttribute.id,
				selectedNode: newAttribute,
				loadedView: null, // Clear view info - query modified
				layoutNeedsSync: true, // New attribute added - layout needs update
			};
		}

		case "ADD_ATTRIBUTE_BY_NAME": {
			if (!state.fetchQuery) return state;

			// Find parent node (entity or link-entity)
			const parent = findNodeById(state.fetchQuery, action.parentId);
			if (!parent || (parent.type !== "entity" && parent.type !== "link-entity")) {
				return state;
			}

			// Check if attribute already exists
			const existingAttr = (parent as EntityNode | LinkEntityNode).attributes.find(
				(a) => a.name === action.attributeName,
			);
			if (existingAttr) {
				// Attribute already exists, just select it
				return {
					...state,
					selectedNodeId: existingAttr.id,
					selectedNode: existingAttr,
				};
			}

			// Create new attribute node with the specified name
			const newAttrByName: AttributeNode = {
				id: generateId(),
				type: "attribute",
				name: action.attributeName,
			};

			// Update the tree immutably
			const updatedFetchByName = updateNodeInTree(
				state.fetchQuery,
				action.parentId,
				(node) => {
					const n = node as EntityNode | LinkEntityNode;
					return {
						...n,
						attributes: [...n.attributes, newAttrByName],
					};
				},
			);

			return {
				...state,
				fetchQuery: updatedFetchByName,
				selectedNodeId: newAttrByName.id,
				selectedNode: newAttrByName,
				loadedView: null, // Clear view info - query modified
				layoutNeedsSync: true, // New attribute added - layout needs update
			};
		}

		case "ADD_ALL_ATTRIBUTES": {
			if (!state.fetchQuery) return state;

			// Find parent node (entity or link-entity)
			const parent = findNodeById(state.fetchQuery, action.parentId);
			if (!parent || (parent.type !== "entity" && parent.type !== "link-entity")) {
				return state;
			}

			// Already there: select it, as adding an attribute twice does. Nothing changed, so it's no
			// undo step (#282)
			if (parent.allAttributes?.enabled) {
				return {
					...state,
					selectedNodeId: parent.allAttributes.id,
					selectedNode: parent.allAttributes,
				};
			}

			// Create new all-attributes node
			const newAllAttributes: AllAttributesNode = {
				id: generateId(),
				type: "all-attributes",
				enabled: true,
			};

			// Update the tree immutably
			const updatedFetch = updateNodeInTree(state.fetchQuery, action.parentId, (node) => {
				const n = node as EntityNode | LinkEntityNode;
				return {
					...n,
					allAttributes: newAllAttributes,
				};
			});

			return {
				...state,
				fetchQuery: updatedFetch,
				selectedNodeId: newAllAttributes.id,
				selectedNode: newAllAttributes,
				loadedView: null, // Clear view info - query modified
				layoutNeedsSync: true, // All attributes changes layout
			};
		}

		case "UPDATE_ATTRIBUTES": {
			if (!state.fetchQuery) return state;

			// Find parent node (entity or link-entity)
			const parent = findNodeById(state.fetchQuery, action.parentId);
			if (!parent || (parent.type !== "entity" && parent.type !== "link-entity")) {
				return state;
			}

			const entityNode = parent as EntityNode | LinkEntityNode;
			const existingAttributes = entityNode.attributes;
			const newAttributeNames = action.attributeNames;

			// Determine which attributes to add and which to remove
			const existingNames = new Set(existingAttributes.map((attr) => attr.name));
			const newNames = new Set(newAttributeNames);

			// Attributes to add (in newNames but not in existingNames)
			const toAdd = newAttributeNames.filter((name) => !existingNames.has(name));

			// Attributes to keep (in both sets)
			const updatedAttributes = existingAttributes.filter((attr) => newNames.has(attr.name));

			// Add new attributes
			toAdd.forEach((name) => {
				updatedAttributes.push({
					id: generateId(),
					type: "attribute",
					name,
				});
			});

			// Update the tree immutably
			const updatedFetchForBulk = updateNodeInTree(
				state.fetchQuery,
				action.parentId,
				(node) => {
					const n = node as EntityNode | LinkEntityNode;
					return {
						...n,
						attributes: updatedAttributes,
					};
				},
			);

			return {
				...state,
				fetchQuery: updatedFetchForBulk,
				// The entity's attributes changed: a selected entity is a new object (#283 review)
				...reselect(state, updatedFetchForBulk),
				loadedView: null, // Clear view info - query modified
				layoutNeedsSync: true, // Attributes changed - layout needs update
			};
		}

		case "ADD_ORDER": {
			if (!state.fetchQuery) return state;

			// Find parent node (entity or link-entity)
			const parent = findNodeById(state.fetchQuery, action.parentId);
			if (!parent || (parent.type !== "entity" && parent.type !== "link-entity")) {
				return state;
			}

			// Create new order node
			// A named attribute comes from the Advisories tab's quick fix (#97)
			const newOrder: OrderNode = {
				id: generateId(),
				type: "order",
				// An aggregate query sorts by an attribute's alias (#282)
				...(action.alias ? { alias: action.alias } : { attribute: action.attribute }),
				...(action.entityname && { entityname: action.entityname }),
				descending: false,
			};

			// Update the tree immutably
			const updatedFetch = updateNodeInTree(state.fetchQuery, action.parentId, (node) => {
				const n = node as EntityNode | LinkEntityNode;
				return {
					...n,
					orders: [...n.orders, newOrder],
				};
			});

			return {
				...state,
				fetchQuery: updatedFetch,
				selectedNodeId: newOrder.id,
				selectedNode: newOrder,
				loadedView: null, // Clear view info - query modified
			};
		}

		case "DUPLICATE_NODE": {
			const result =
				state.fetchQuery && duplicateNode(state.fetchQuery, action.nodeId, generateId);
			if (!state.fetchQuery || !result) return state;
			// A copy of a column filter's condition is the user's own: beside the column filters (#469)
			const ofColumnFilter =
				state.columnFilterId &&
				result.copy.type === "condition" &&
				columnFilterConditions(state.fetchQuery, state.columnFilterId).some(
					(c) => c.id === action.nodeId,
				);
			return {
				...state,
				fetchQuery: ofColumnFilter
					? addConditionBesideColumnFilters(
							state.fetchQuery,
							state.columnFilterId!,
							result.copy as ConditionNode,
							generateId,
						)
					: result.fetch,
				selectedNodeId: result.copy.id,
				selectedNode: result.copy,
				loadedView: null, // Clear view info - query modified
				layoutNeedsSync: true, // A copied link-entity or attribute adds columns
			};
		}

		case "MOVE_NODE": {
			if (!state.fetchQuery) return state;
			// Refused and already there are both no change: the tree says why before it gets here (#213)
			const plan = planMove(
				{
					fetch: state.fetchQuery,
					columnFilterId: state.columnFilterId,
					names: { row: () => "", parent: () => "" },
				},
				action.nodeId,
				action.place,
			);
			if ("reason" in plan || plan.fetch === state.fetchQuery) return state;
			return {
				...state,
				fetchQuery: plan.fetch,
				selectedNodeId: action.nodeId,
				selectedNode: findNodeById(plan.fetch, action.nodeId),
				loadedView: null, // Clear view info - query modified
				layoutNeedsSync: true,
			};
		}

		case "FILTER_ON_ATTRIBUTE": {
			const result =
				state.fetchQuery &&
				filterOnAttribute(
					state.fetchQuery,
					action.attributeId,
					generateId,
					state.columnFilterId,
				);
			if (!result) return state;
			return {
				...state,
				fetchQuery: result.fetch,
				selectedNodeId: result.condition.id,
				selectedNode: result.condition,
				loadedView: null, // Clear view info - query modified
			};
		}

		case "ADD_FILTER": {
			if (!state.fetchQuery) return state;

			// Find parent node (entity or link-entity)
			const parent = findNodeById(state.fetchQuery, action.parentId);
			if (!parent || (parent.type !== "entity" && parent.type !== "link-entity")) {
				return state;
			}

			const { filter: newFilter, condition: newCondition } = filterWithCondition();

			// Update the tree immutably
			const updatedFetch = updateNodeInTree(state.fetchQuery, action.parentId, (node) => {
				const n = node as EntityNode | LinkEntityNode;
				return {
					...n,
					filters: [...n.filters, newFilter],
				};
			});

			return {
				...state,
				fetchQuery: updatedFetch,
				// The condition inside is what's filled in next (#305)
				selectedNodeId: newCondition.id,
				selectedNode: newCondition,
				loadedView: null, // Clear view info - query modified
			};
		}

		case "ADD_SUBFILTER": {
			if (!state.fetchQuery) return state;

			// Find parent filter node
			const parent = findNodeById(state.fetchQuery, action.filterId);
			if (!parent || parent.type !== "filter") {
				return state;
			}

			const { filter: newSubfilter, condition: newCondition } = filterWithCondition();

			// Update the tree immutably
			const updatedFetch = updateNodeInTree(state.fetchQuery, action.filterId, (node) => {
				const n = node as FilterNode;
				return {
					...n,
					subfilters: [...n.subfilters, newSubfilter],
				};
			});

			return {
				...state,
				fetchQuery: updatedFetch,
				// The condition inside is what's filled in next (#305)
				selectedNodeId: newCondition.id,
				selectedNode: newCondition,
				loadedView: null, // Clear view info - query modified
			};
		}

		case "ADD_CONDITION": {
			if (!state.fetchQuery) return state;

			// Find parent filter node
			const parent = findNodeById(state.fetchQuery, action.filterId);
			if (!parent || parent.type !== "filter") {
				return state;
			}

			const newCondition = blankCondition();

			// Update the tree immutably; the results grid's column filters keep to themselves (#469)
			const updatedFetch =
				action.filterId === state.columnFilterId
					? addConditionBesideColumnFilters(
							state.fetchQuery,
							action.filterId,
							newCondition,
							generateId,
						)
					: updateNodeInTree(state.fetchQuery, action.filterId, (node) => {
							const n = node as FilterNode;
							return {
								...n,
								conditions: [...n.conditions, newCondition],
							};
						});

			return {
				...state,
				fetchQuery: updatedFetch,
				selectedNodeId: newCondition.id,
				selectedNode: newCondition,
				loadedView: null, // Clear view info - query modified
			};
		}

		case "ADD_LINK_ENTITY": {
			if (!state.fetchQuery) return state;

			// Find parent node (entity, link-entity, or filter)
			const parent = findNodeById(state.fetchQuery, action.parentId);
			if (
				!parent ||
				(parent.type !== "entity" &&
					parent.type !== "link-entity" &&
					parent.type !== "filter")
			) {
				return state;
			}

			// Create new link-entity node: no entity yet (#455). Choosing its relationship fills in the
			// entity, the attributes to match and an alias.
			// For filter parents, use "any" link type by default (common use case)
			const newLinkEntity: LinkEntityNode = {
				id: generateId(),
				type: "link-entity",
				name: "",
				from: "",
				to: "",
				linkType: parent.type === "filter" ? "any" : "inner",
				attributes: [],
				orders: [],
				filters: [],
				links: [],
			};

			// Update the tree immutably
			const updatedFetch = updateNodeInTree(state.fetchQuery, action.parentId, (node) => {
				const typedNode = node as EntityNode | LinkEntityNode | FilterNode;
				if (typedNode.type === "filter") {
					const n = typedNode as FilterNode;
					return {
						...n,
						links: [...(n.links || []), newLinkEntity],
					};
				} else {
					const n = typedNode as EntityNode | LinkEntityNode;
					return {
						...n,
						links: [...n.links, newLinkEntity],
					};
				}
			});

			return {
				...state,
				fetchQuery: updatedFetch,
				selectedNodeId: newLinkEntity.id,
				selectedNode: newLinkEntity,
				loadedView: null, // Clear view info - query modified
				layoutNeedsSync: true, // Link-entity may add columns
			};
		}

		case "ADD_LINK_ENTITY_WITH_CONFIG": {
			if (!state.fetchQuery) return state;

			// Find parent node (entity or link-entity)
			const parent = findNodeById(state.fetchQuery, action.parentId);
			if (!parent || (parent.type !== "entity" && parent.type !== "link-entity")) {
				return state;
			}

			// Collect existing aliases to ensure uniqueness
			const existingAliases = collectTakenAliases(state.fetchQuery);
			const uniqueAlias = generateUniqueAlias(action.name, existingAliases);

			// Create new link-entity node with provided configuration
			const newLinkEntity: LinkEntityNode = {
				id: action.id, // Use pre-generated ID from caller
				type: "link-entity",
				name: action.name,
				alias: uniqueAlias, // Use unique alias
				from: action.from,
				to: action.to,
				linkType: action.linkType,
				relationshipType: action.relationshipType ?? "N1", // Default to N1 if not specified
				attributes: [],
				orders: [],
				filters: [],
				links: [],
			};

			// Update the tree immutably
			const updatedFetch = updateNodeInTree(state.fetchQuery, action.parentId, (node) => {
				const typedNode = node as EntityNode | LinkEntityNode;
				return {
					...typedNode,
					links: [...typedNode.links, newLinkEntity],
				};
			});

			return {
				...state,
				fetchQuery: updatedFetch,
				selectedNodeId: newLinkEntity.id,
				selectedNode: newLinkEntity,
				loadedView: null, // Clear view info - query modified
				layoutNeedsSync: true, // Link-entity may add columns
			};
		}

		case "ADD_COLUMN_FILTER": {
			if (!state.fetchQuery) return state;
			const result = addColumnFilter(
				state.fetchQuery,
				state.columnFilterId,
				action.condition,
				generateId,
			);
			return withColumnFilterQuery(
				state,
				result.fetch,
				result.groupId,
				result.wrapperId ?? state.columnFilterWrapperId,
			);
		}

		case "REMOVE_COLUMN_FILTER": {
			if (!state.fetchQuery) return state;
			const result = removeColumnFilter(
				state.fetchQuery,
				state.columnFilterId,
				action.conditionId,
				state.columnFilterWrapperId,
			);
			return withColumnFilterQuery(
				state,
				result.fetch,
				result.groupId,
				state.columnFilterWrapperId,
			);
		}

		case "CLEAR_COLUMN_FILTERS": {
			if (!state.fetchQuery) return state;
			const fetch = clearColumnFilters(
				state.fetchQuery,
				state.columnFilterId,
				state.columnFilterWrapperId,
			);
			return withColumnFilterQuery(state, fetch, null, null);
		}

		case "REMOVE_NODE": {
			if (!state.fetchQuery) return state;

			// Remove the node from the tree
			const updatedFetch = removeNodeFromTree(state.fetchQuery, action.nodeId);
			if (!updatedFetch) return state;

			// If we're removing the selected node, clear selection
			const newSelectedId =
				state.selectedNodeId === action.nodeId ? null : state.selectedNodeId;
			const newSelectedNode = newSelectedId
				? findNodeById(updatedFetch, newSelectedId)
				: null;

			return {
				...state,
				fetchQuery: updatedFetch,
				selectedNodeId: newSelectedId,
				selectedNode: newSelectedNode,
				loadedView: null, // Clear view info - query modified
				layoutNeedsSync: true, // Removed node may affect columns
			};
		}

		case "UPDATE_NODE": {
			if (!state.fetchQuery) return state;

			// Find the node to update
			const targetNode = findNodeById(state.fetchQuery, action.nodeId);
			if (!targetNode) return state;

			// Update the tree immutably - apply updates to the target node
			const updatedFetch = updateNodeInTree(state.fetchQuery, action.nodeId, (node) => {
				const n = node as Record<string, unknown>;

				// For FetchNode, merge updates into options property
				if (n.type === "fetch") {
					const fetchNode = node as unknown as FetchNode;
					return {
						...fetchNode,
						options: {
							...fetchNode.options,
							...action.updates,
						},
					} as FetchNode;
				}

				// A condition's record names follow its value (#283, owner decision A)
				if (n.type === "condition")
					return dropStaleRecordNames(node as ConditionNode, action.updates);

				// For other nodes, apply updates directly
				return {
					...n,
					...action.updates,
				};
			});

			// Column filters narrow the results together: changed to "or", their filter is the user's own (#469)
			const takenOver =
				action.nodeId === state.columnFilterId &&
				"conjunction" in action.updates &&
				action.updates.conjunction !== "and";

			return {
				...state,
				...(takenOver && { columnFilterId: null, columnFilterWrapperId: null }),
				fetchQuery: updatedFetch,
				// The selected node, or one that holds the updated node, is a new object (#283 review)
				...reselect(state, updatedFetch),
				loadedView: null, // Clear view info - query modified
				layoutNeedsSync: true, // Layout may need to sync with FetchXML changes
			};
		}

		case "SET_COLUMN_CONFIG": {
			return {
				...state,
				columnConfig: action.config,
				layoutNeedsSync: false,
			};
		}

		case "UPDATE_COLUMN_WIDTH": {
			if (!state.columnConfig) return state;
			return {
				...state,
				columnConfig: updateLayoutColumnWidth(
					state.columnConfig,
					action.columnName,
					action.width,
				),
			};
		}

		case "REORDER_COLUMNS": {
			if (!state.columnConfig) return state;
			return {
				...state,
				columnConfig: reorderLayoutColumns(
					state.columnConfig,
					action.fromIndex,
					action.toIndex,
				),
			};
		}

		case "SYNC_LAYOUT_WITH_FETCHXML": {
			if (!state.fetchQuery) return state;

			let newConfig: LayoutXmlConfig;
			if (state.columnConfig) {
				// Merge existing config with FetchXML changes (preserves widths/order where possible)
				newConfig = mergeLayoutWithFetchXml(
					state.columnConfig,
					state.fetchQuery,
					action.attributeTypeMap,
				);
			} else if (action.primaryIdAttribute) {
				// Generate new config from FetchXML using the real primary key from metadata
				newConfig = generateLayoutFromFetchXml(
					state.fetchQuery,
					action.primaryIdAttribute,
					action.attributeTypeMap,
				);
			} else {
				// No primary key available yet — skip until metadata is loaded
				return state;
			}

			return {
				...state,
				columnConfig: newConfig,
				layoutNeedsSync: false,
			};
		}

		case "SET_SORT": {
			if (!state.fetchQuery?.entity) return state;
			const { plan, descending, isMultiSort } = action;
			const sameOrder = (o: OrderNode) =>
				(o.attribute ?? undefined) === (plan.spec.attribute ?? undefined) &&
				(o.alias ?? undefined) === (plan.spec.alias ?? undefined) &&
				(o.entityname ?? undefined) === (plan.spec.entityname ?? undefined);
			const newOrder: OrderNode = {
				id: generateId(),
				type: "order",
				...(plan.spec.attribute ? { attribute: plan.spec.attribute } : {}),
				...(plan.spec.alias ? { alias: plan.spec.alias } : {}),
				...(plan.spec.entityname ? { entityname: plan.spec.entityname } : {}),
				descending: descending || undefined,
			};
			const withOrder = (orders: OrderNode[]) => {
				const existing = orders.findIndex(sameOrder);
				return existing >= 0
					? orders.map((o, i) =>
							i === existing ? { ...o, descending: descending || undefined } : o,
						)
					: [...orders, newOrder];
			};
			// A single-column sort replaces every order in the query, including orders inside
			// link-entities, so the results are sorted by that column only (#114)
			const clearLinkOrders = (links: LinkEntityNode[]): LinkEntityNode[] =>
				links.map((l) => ({ ...l, orders: [], links: clearLinkOrders(l.links) }));
			const targetId = plan.insideLink?.id;
			const placeInLinks = (links: LinkEntityNode[]): LinkEntityNode[] =>
				links.map((l) =>
					l.id === targetId
						? {
								...l,
								orders: isMultiSort ? withOrder(l.orders) : [newOrder],
								links: placeInLinks(l.links),
							}
						: { ...l, links: placeInLinks(l.links) },
				);
			let entity = state.fetchQuery.entity;
			if (!isMultiSort)
				entity = { ...entity, orders: [], links: clearLinkOrders(entity.links) };
			entity = targetId
				? { ...entity, links: placeInLinks(entity.links) }
				: { ...entity, orders: isMultiSort ? withOrder(entity.orders) : [newOrder] };
			const sorted = { ...state.fetchQuery, entity };
			// The entity and link-entities with new orders are new objects (#283 review); a selected
			// sort the new one replaced leaves the root selected, as the grid's column filters do
			return { ...state, fetchQuery: sorted, ...reselect(state, sorted, true) };
		}

		case "SET_RETRIEVE_ALL_RECORDS": {
			return {
				...state,
				retrieveAllRecords: action.enabled,
			};
		}

		default:
			return state;
	}
}

/** View info after a save; originalFetchXml is generated from the tree (generateFetchXml) */
export type ViewLoadInfo = LoadedViewState;

/** A view being loaded: its FetchXML for comparison is generated from the parsed tree (#93) */
export type ViewSourceInfo = Omit<ViewLoadInfo, "originalFetchXml">;
