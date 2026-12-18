/**
 * Tree view for FetchXML query builder
 * Displays hierarchical structure: Entity -> Attributes, Orders, Filters, Link-Entities
 */

import {
	useState,
	useEffect,
	useLayoutEffect,
	useCallback,
	useMemo,
	useRef,
	useImperativeHandle,
	type ReactElement,
	type ReactNode,
	type Ref,
} from "react";
import {
	Badge,
	Tree,
	TreeItem,
	makeStyles,
	mergeClasses,
	Menu,
	MenuPopover,
	MenuList,
	tokens,
	type PositioningVirtualElement,
	type TreeOpenChangeData,
} from "@fluentui/react-components";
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
} from "../../model/nodes";
import { validateQueryRules } from "../../model/fetchxmlRules";
import { nodeEntities } from "../../model/advisories";
import {
	deleteTargetOf,
	displayNameOf,
	inLogicalNames,
	readableAttribute,
	readableCondition,
	readableEntity,
	containerName,
	readableFilter,
	readableLink,
	readableOrder,
	showsNoAttributesHint,
	type DeleteTarget,
	type ReadableLabel,
	type TreeRowNode,
} from "../../model/treeLabels";
import { debugLog, debugWarn } from "../../../../shared/utils/debug";
import { SelectAttributesDialog } from "../Dialogs/SelectAttributesDialog";
import { entityDisplayNameOf, metadataCache, sortIssueOf } from "../../state/cache";
import {
	hasTreeMenu,
	treeMenuFor,
	type TreeAddActions,
	type TreeMenuActions,
	type TreeMenuSection,
} from "../../model/treeMenu";
import { useKnownEntities } from "../../state/useKnownEntities";
import type { AttributeMetadata } from "../../api/pptbClient";
import {
	NODE_ICONS,
	attributeIcon,
	sourceTypeBadge,
	type TreeIcon,
	type TreeIconStyle,
} from "../../model/treeIcons";
import { TreeNodeIcon } from "./TreeNodeIcon";
import { TreeStatusIcon, type TreeStatusFinding } from "./TreeStatusIcon";
import { optionSetKey, useConditionOptionSets } from "./useConditionOptionSets";
import { useColumnFormats } from "./useColumnFormats";
import { loadEntityAttributes } from "../../api/dataverseMetadata";
import { hasOpenPopup } from "../../../../app/hooks/useShortcuts";
import { matches } from "../../../../app/shortcuts/registry";
import { TreeMenu } from "./TreeMenu";
import { movableNodes, movedText, type MoveContext, type Place } from "../../model/treeMove";
import { MoveMenu } from "./MoveMenu";
import { useTreeMove } from "./useTreeMove";
import { TreeRowLayout } from "./TreeRowLayout";
import { TreeRowText } from "./TreeRowText";
import type { TreeLabels } from "../../model/displaySettings";

/** Captions show when the tree is at least this wide (#283, the design's breakpoint) */
export const CAPTION_MIN_WIDTH = 340;

const useStyles = makeStyles({
	container: {
		flex: 1,
		overflow: "auto",
		padding: "8px",
		minHeight: 0, // Important for flex child with overflow
		// What a move draws in it (#213) is placed in its scrolled content
		position: "relative",
		// Ensure scrollbars are always visible when content overflows
		scrollbarGutter: "stable",
	},
	// The selected node (#229): subtle selected background and a brand indicator bar, like Fluent Nav.
	// Windows high contrast uses the system highlight colours instead.
	selected: {
		position: "relative",
		backgroundColor: tokens.colorSubtleBackgroundSelected,
		fontWeight: tokens.fontWeightSemibold,
		"::before": {
			content: '""',
			position: "absolute",
			left: 0,
			top: "20%",
			bottom: "20%",
			width: "3px",
			borderRadius: tokens.borderRadiusCircular,
			backgroundColor: tokens.colorCompoundBrandStroke,
		},
		":hover": {
			backgroundColor: tokens.colorSubtleBackgroundHover,
		},
		"@media (forced-colors: active)": {
			backgroundColor: "Highlight",
			color: "HighlightText",
			// Hovering the selected row keeps the highlight (the hover token above becomes Canvas)
			":hover": {
				backgroundColor: "Highlight",
				color: "HighlightText",
			},
			"::before": {
				backgroundColor: "HighlightText",
			},
			// #361: forced colours paint a Canvas backplate behind text, in the text's own colour pair,
			// so HighlightText on it vanished. The label opts out of the backplate and keeps
			// HighlightText on Highlight. The opt-out is inherited, so everything inside the label (the
			// "(no attributes)" hint has its own grey) takes HighlightText too.
			"& .fui-TreeItemLayout__main, & .fui-TreeItemLayout__main *": {
				forcedColorAdjust: "none",
				color: "HighlightText",
			},
			// The chevron and the node icon too (a tinted icon sets its colour inline)
			"& .fui-TreeItemLayout__expandIcon, & .fui-TreeItemLayout__iconBefore svg": {
				color: "HighlightText !important",
			},
			// The error or warning icon (#283): HighlightText too, without the backplate, over the
			// icon's own system text colour
			"& .fui-TreeItemLayout__iconAfter, & .fui-TreeItemLayout__iconAfter *": {
				forcedColorAdjust: "none",
				color: "HighlightText !important",
			},
			// The commands on the highlighted row. Only their colour: Fluent's own forced-colours
			// hover and focus styles still draw their borders and the hovered icon.
			"& .actions button": {
				color: "HighlightText",
			},
		},
	},
	badges: {
		display: "flex",
		gap: tokens.spacingHorizontalXXS,
		alignItems: "center",
	},
	// The row's text on one line (#283, owner decision B): it takes the room left and ends in "…",
	// so a row keeps its height as display names and choice labels arrive. The caption is at its
	// end, so it's cut first. The whole text stays in the accessible name and description.
	main: {
		flexGrow: 1,
		minWidth: 0,
		overflow: "hidden",
		whiteSpace: "nowrap",
		textOverflow: "ellipsis",
	},
	// The badges, the row's commands and the status icon are never squeezed out
	layout: {
		position: "relative",
		"& > .fui-TreeItemLayout__aside, & > .fui-TreeItemLayout__actions": {
			flexShrink: 0,
		},
	},
	// The row being moved (#213): faded while it's dragged, outlined while the arrow keys move it
	dragged: { opacity: 0.45 },
	pickedUp: {
		outline: `${tokens.strokeWidthThin} dashed ${tokens.colorCompoundBrandStroke}`,
		// Inside the focus ring, which the row has too
		outlineOffset: "-5px",
		borderRadius: tokens.borderRadiusMedium,
		"@media (forced-colors: active)": { outlineColor: "Highlight" },
	},
	pickedUpSelected: {
		"@media (forced-colors: active)": { outlineColor: "HighlightText" },
	},
	// The error or warning icon at the row's end (#283), after the badges, or the row's commands
	// that replace them on hover and focus, so it doesn't move when they show
	status: {
		order: 1,
		flexShrink: 0,
		paddingRight: tokens.spacingHorizontalS,
	},
});

/** Text selected on the page: Ctrl+C copies that, as anywhere (#282, owner decision 2) */
const hasSelectedText = () => !!window.getSelection()?.toString();

type NodeBadge = { text: string; color?: "danger" | "brand" | "informative"; title?: string };

/** The badges whose condition holds */
const badgeList = (...items: (NodeBadge | false | undefined)[]): NodeBadge[] =>
	items.filter((b): b is NodeBadge => !!b);

/** One tree row */
interface RowSpec {
	/** The node the row shows: its menu (#282) and what Delete removes come from it */
	node: TreeRowNode;
	icon: ReactElement;
	/** As read in the row, and in the delete toast (#282) */
	label: string;
	/** Grey italic text after the label */
	hint?: string;
	/**
	 * The logical form, as smaller secondary text after the label when the tree is wide enough
	 * (#280, #283). Visual only: screen readers get it once, as the row's description.
	 */
	caption?: string;
	/** A full value the label cut short (a lookup's GUID), in a tooltip on the label (#283) */
	labelTooltip?: string;
	/** A row command before More actions (the root entity's Change entity…, #280) */
	extraAction?: ReactNode;
	/** Keeps the row's commands shown: a popover of theirs is open (Fluent hides them on mouse-out) */
	keepActions?: boolean;
	badges?: NodeBadge[];
	children?: (ReactElement | false | undefined)[];
}

interface ContextMenuState {
	open: boolean;
	target?: PositioningVirtualElement;
	sections: TreeMenuSection[];
}

/** The primary key of an entity, from the cached metadata */
const primaryIdOf = (logicalName: string): string | undefined =>
	metadataCache.knownEntity(logicalName)?.PrimaryIdAttribute;

const FUNCTION_TEXT: Record<string, string> = {
	count: "Count",
	countcolumn: "Count values",
	sum: "Sum",
	avg: "Average",
	min: "Min",
	max: "Max",
};

/**
 * What the tree toolbar (#283) asks of the tree: the open state and the row commands live here, so
 * Expand all, Collapse all, Delete and Change entity… act as the rows do
 */
export interface TreeViewControl {
	/** Opens every branch */
	expandAll: () => void;
	/**
	 * Closes every branch below the query: the query stays open, so its root entity shows, closed
	 * (owner decision, 2026-12-14)
	 */
	collapseAll: () => void;
	/** Deletes as the row's Delete does: at once (#282), then focus moves on (#186) */
	deleteNode: (target: DeleteTarget) => void;
	/** Duplicate and Copy FetchXML for this node (#282), as its menu does */
	duplicateNode: (nodeId: NodeId) => void;
	copyNode: (nodeId: NodeId) => void;
	/** Select attributes… of an entity or link-entity, as its menu does */
	selectAttributes: (entity: EntityNode | LinkEntityNode) => void;
	/** Opens the root row's Change entity… (#280), as its own button does */
	openChangeEntity: () => void;
}

/** The ids of every node that can hold rows: the query, the entity, filters and link-entities */
function branchIds(fetch: FetchNode): NodeId[] {
	const ids: NodeId[] = [fetch.id];
	const visitFilter = (filter: FilterNode) => {
		ids.push(filter.id);
		filter.subfilters.forEach(visitFilter);
		filter.links?.forEach(visitContainer);
	};
	const visitContainer = (container: EntityNode | LinkEntityNode) => {
		ids.push(container.id);
		container.filters.forEach(visitFilter);
		container.links.forEach(visitContainer);
	};
	visitContainer(fetch.entity);
	return ids;
}

interface TreeViewProps extends TreeAddActions {
	fetchQuery: FetchNode;
	/** Fluent Tree size, from the grid and tree density (#228) */
	size?: "medium" | "small";
	/** What rows show first, from Settings (#442) */
	labels?: TreeLabels;
	/** Tinted or Color node icons, from Settings (#230) */
	iconStyle?: TreeIconStyle;
	/** Attribute metadata of the query's entities, for the attribute icons (#230) */
	attributeMetadata?: Map<string, Map<string, AttributeMetadata>>;
	selectedNodeId: NodeId | null;
	/** Bump to re-reveal the selected node (expand + scroll) even when the selection is unchanged */
	revealSeq?: number;
	onNodeSelect: (nodeId: NodeId) => void;
	/** `label` is the row as read: the toast names what was deleted (#282) */
	onRemoveNode: (target: DeleteTarget, label: string) => void;
	/** Duplicate and Copy FetchXML for this node (#282), with the row as read for their toasts */
	onDuplicateNode: (nodeId: NodeId, label: string) => void;
	onCopyNode: (nodeId: NodeId, label: string) => void;
	/** A drop, by drag, menu or keyboard (#213); `title` is what its toast says */
	onMoveNode?: (nodeId: NodeId, place: Place, title: string) => void;
	/** Alt+Up / Alt+Down */
	onStepNode?: (nodeId: NodeId, place: Place) => void;
	/** The filter that holds the results grid's column filters: nodes aren't moved into it (#469) */
	columnFilterId?: NodeId | null;
	onUpdateAttributes: (parentId: NodeId, attributeNames: string[]) => void;
	/** The root row's Change entity… command (#280), with its popover's open state */
	renderChangeEntity?: (
		entityName: string,
		popover: { open: boolean; onOpenChange: (open: boolean) => void },
	) => ReactNode;
	/**
	 * After an entity change (or a cancelled one), whether focus should go to the root row: the
	 * picker that had focus is gone (#280 review). Consumed once.
	 */
	consumeRootFocus?: () => false | HTMLElement | null;
	/** Bumped when consumeRootFocus has something for a tree that didn't change (a cancel) */
	rootFocusSeq?: number;
	/** For the tree toolbar (#283), which sits outside the tree */
	controlRef?: Ref<TreeViewControl>;
	/**
	 * Called with true once the tree is on screen, and false when it goes (its error boundary's
	 * fallback replaced it), so the toolbar's tree commands can say they're unavailable (#283)
	 */
	onShownChange?: (shown: boolean) => void;
}

export function TreeView({
	fetchQuery,
	size = "medium",
	labels = "display",
	iconStyle = "tinted",
	attributeMetadata,
	selectedNodeId,
	revealSeq = 0,
	onNodeSelect,
	onAddAttribute,
	onAddAllAttributes,
	onAddOrder,
	onAddFilter,
	onAddSubfilter,
	onAddCondition,
	onAddLinkEntity,
	onFilterOnAttribute,
	onOrderByAttribute,
	onRemoveNode,
	onDuplicateNode,
	onCopyNode,
	onMoveNode,
	onStepNode,
	columnFilterId = null,
	onUpdateAttributes,
	renderChangeEntity,
	consumeRootFocus,
	rootFocusSeq = 0,
	controlRef,
	onShownChange,
}: TreeViewProps) {
	const styles = useStyles();

	// On screen, for the tree toolbar (#283). Only mount and unmount count, so the latest callback is
	// read from a ref.
	const shownChange = useRef(onShownChange);
	shownChange.current = onShownChange;
	useEffect(() => {
		shownChange.current?.(true);
		return () => shownChange.current?.(false);
	}, []);

	// Query-rule errors and warnings per node, the ones the properties panel shows (#90b; #283,
	// owner decision 3: no info findings)
	const findingsByNode = useMemo(() => {
		const map = new Map<NodeId, TreeStatusFinding[]>();
		for (const f of validateQueryRules(fetchQuery)) {
			if (f.severity !== "error" && f.severity !== "warning") continue;
			map.set(f.nodeId, [
				...(map.get(f.nodeId) ?? []),
				{ severity: f.severity, message: f.message },
			]);
		}
		return map;
	}, [fetchQuery]);

	// The entity each node's attribute belongs to: a condition's or root order's entityname names a
	// link-entity (#283, for display names)
	const entities = useMemo(() => nodeEntities(fetchQuery), [fetchQuery]);
	const metaOf = (entityName: string | undefined, attribute: string | undefined) =>
		entityName && attribute ? attributeMetadata?.get(entityName)?.get(attribute) : undefined;
	// Logical rows show values as written, so their choices' labels aren't loaded (#442)
	const optionSets = useConditionOptionSets(
		fetchQuery,
		labels === "logical" ? undefined : attributeMetadata,
		entities,
	);
	const formatOf = useColumnFormats(fetchQuery, attributeMetadata, entities);

	// Captions show when the tree is at least 340 px wide (#283): the docked pane, the peek and the
	// drawer alike
	const treeRef = useRef<HTMLDivElement>(null);
	const [showCaptions, setShowCaptions] = useState(false);
	useLayoutEffect(() => {
		const tree = treeRef.current;
		if (!tree) return;
		const measure = () =>
			setShowCaptions(tree.getBoundingClientRect().width >= CAPTION_MIN_WIDTH);
		measure();
		if (typeof ResizeObserver === "undefined") return;
		const observer = new ResizeObserver(measure);
		observer.observe(tree);
		return () => observer.disconnect();
	}, []);

	const renderBadges = (badges: NodeBadge[] = []) => {
		if (badges.length === 0) return undefined;
		return (
			<span className={styles.badges}>
				{badges.map((b) => (
					<Badge
						key={b.text}
						size="small"
						appearance="tint"
						color={b.color ?? "informative"}
						title={b.title}
					>
						{b.text}
					</Badge>
				))}
			</span>
		);
	};

	// Dialog state
	const [selectAttrsDialogOpen, setSelectAttrsDialogOpen] = useState(false);
	const [selectAttrsEntityId, setSelectAttrsEntityId] = useState<NodeId | null>(null);
	const [selectAttrsDisplayName, setSelectAttrsDisplayName] = useState<string>("");
	const [selectAttrsAttributes, setSelectAttrsAttributes] = useState<AttributeMetadata[]>([]);
	const [selectAttrsCurrentNames, setSelectAttrsCurrentNames] = useState<string[]>([]);

	// Manage which tree items are open/expanded
	const [openItems, setOpenItems] = useState<Set<NodeId>>(
		new Set([fetchQuery.id, fetchQuery.entity.id]),
	);
	// The query and root entity nodes the user collapsed: a query that comes back (Undo, Redo) keeps
	// them collapsed (#375 review)
	const collapsedByUser = useRef<Set<NodeId>>(new Set());
	// A query that replaces this one (Open view, Parse to tree, Change entity, the editor's sync) brings
	// new node ids: open its root as a fresh launch does, so its columns, filters and orders show
	// (#375). Edits in the tree keep the ids, so a root the user collapsed stays collapsed. Before paint,
	// so the new root never shows a frame collapsed.
	useLayoutEffect(() => {
		const roots = [fetchQuery.id, fetchQuery.entity.id].filter(
			(id) => !collapsedByUser.current.has(id),
		);
		setOpenItems((prev) =>
			roots.every((id) => prev.has(id)) ? prev : new Set([...prev, ...roots]),
		);
	}, [fetchQuery.id, fetchQuery.entity.id]);

	// Right-click / Shift+F10 menu (#24): one menu for the tree, opened at the row
	const [contextMenu, setContextMenu] = useState<ContextMenuState>({ open: false, sections: [] });
	const contextReturnFocus = useRef<HTMLElement | null>(null);
	// The rows read entity names from the cache: draw them again when names arrive (#449)
	useKnownEntities();

	// Helper to find path from root to a node (all ancestor IDs)
	const findPathToNode = (targetId: NodeId): NodeId[] => {
		const path: NodeId[] = [];

		const findInNode = (node: unknown, target: NodeId): boolean => {
			if (!node || typeof node !== "object") return false;

			const n = node as Record<string, unknown>;

			if (n.id === target) {
				debugLog("treeExpansion", "Found target node:", n.id);
				// Don't add the target to path, only ancestors
				return true;
			}

			// Add current node to path before searching children
			const currentId = n.id as NodeId;
			debugLog("treeExpansion", "Checking node:", currentId, "type:", n.type);

			// Search in all possible child arrays
			const arrayProps = [
				"attributes",
				"orders",
				"filters",
				"conditions",
				"subfilters",
				"links",
			];
			for (const prop of arrayProps) {
				if (Array.isArray(n[prop])) {
					for (const item of n[prop]) {
						if (findInNode(item, target)) {
							// Found in this branch, add current to path
							path.unshift(currentId);
							return true;
						}
					}
				}
			}

			// Search in nested entity
			if (n.entity && findInNode(n.entity, target)) {
				// Found in entity, add current to path
				path.unshift(currentId);
				return true;
			}

			// All attributes is held on its own: adding it opens its entity or link-entity (#282)
			if (n.allAttributes && findInNode(n.allAttributes, target)) {
				path.unshift(currentId);
				return true;
			}

			return false;
		};

		findInNode(fetchQuery, targetId);
		debugLog("treeExpansion", "Final path:", path);
		return path;
	};

	// Auto-expand ancestors when a new node is selected
	useEffect(() => {
		if (selectedNodeId) {
			debugLog("treeExpansion", "Node selected, expanding path:", selectedNodeId);
			const pathToNode = findPathToNode(selectedNodeId);
			debugLog("treeExpansion", "Path to node:", pathToNode);

			if (pathToNode.length === 0) {
				debugWarn("treeExpansion", "Path is empty! Node might not be in tree yet.");
				return;
			}

			setOpenItems((prev) => {
				const newSet = new Set(prev);
				const sizeBefore = newSet.size;
				// Add all ancestors to open items (except the leaf node itself)
				pathToNode.forEach((id) => newSet.add(id));
				const itemsAdded = Array.from(newSet).filter((id) => !prev.has(id));
				debugLog("treeExpansion", "Updated openItems:", {
					sizeBefore,
					sizeAfter: newSet.size,
					added: itemsAdded,
					addedCount: itemsAdded.length,
					allOpen: Array.from(newSet),
				});

				// Always return the new set to ensure re-render even if no new items
				return newSet;
			});

			// Bring the selected node into view once its ancestors have expanded (#25). Only this tree,
			// and only when the node is off-screen ("nearest"): selecting a visible node doesn't scroll.
			// (Before, it always scrolled to the last tree item, so selecting any node jumped to the bottom.)
			const timer = setTimeout(() => {
				const item = treeRef.current?.querySelector<HTMLElement>(
					`[data-fui-tree-item-value="${CSS.escape(selectedNodeId)}"]`,
				);
				item?.scrollIntoView({ behavior: "smooth", block: "nearest" });
			}, 250);
			return () => clearTimeout(timer);
		}
		// Only a new selection (or an explicit reveal request) expands and scrolls: findPathToNode reads the current tree, and re-running
		// on every tree edit would keep re-expanding and scrolling while the user works (#65)
		// eslint-disable-next-line react-hooks/exhaustive-deps
	}, [selectedNodeId, revealSeq]);

	// Handle opening the Select Attributes dialog
	const handleOpenSelectAttributes = useCallback(
		async (entityNode: EntityNode | LinkEntityNode) => {
			const entityName = entityNode.name;
			const entityDisplayName = entityDisplayNameOf(entityName) ?? entityName;

			// Get currently selected attribute names
			const currentAttributeNames = entityNode.attributes.map((attr) => attr.name);

			// The attributes to offer, per the "Advanced Find only" setting (#57; cached by the loader)
			let attributes: AttributeMetadata[] = [];
			try {
				attributes = await loadEntityAttributes(entityName);
			} catch (error) {
				console.error("Failed to load attributes:", error);
			}

			setSelectAttrsEntityId(entityNode.id);
			setSelectAttrsDisplayName(entityDisplayName);
			setSelectAttrsAttributes(attributes);
			setSelectAttrsCurrentNames(currentAttributeNames);
			setSelectAttrsDialogOpen(true);
		},
		[],
	);

	// Handle applying selected attributes from dialog
	const handleApplySelectedAttributes = useCallback(
		(nodeId: NodeId, selectedAttributes: string[]) => {
			onUpdateAttributes(nodeId, selectedAttributes);
		},
		[onUpdateAttributes],
	);

	const handleOpenChange = (_event: unknown, data: TreeOpenChangeData) => {
		debugLog("treeExpansion", "handleOpenChange called:", {
			open: data.open,
			value: data.value,
			type: data.type,
			openItemsCount: data.openItems.size,
			openItems: Array.from(data.openItems),
		});
		// A click on the row, or Enter, only selects it: its conditions shouldn't disappear (#463, owner
		// decision 2026-12-16). The chevron ("ExpandIconClick") and the arrow keys open and close it.
		if (data.type === "Click") return;
		// data.openItems is already the updated Set from Fluent UI
		// Use it directly to respect user's expand/collapse actions
		setOpenItems(data.openItems as Set<NodeId>);
		// Remember a root the user collapsed (or opened again), for a query that comes back (#375)
		const value = data.value as NodeId;
		if (value === fetchQuery.id || value === fetchQuery.entity.id) {
			if (data.open) collapsedByUser.current.delete(value);
			else collapsedByUser.current.add(value);
		}
	};

	// ============ COMMANDS (#24, #282) ============

	// The root row's Change entity… popover (#280). Its row's commands stay while it's open: Fluent
	// unmounts a row's actions on mouse-out, which took the popover and its search with it (review).
	const [entityPickerOpen, setEntityPickerOpen] = useState(false);

	// After an entity change, focus goes to the root row once the tree has settled: the picker or
	// the dialog that had it is gone (#280 review)
	const latestRootId = useRef<NodeId | null>(null);
	latestRootId.current = fetchQuery.entity.id;
	useEffect(() => {
		const target = consumeRootFocus?.();
		if (target === undefined || target === false) return;
		let settled = 0;
		let frame = requestAnimationFrame(function tick() {
			settled = hasOpenPopup() ? 0 : settled + 1;
			if (settled < 3) {
				frame = requestAnimationFrame(tick);
				return;
			}
			// Back where the change started when that's still there (the Properties picker)
			if (target?.isConnected) {
				target.focus();
				return;
			}
			const id = latestRootId.current;
			if (id)
				treeRef.current
					?.querySelector<HTMLElement>(
						`[role="treeitem"][data-fui-tree-item-value="${CSS.escape(id)}"]`,
					)
					?.focus();
		});
		return () => cancelAnimationFrame(frame);
		// A new root (a change) or a bump (a cancel) is what starts it
		// eslint-disable-next-line react-hooks/exhaustive-deps
	}, [fetchQuery.entity.id, rootFocusSeq]);

	// After a delete, focus goes to the next row at the same level, else the parent (#186, owner
	// decision Q1): the deleted row, or the button or menu that deleted it, is gone
	const focusAfterDelete = useRef<NodeId | null>(null);
	const rowElement = (id: NodeId) =>
		treeRef.current?.querySelector<HTMLElement>(
			`[role="treeitem"][data-fui-tree-item-value="${CSS.escape(id)}"]`,
		) ?? null;
	/** Each row's label as this render shows it, for the delete toast (#282) */
	const rowLabels = new Map<NodeId, string>();
	/** Deletes a node and what's inside it, at once: the toast offers Undo (#282, owner decision 1) */
	const deleteNode = (target: DeleteTarget) => {
		const item = rowElement(target.id);
		const level = item?.parentElement;
		const siblings = [...(level?.children ?? [])].filter(
			(el) => el.getAttribute("role") === "treeitem",
		);
		const next = item ? siblings[siblings.indexOf(item) + 1] : undefined;
		const parent = level?.closest('[role="treeitem"]');
		focusAfterDelete.current =
			(next ?? parent)?.getAttribute("data-fui-tree-item-value") ?? null;
		onRemoveNode(target, rowLabels.get(target.id) ?? "");
	};
	const duplicateNode = (id: NodeId) => onDuplicateNode(id, rowLabels.get(id) ?? "");
	const copyNode = (id: NodeId) => onCopyNode(id, rowLabels.get(id) ?? "");
	useEffect(() => {
		// This delete's target, taken now: a later change (an undo) cancels it rather than letting it
		// land late on a row nobody asked for
		const id = focusAfterDelete.current;
		if (!id) return;
		focusAfterDelete.current = null;
		// Once the menu (if any) has closed and the tree has settled
		let settled = 0;
		let frame = requestAnimationFrame(function tick() {
			settled = hasOpenPopup() ? 0 : settled + 1;
			if (settled < 3) {
				frame = requestAnimationFrame(tick);
				return;
			}
			rowElement(id)?.focus();
		});
		return () => cancelAnimationFrame(frame);
		// The tree changing (the delete landing) is what starts it
	}, [fetchQuery]);

	// Moving nodes (#213)
	const rowIcons = new Map<NodeId, ReactElement>();
	const movable = useMemo(() => movableNodes(fetchQuery), [fetchQuery]);
	const moveContext: MoveContext = {
		fetch: fetchQuery,
		columnFilterId,
		names: {
			row: (id) => rowLabels.get(id) ?? "",
			parent: (node) => containerName(node, entityDisplayNameOf, labels),
		},
	};
	const focusAfterMove = useRef<NodeId | null>(null);
	/** The branches it goes into open, so its row is there to show and take focus */
	const moved = (id: NodeId, { parentId }: Place) => {
		focusAfterMove.current = id;
		const open = [...findPathToNode(parentId), parentId];
		setOpenItems((prev) =>
			open.every((branch) => prev.has(branch)) ? prev : new Set([...prev, ...open]),
		);
	};
	const openBranch = (id: NodeId) =>
		setOpenItems((prev) => (prev.has(id) ? prev : new Set([...prev, id])));
	const moveNode = (id: NodeId, place: Place, title: string) => {
		moved(id, place);
		onMoveNode?.(id, place, title);
	};
	const treeMove = useTreeMove({
		ctx: moveContext,
		movable,
		treeRef,
		openItems,
		openBranch,
		iconOf: (id) => rowIcons.get(id),
		onMove: moveNode,
		onStep: (id, place) => {
			moved(id, place);
			onStepNode?.(id, place);
		},
	});
	// The row moved in the page, which drops its focus: it's back before the next key. Once the menu
	// that moved it, or the tree, has settled, it's given again if it went elsewhere: the menu goes with
	// the row it was on, and hands its focus on after this.
	useLayoutEffect(() => {
		const id = focusAfterMove.current;
		if (!id) return;
		focusAfterMove.current = null;
		const focusRow = () => {
			const row = rowElement(id);
			if (row && document.activeElement !== row) row.focus();
		};
		if (!hasOpenPopup()) focusRow();
		let settled = 0;
		let frame = requestAnimationFrame(function tick() {
			settled = hasOpenPopup() ? 0 : settled + 1;
			if (settled < 3) frame = requestAnimationFrame(tick);
			else focusRow();
		});
		return () => cancelAnimationFrame(frame);
		// The tree changing (the move landing) is what starts it
	}, [fetchQuery]);

	/** Opens the root row's picker (#280), wherever the tree is */
	const openChangeEntity = () => {
		if (!renderChangeEntity) return;
		// The root row is inside the query's row: open that first, so the root row and its popover show
		collapsedByUser.current.delete(fetchQuery.id);
		setOpenItems((prev) =>
			prev.has(fetchQuery.id) ? prev : new Set([...prev, fetchQuery.id]),
		);
		setEntityPickerOpen(true);
		requestAnimationFrame(() =>
			rowElement(fetchQuery.entity.id)?.scrollIntoView({ block: "nearest" }),
		);
	};

	// What the rows' menus do (#282)
	const menuActions: TreeMenuActions = {
		onAddAttribute,
		onAddAllAttributes,
		onAddOrder,
		onAddFilter,
		onAddSubfilter,
		onAddCondition,
		onAddLinkEntity,
		onFilterOnAttribute,
		onOrderByAttribute,
		onDuplicate: duplicateNode,
		onCopyFetchXml: copyNode,
		onSelectAttributes: (entity) => void handleOpenSelectAttributes(entity),
		// Once the menu has closed and handed focus back, so the picker keeps the focus it takes
		onChangeEntity: () => setTimeout(openChangeEntity, 0),
		onDelete: deleteNode,
	};

	// The tree toolbar's commands (#283)
	useImperativeHandle(controlRef, () => ({
		expandAll: () => {
			// This query's roots are open now; what's remembered of other queries' roots stays (#375)
			collapsedByUser.current.delete(fetchQuery.id);
			collapsedByUser.current.delete(fetchQuery.entity.id);
			setOpenItems(new Set(branchIds(fetchQuery)));
		},
		collapseAll: () => {
			// The query stays open and its root entity shows, closed (owner decision, 2026-12-14). Only
			// what this closes is remembered: this query coming back (Undo, Redo) keeps its root closed
			// and its query row open (#375).
			collapsedByUser.current.delete(fetchQuery.id);
			collapsedByUser.current.add(fetchQuery.entity.id);
			setOpenItems(new Set([fetchQuery.id]));
		},
		deleteNode,
		duplicateNode,
		copyNode,
		selectAttributes: (entity) => void handleOpenSelectAttributes(entity),
		openChangeEntity,
	}));

	const menuOf = (node: TreeRowNode) =>
		treeMenuFor(
			fetchQuery,
			node,
			labels === "logical" ? undefined : entityDisplayNameOf,
			sortIssueOf,
		);

	/** Opens the row's context menu at a point (right-click, Shift+F10 or the context-menu key) */
	const openContextMenu = (
		x: number,
		y: number,
		row: RowSpec,
		returnFocusTo: HTMLElement | null,
	) => {
		onNodeSelect(row.node.id);
		contextReturnFocus.current = returnFocusTo;
		setContextMenu({
			open: true,
			sections: menuOf(row.node),
			target: {
				getBoundingClientRect: () =>
					({
						x,
						y,
						top: y,
						left: x,
						bottom: y,
						right: x,
						width: 0,
						height: 0,
						toJSON: () => ({}),
					}) as DOMRect,
			},
		});
	};

	/**
	 * One tree row: its More actions button, the same menu on right-click and from the keyboard
	 * (#282), and a chevron only when it has items inside (#24)
	 */
	const renderRow = (row: RowSpec) => {
		const { id } = row.node;
		const children = row.children?.filter(Boolean) ?? [];
		const hasChildren = children.length > 0;
		const hasMenu = hasTreeMenu(row.node);
		const deleteTarget = deleteTargetOf(row.node);
		const findings = findingsByNode.get(id);
		rowLabels.set(id, row.label);
		rowIcons.set(id, row.icon);
		const moving = treeMove.moving?.id === id ? treeMove.moving.mode : undefined;
		return (
			<TreeItem
				key={id}
				itemType={hasChildren ? "branch" : "leaf"}
				value={id}
				aria-selected={id === selectedNodeId}
				// The caption is visual: screen readers hear the logical form once, as the description
				aria-description={row.caption}
				onKeyDownCapture={(e: React.KeyboardEvent<HTMLDivElement>) =>
					treeMove.onGripperKeyDown(id, e)
				}
				onKeyDown={(e: React.KeyboardEvent<HTMLDivElement>) => {
					// Only the focused row, not the rows it contains (keyboard events bubble up the tree)
					if (e.target !== e.currentTarget) return;
					// Alt+Up, Alt+Down and Space move it (#213)
					if (treeMove.onKeyDown(id, e)) return;
					// Enter selects the focused node, like a click (#229). Fluent still toggles a branch on Enter.
					if (e.key === "Enter") onNodeSelect(id);
					// Delete removes it, as its menu's Delete does (#186, owner decision Q1). Only on
					// the focused row, never while typing (WCAG 2.1.4).
					if (
						e.key === "Delete" &&
						deleteTarget &&
						!e.ctrlKey &&
						!e.metaKey &&
						!e.altKey &&
						!e.shiftKey
					) {
						e.preventDefault();
						// Held down, it would go on deleting the row focus moves to: once per press
						if (!e.repeat) deleteNode(deleteTarget);
						return;
					}
					if (!hasMenu) return;
					// Duplicate and Copy FetchXML for this node (#282), where the row's menu offers them
					const command = matches(e, "duplicateNode")
						? "duplicate"
						: matches(e, "copy") && !hasSelectedText()
							? "copy"
							: undefined;
					if (command) {
						const item = menuOf(row.node)
							.flatMap((section) => section.items)
							.find(({ key }) => key === command);
						// Ctrl+D is a browser key: nothing else should happen on a row without Duplicate
						e.preventDefault();
						// One that can't act says why (useTreeActions)
						if (item && !e.repeat) item.run(menuActions);
						return;
					}
					if (
						e.key === "ContextMenu" ||
						(e.shiftKey && e.key === "F10" && !e.ctrlKey && !e.altKey && !e.metaKey)
					) {
						e.preventDefault();
						const layout =
							e.currentTarget.querySelector<HTMLElement>(
								":scope > .fui-TreeItemLayout",
							) ?? e.currentTarget;
						const rect = layout.getBoundingClientRect();
						openContextMenu(rect.left + 24, rect.bottom, row, e.currentTarget);
					}
				}}
			>
				<TreeRowLayout
					className={mergeClasses(
						styles.layout,
						id === selectedNodeId && styles.selected,
						moving === "pointer" && styles.dragged,
						moving === "keyboard" && styles.pickedUp,
						moving === "keyboard" && id === selectedNodeId && styles.pickedUpSelected,
					)}
					main={{ className: styles.main }}
					iconBefore={row.icon}
					// Always shown, unlike the aside, which the row's commands replace on hover and focus:
					// the message stays in the row's accessible name (#283)
					iconAfter={
						findings
							? {
									className: styles.status,
									children: <TreeStatusIcon findings={findings} />,
								}
							: undefined
					}
					menu={hasMenu ? () => menuOf(row.node) : undefined}
					menuActions={menuActions}
					extraAction={row.extraAction}
					keepActions={row.keepActions || moving === "pointer"}
					gripper={
						movable.has(id)
							? {
									mark: id === selectedNodeId || !!moving,
									onPointerDown: (e) => treeMove.startDrag(id, e),
									wasDragged: treeMove.wasDragged,
									menu: () => (
										<MoveMenu
											ctx={moveContext}
											nodeId={id}
											onMove={(place) =>
												moveNode(
													id,
													place,
													movedText(moveContext, id, place),
												)
											}
										/>
									),
								}
							: undefined
					}
					aside={renderBadges(row.badges)}
					onClick={() => onNodeSelect(id)}
					onContextMenu={
						hasMenu
							? (e: React.MouseEvent<HTMLDivElement>) => {
									e.preventDefault();
									e.stopPropagation();
									openContextMenu(
										e.clientX,
										e.clientY,
										row,
										e.currentTarget.closest<HTMLElement>('[role="treeitem"]'),
									);
								}
							: undefined
					}
				>
					<TreeRowText
						label={row.label}
						caption={row.caption}
						showCaption={showCaptions}
						hint={row.hint}
						fullValue={row.labelTooltip}
					/>
				</TreeRowLayout>

				{hasChildren && <Tree>{children}</Tree>}
			</TreeItem>
		);
	};

	// ============ NODES ============

	/** A node's icon: colour by role, icon by node type (#230) */
	const nodeIcon = ({ role, icon }: TreeIcon) => (
		<TreeNodeIcon role={role} icon={icon} iconStyle={iconStyle} />
	);

	const renderFetchNode = (fetch: FetchNode) =>
		renderRow({
			node: fetch,
			icon: nodeIcon(NODE_ICONS.fetch),
			...readable({ label: "Fetch query", logical: "fetch" }),
			badges: badgeList(
				fetch.options.aggregate === true && { text: "Aggregate", color: "brand" },
				fetch.options.distinct && { text: "Distinct" },
				fetch.options.dataSource === "retained" && { text: "Retained" },
				(fetch.options.queryHints?.length ?? 0) > 0 && { text: "Hints" },
			),
			children: [renderEntityNode(fetch.entity)],
		});

	/** Children shared by <entity> and <link-entity> */
	const containerChildren = (container: EntityNode | LinkEntityNode) => [
		container.allAttributes?.enabled && renderAllAttributesNode(container.allAttributes),
		...container.attributes.map((attr) => renderAttributeNode(attr, container.name)),
		...container.orders.map((order) => renderOrderNode(order)),
		...container.filters.map((filter) => renderFilterNode(filter, container.name)),
		...container.links.map((link) => renderLinkEntityNode(link, container.name)),
	];

	/**
	 * A row's label and caption, and the tooltip of a value the label cut short (#283): display names
	 * first, or logical ones, by Settings › Tree labels (#442)
	 */
	const readable = (text: ReadableLabel) => {
		const { label, caption, fullValue } = labels === "logical" ? inLogicalNames(text) : text;
		return { label, caption, labelTooltip: fullValue };
	};

	// The root entity is the entity picker (#280): its display name with the logical name as caption,
	// and Change entity… beside More actions. It can't be deleted (New query replaces it).
	const renderEntityNode = (entity: EntityNode) => {
		return renderRow({
			node: entity,
			icon: nodeIcon(NODE_ICONS.entity),
			...readable(readableEntity(entity.name, entityDisplayNameOf(entity.name))),
			extraAction: renderChangeEntity?.(entity.name, {
				open: entityPickerOpen,
				onOpenChange: setEntityPickerOpen,
			}),
			keepActions: entityPickerOpen,
			children: containerChildren(entity),
		});
	};

	const renderAllAttributesNode = (node: AllAttributesNode) =>
		renderRow({
			node,
			icon: nodeIcon(NODE_ICONS.allAttributes),
			...readable({ label: "All attributes", logical: "all-attributes" }),
		});

	/** @param entityName - The entity / link-entity the attribute belongs to */
	const renderAttributeNode = (attr: AttributeNode, entityName: string) => {
		const meta = attributeMetadata?.get(entityName)?.get(attr.name);
		const badges: NodeBadge[] = [];
		// Calculated, rollup, formula and prompt columns (#230)
		const computed = sourceTypeBadge(meta);
		if (computed) badges.push({ text: computed });
		if (attr.groupby)
			badges.push({
				text: attr.dategrouping ? `Group by · ${attr.dategrouping}` : "Group by",
				color: "brand",
			});
		if (attr.aggregate)
			badges.push({ text: FUNCTION_TEXT[attr.aggregate] ?? attr.aggregate, color: "brand" });
		if (attr.aggregate === "countcolumn" && attr.distinct) badges.push({ text: "Unique" });
		if (attr.rowAggregate) badges.push({ text: "Child count" });
		return renderRow({
			node: attr,
			// The column type's icon (#230), the generic one while metadata loads; then its format's (#239)
			icon: nodeIcon({
				role: "column",
				icon: attributeIcon(meta, formatOf(entityName, meta)),
			}),
			...readable(readableAttribute(attr, meta)),
			badges,
		});
	};

	const renderOrderNode = (order: OrderNode) => {
		return renderRow({
			node: order,
			icon: nodeIcon(
				order.descending ? NODE_ICONS.orderDescending : NODE_ICONS.orderAscending,
			),
			// "Sort: Account Name ascending" (#283)
			...readable(
				readableOrder(order, metaOf(entities.get(order.id)?.name, order.attribute)),
			),
		});
	};

	const renderFilterNode = (filter: FilterNode, containerName: string): ReactElement =>
		renderRow({
			node: filter,
			icon: nodeIcon(NODE_ICONS.filter),
			// "All of these (and)" (#283)
			...readable(readableFilter(filter)),
			badges: badgeList(
				filter.hint === "union" && { text: "Union" },
				filter.isQuickFindFields && { text: "Quick find" },
			),
			children: [
				...filter.conditions.map((cond) => renderConditionNode(cond, containerName)),
				...filter.subfilters.map((subfilter) => renderFilterNode(subfilter, containerName)),
				...(filter.links ?? []).map((link) => renderLinkEntityNode(link, containerName)),
			],
		});

	/** @param containerName - The entity / link-entity of the condition's filter */
	const renderConditionNode = (condition: ConditionNode, containerName: string) => {
		// "Status equals Active" (#283): the entityname's link-entity when there is one
		const entityName = entities.get(condition.id)?.name ?? containerName;
		const meta = metaOf(entityName, condition.attribute);
		// Not what was loaded for display names before: the caption would depend on it (#442)
		const optionSet =
			labels === "logical"
				? undefined
				: optionSets.get(optionSetKey(entityName, condition.attribute));
		const label = readableCondition(condition, {
			attribute: meta && {
				...meta,
				...(optionSet && { OptionSet: optionSet }),
				Format: formatOf(entityName, meta),
			},
			valueofDisplayName: displayNameOf(metaOf(entityName, condition.valueof)),
		});

		return renderRow({
			node: condition,
			icon: nodeIcon(NODE_ICONS.condition),
			...readable(label),
		});
	};

	/** @param parentName - The entity / link-entity this link-entity joins from */
	const renderLinkEntityNode = (link: LinkEntityNode, parentName: string): ReactElement =>
		renderRow({
			node: link,
			icon: nodeIcon(NODE_ICONS.linkEntity),
			// "Contact (pc) · outer join" (#283); the caption names the lookup when there's no alias (#25)
			...readable(
				readableLink(link, entityDisplayNameOf(link.name), primaryIdOf(parentName)),
			),
			hint: showsNoAttributesHint(link) ? "(no attributes)" : undefined,
			children: containerChildren(link),
		});

	return (
		<div ref={treeRef} className={styles.container}>
			<Tree
				aria-label="Query tree"
				size={size}
				openItems={openItems}
				onOpenChange={handleOpenChange}
			>
				{renderFetchNode(fetchQuery)}
			</Tree>
			{treeMove.overlay}

			{/* Right-click, Shift+F10 and the Menu key: the row's menu (#24, #282) */}
			<Menu
				open={contextMenu.open}
				onOpenChange={(_, data) => {
					setContextMenu((current) => ({ ...current, open: data.open }));
					if (!data.open) {
						// Back to the row, unless the chosen item moved the focus (a dialog)
						const row = contextReturnFocus.current;
						requestAnimationFrame(() => {
							if (
								row?.isConnected &&
								(!document.activeElement ||
									document.activeElement === document.body)
							)
								row.focus();
						});
					}
				}}
				positioning={{ target: contextMenu.target, position: "below", align: "start" }}
			>
				<MenuPopover>
					<MenuList>
						<TreeMenu sections={contextMenu.sections} actions={menuActions} />
					</MenuList>
				</MenuPopover>
			</Menu>

			<SelectAttributesDialog
				open={selectAttrsDialogOpen}
				onOpenChange={setSelectAttrsDialogOpen}
				entityDisplayName={selectAttrsDisplayName}
				nodeId={selectAttrsEntityId || ""}
				attributes={selectAttrsAttributes}
				selectedAttributeNames={selectAttrsCurrentNames}
				onApply={handleApplySelectedAttributes}
			/>
		</div>
	);
}
