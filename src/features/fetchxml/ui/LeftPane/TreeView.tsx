/**
 * Tree view for FetchXML query builder
 * Displays hierarchical structure: Entity -> Attributes, Orders, Filters, Link-Entities
 */

import {
	Fragment,
	useState,
	useEffect,
	useLayoutEffect,
	useCallback,
	useMemo,
	useRef,
	type ReactElement,
	type ReactNode,
} from "react";
import {
	Badge,
	Tree,
	TreeItem,
	TreeItemLayout,
	Button,
	Dialog,
	DialogActions,
	DialogBody,
	DialogContent,
	DialogSurface,
	DialogTitle,
	makeStyles,
	mergeClasses,
	Menu,
	MenuDivider,
	MenuTrigger,
	MenuPopover,
	MenuList,
	MenuItem,
	tokens,
	type PositioningVirtualElement,
	type TreeOpenChangeData,
} from "@fluentui/react-components";
import {
	ColumnTriple20Regular,
	CheckboxChecked20Regular,
	TextAdd20Regular,
	Filter20Regular,
	ArrowSort20Regular,
	MathSymbols20Regular,
	TableLink20Regular,
	Add20Regular,
	Delete20Regular,
} from "@fluentui/react-icons";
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
import { operatorRequiresValue } from "../../model/operators";
import { NON_RETURNING_LINK_TYPES, validateQueryRules } from "../../model/fetchxmlRules";
import {
	countDescendants,
	deleteConfirmationText,
	linkEntityLabel,
	showsNoAttributesHint,
} from "../../model/treeLabels";
import { debugLog, debugWarn } from "../../../../shared/utils/debug";
import { SelectAttributesDialog } from "../Dialogs/SelectAttributesDialog";
import { withReason } from "../../../../shared/components/WithReason";
import { metadataCache } from "../../state/cache";
import type { AttributeMetadata } from "../../api/pptbClient";
import {
	NODE_ICONS,
	attributeIcon,
	sourceTypeBadge,
	type TreeIcon,
	type TreeIconStyle,
} from "../../model/treeIcons";
import { TreeNodeIcon } from "./TreeNodeIcon";
import { loadEntityAttributes } from "../../api/dataverseMetadata";
import { hasOpenPopup } from "../../../../app/hooks/useShortcuts";

/**
 * Format a value for display, avoiding scientific notation for numbers
 */
function formatDisplayValue(val: unknown): string {
	if (typeof val === "number") {
		if (Math.abs(val) < 1e-10 && val !== 0) {
			// Very small numbers - use high precision
			return val.toFixed(20).replace(/\.?0+$/, "");
		} else if (Number.isInteger(val)) {
			// Integer - no decimal point needed
			return val.toString();
		} else {
			// Decimal - preserve precision but remove trailing zeros
			return val.toFixed(10).replace(/\.?0+$/, "");
		}
	}
	if (Array.isArray(val)) {
		// Format array values (for between, in, etc.)
		return val.map((v) => formatDisplayValue(v)).join(", ");
	}
	return String(val);
}

const useStyles = makeStyles({
	container: {
		flex: 1,
		overflow: "auto",
		padding: "8px",
		minHeight: 0, // Important for flex child with overflow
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
			// Add and Delete on the highlighted row. Only their colour: Fluent's own forced-colours
			// hover and focus styles still draw their borders and the hovered icon.
			"& .actions button": {
				color: "HighlightText",
			},
		},
	},
	actions: {
		display: "flex",
		gap: "4px",
		opacity: 0,
		transition: "opacity 0.2s",
		"&:focus-within": {
			opacity: 1,
		},
	},
	treeItemWithActions: {
		"&:hover .actions": {
			opacity: 1,
		},
	},
	badges: {
		display: "flex",
		gap: tokens.spacingHorizontalXXS,
		alignItems: "center",
	},
	// "(no attributes)" after a link-entity (#24)
	hint: {
		color: tokens.colorNeutralForeground4,
		marginLeft: "6px",
		fontStyle: "italic",
	},
	// The root entity's logical name after its display name (#280)
	caption: {
		marginLeft: tokens.spacingHorizontalXS,
		color: tokens.colorNeutralForeground3,
		fontSize: tokens.fontSizeBase200,
	},
	// Delete in the context menu (#24)
	danger: {
		color: tokens.colorPaletteRedForeground1,
		"& svg": {
			color: tokens.colorPaletteRedForeground1,
		},
	},
});

type NodeBadge = { text: string; color?: "danger" | "brand" | "informative"; title?: string };

/** The badges whose condition holds */
const badgeList = (...items: (NodeBadge | false | undefined)[]): NodeBadge[] =>
	items.filter((b): b is NodeBadge => !!b);

/** An item of a row's Add menu (#24) */
interface AddItem {
	key: string;
	label: string;
	icon: ReactElement;
	/** Why it can't be added here: the item is shown disabled, with this in its Tooltip (#279) */
	disabledReason?: string;
	onClick: () => void;
}

/** What a delete removes, for the confirmation (#24) */
interface DeleteTarget {
	id: NodeId;
	/** "Delete link-entity contact?" */
	title: string;
	/** Items inside the node: 0 deletes without asking */
	descendants: number;
}

/** One tree row */
interface RowSpec {
	id: NodeId;
	icon: ReactElement;
	label: ReactNode;
	/** Grey italic text after the label */
	hint?: string;
	/** Smaller secondary text after the label (the root entity's logical name, #280) */
	caption?: string;
	/** A row command before Add (the root entity's Change entity…, #280) */
	extraAction?: ReactNode;
	/**
	 * Set on the root row only: its commands' visibility is controlled, and kept on while this is true
	 * (a popover of theirs is open; Fluent hides them on mouse-out)
	 */
	keepActions?: boolean;
	badges?: NodeBadge[];
	addItems?: AddItem[];
	/** Omitted for rows that can't be deleted (the root entity) */
	deleteTarget?: DeleteTarget;
	children?: (ReactElement | false | undefined)[];
}

interface ContextMenuState {
	open: boolean;
	target?: PositioningVirtualElement;
	addItems?: AddItem[];
	deleteTarget?: DeleteTarget;
}

/** An entity's display name, from the cached metadata (#280) */
const entityDisplayNameOf = (logicalName: string): string | undefined =>
	(
		metadataCache.getEntityMetadata(logicalName) ??
		metadataCache.getAllEntityMetadata()?.find((e) => e.LogicalName === logicalName)
	)?.DisplayName?.UserLocalizedLabel?.Label || undefined;

/** The primary key of an entity, from the cached metadata */
const primaryIdOf = (logicalName: string): string | undefined =>
	metadataCache.getEntityMetadata(logicalName)?.PrimaryIdAttribute ??
	metadataCache.getAllEntityMetadata()?.find((e) => e.LogicalName === logicalName)
		?.PrimaryIdAttribute;

const FUNCTION_TEXT: Record<string, string> = {
	count: "Count",
	countcolumn: "Count values",
	sum: "Sum",
	avg: "Average",
	min: "Min",
	max: "Max",
};

interface TreeViewProps {
	fetchQuery: FetchNode;
	/** Fluent Tree size, from the grid and tree density (#228) */
	size?: "medium" | "small";
	/** Tinted or Color node icons, from Settings (#230) */
	iconStyle?: TreeIconStyle;
	/** Attribute metadata of the query's entities, for the attribute icons (#230) */
	attributeMetadata?: Map<string, Map<string, AttributeMetadata>>;
	selectedNodeId: NodeId | null;
	/** Bump to re-reveal the selected node (expand + scroll) even when the selection is unchanged */
	revealSeq?: number;
	onNodeSelect: (nodeId: NodeId) => void;
	onAddAttribute: (parentId: NodeId) => void;
	onAddAllAttributes: (parentId: NodeId) => void;
	onAddOrder: (parentId: NodeId) => void;
	onAddFilter: (parentId: NodeId) => void;
	onAddSubfilter: (filterId: NodeId) => void;
	onAddCondition: (filterId: NodeId) => void;
	onAddLinkEntity: (parentId: NodeId) => void;
	onRemoveNode: (nodeId: NodeId) => void;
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
}

export function TreeView({
	fetchQuery,
	size = "medium",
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
	onRemoveNode,
	onUpdateAttributes,
	renderChangeEntity,
	consumeRootFocus,
	rootFocusSeq = 0,
}: TreeViewProps) {
	const styles = useStyles();

	// Query-rule errors per node, the same ones the properties panel and Validate show (#90b)
	const errorsByNode = useMemo(() => {
		const map = new Map<NodeId, string[]>();
		for (const f of validateQueryRules(fetchQuery)) {
			if (f.severity !== "error") continue;
			map.set(f.nodeId, [...(map.get(f.nodeId) ?? []), f.message]);
		}
		return map;
	}, [fetchQuery]);

	const renderBadges = (nodeId: NodeId, badges: NodeBadge[] = []) => {
		const errors = errorsByNode.get(nodeId);
		const all = errors
			? [...badges, { text: "Error", color: "danger" as const, title: errors.join(" ") }]
			: badges;
		if (all.length === 0) return undefined;
		return (
			<span className={styles.badges}>
				{all.map((b) => (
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
	const treeRef = useRef<HTMLDivElement>(null);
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

	// The Add menus render in a portal inside the row, and React events bubble through portals: a
	// menu click reached the row's onClick and re-selected the row, so the node the menu had just
	// added (and selected) lost the selection (#24, #25)
	const stopRowSelect = (e: React.MouseEvent) => e.stopPropagation();

	// Right-click / Shift+F10 menu (#24): one menu for the tree, opened at the row
	const [contextMenu, setContextMenu] = useState<ContextMenuState>({ open: false });
	const contextReturnFocus = useRef<HTMLElement | null>(null);
	// A node with items inside waits for the confirmation (#24)
	const [pendingDelete, setPendingDelete] = useState<DeleteTarget | null>(null);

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
			const entityDisplayName =
				metadataCache.getEntityMetadata(entityName)?.DisplayName?.UserLocalizedLabel
					?.Label || entityName;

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

	// ============ ADD / DELETE (#24) ============

	// The root row's Change entity… popover (#280). Its row's commands stay while it's open: Fluent
	// unmounts a row's actions on mouse-out, which took the popover and its search with it (review).
	const [entityPickerOpen, setEntityPickerOpen] = useState(false);
	const [rootActionsVisible, setRootActionsVisible] = useState(false);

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
	const removeNode = (id: NodeId) => {
		const item = rowElement(id);
		const level = item?.parentElement;
		const siblings = [...(level?.children ?? [])].filter(
			(el) => el.getAttribute("role") === "treeitem",
		);
		const next = item ? siblings[siblings.indexOf(item) + 1] : undefined;
		const parent = level?.closest('[role="treeitem"]');
		focusAfterDelete.current =
			(next ?? parent)?.getAttribute("data-fui-tree-item-value") ?? null;
		onRemoveNode(id);
	};
	useEffect(() => {
		// This delete's target, taken now: a later change (an undo) cancels it rather than letting it
		// land late on a row nobody asked for
		const id = focusAfterDelete.current;
		if (!id) return;
		focusAfterDelete.current = null;
		// Once the confirmation (if any) has closed and the tree has settled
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

	/** Delete a node; one with items inside asks first (#24) */
	const requestDelete = (target: DeleteTarget) => {
		if (target.descendants > 0) setPendingDelete(target);
		else removeNode(target.id);
	};

	/** The Add items of an entity or link-entity, in the order of #24 */
	const entityAddItems = (entity: EntityNode | LinkEntityNode): AddItem[] => {
		// exists / in / any / not any / all / not all return nothing: attributes and orders fail (0x80041121)
		const canHaveAttributes =
			entity.type === "entity" || !NON_RETURNING_LINK_TYPES.has(entity.linkType);
		// Only one top-level filter per entity / link-entity
		const hasFilter = entity.filters.length > 0;
		const noAttributes = canHaveAttributes
			? undefined
			: `This ${entity.type === "link-entity" ? `"${entity.linkType}" ` : ""}link returns no attributes, so it can't have attributes or sorts`;
		const oneFilter = hasFilter
			? `This ${entity.type === "link-entity" ? "link-entity" : "entity"} already has a filter. Add conditions to it, or add a sub-filter`
			: undefined;
		return [
			{
				key: "all",
				label: "All attributes",
				icon: <ColumnTriple20Regular />,
				disabledReason: noAttributes,
				onClick: () => onAddAllAttributes(entity.id),
			},
			{
				key: "select",
				label: "Select attributes…",
				icon: <CheckboxChecked20Regular />,
				disabledReason: noAttributes,
				onClick: () => void handleOpenSelectAttributes(entity),
			},
			{
				key: "blank",
				label: "Blank attribute",
				icon: <TextAdd20Regular />,
				disabledReason: noAttributes,
				onClick: () => onAddAttribute(entity.id),
			},
			{
				key: "order",
				label: "Order by",
				icon: <ArrowSort20Regular />,
				disabledReason: noAttributes,
				onClick: () => onAddOrder(entity.id),
			},
			{
				key: "filter",
				label: "Filter",
				icon: <Filter20Regular />,
				disabledReason: oneFilter,
				onClick: () => onAddFilter(entity.id),
			},
			{
				key: "link",
				label: "Link-entity",
				icon: <TableLink20Regular />,
				onClick: () => onAddLinkEntity(entity.id),
			},
		];
	};

	const filterAddItems = (filter: FilterNode): AddItem[] => [
		{
			key: "condition",
			label: "Condition",
			icon: <MathSymbols20Regular />,
			onClick: () => onAddCondition(filter.id),
		},
		{
			key: "subfilter",
			label: "Sub-filter",
			icon: <Filter20Regular />,
			onClick: () => onAddSubfilter(filter.id),
		},
		{
			key: "link",
			label: "Link-entity (any/not any/all)",
			icon: <TableLink20Regular />,
			onClick: () => onAddLinkEntity(filter.id),
		},
	];

	const renderMenuItems = (items: AddItem[]) =>
		items.map((item) => (
			<Fragment key={item.key}>
				{withReason(
					<MenuItem
						icon={item.icon}
						disabled={!!item.disabledReason}
						onClick={item.onClick}
					>
						{item.label}
					</MenuItem>,
					item.disabledReason,
					"after",
				)}
			</Fragment>
		));

	/** Opens the row's context menu at a point (right-click, Shift+F10 or the context-menu key) */
	const openContextMenu = (
		x: number,
		y: number,
		row: RowSpec,
		returnFocusTo: HTMLElement | null,
	) => {
		onNodeSelect(row.id);
		contextReturnFocus.current = returnFocusTo;
		setContextMenu({
			open: true,
			addItems: row.addItems,
			deleteTarget: row.deleteTarget,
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
	 * One tree row: its Add menu and Delete button, the context menu, and a chevron only when it has
	 * items inside (#24)
	 */
	const renderRow = (row: RowSpec) => {
		const children = row.children?.filter(Boolean) ?? [];
		const hasChildren = children.length > 0;
		const hasContextMenu = !!row.addItems?.length || !!row.deleteTarget;
		return (
			<TreeItem
				key={row.id}
				itemType={hasChildren ? "branch" : "leaf"}
				value={row.id}
				aria-selected={row.id === selectedNodeId}
				className={styles.treeItemWithActions}
				onKeyDown={(e: React.KeyboardEvent<HTMLDivElement>) => {
					// Only the focused row, not the rows it contains (keyboard events bubble up the tree)
					if (e.target !== e.currentTarget) return;
					// Enter selects the focused node, like a click (#229). Fluent still toggles a branch on Enter.
					if (e.key === "Enter") onNodeSelect(row.id);
					// Delete removes it, as the row's Delete button does (#186, owner decision Q1). Only on
					// the focused row, never while typing (WCAG 2.1.4).
					if (
						e.key === "Delete" &&
						row.deleteTarget &&
						!e.ctrlKey &&
						!e.metaKey &&
						!e.altKey &&
						!e.shiftKey
					) {
						e.preventDefault();
						// Held down, it would go on deleting the row focus moves to: once per press
						if (!e.repeat) requestDelete(row.deleteTarget);
						return;
					}
					if (!hasContextMenu) return;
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
				<TreeItemLayout
					className={mergeClasses(row.id === selectedNodeId && styles.selected)}
					iconBefore={row.icon}
					actions={
						row.addItems || row.deleteTarget || row.extraAction
							? {
									// The root row's are always controlled (Fluent fixes that on the first render): shown
									// on hover or focus as usual, and kept while its Change entity… popover is open
									...(row.keepActions !== undefined && {
										visible: row.keepActions || rootActionsVisible,
										onVisibilityChange: (
											_: unknown,
											data: { visible: boolean },
										) => setRootActionsVisible(data.visible),
									}),
									children: (
										<div className="actions">
											{row.extraAction}
											{row.addItems && (
												<Menu>
													<MenuTrigger disableButtonEnhancement>
														<Button
															appearance="subtle"
															size="small"
															icon={<Add20Regular />}
															title="Add…"
															aria-label="Add…"
														/>
													</MenuTrigger>
													<MenuPopover onClick={stopRowSelect}>
														<MenuList>
															{renderMenuItems(row.addItems)}
														</MenuList>
													</MenuPopover>
												</Menu>
											)}
											{row.deleteTarget && (
												<Button
													appearance="subtle"
													size="small"
													icon={<Delete20Regular />}
													onClick={(e) => {
														e.stopPropagation();
														requestDelete(row.deleteTarget!);
													}}
													title="Delete"
													aria-label="Delete"
												/>
											)}
										</div>
									),
								}
							: undefined
					}
					aside={renderBadges(row.id, row.badges)}
					onClick={() => onNodeSelect(row.id)}
					onContextMenu={
						hasContextMenu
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
					{row.label}
					{/* A space, so the row reads "Account account", not "Accountaccount" (review) */}
					{row.caption && <span className={styles.caption}> {row.caption}</span>}
					{row.hint && <span className={styles.hint}>{row.hint}</span>}
				</TreeItemLayout>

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
			id: fetch.id,
			icon: nodeIcon(NODE_ICONS.fetch),
			label: "Fetch query",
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

	// The root entity is the entity picker (#280): its display name with the logical name as caption,
	// and Change entity… beside Add. No Delete (New query replaces it).
	const renderEntityNode = (entity: EntityNode) => {
		const displayName = entityDisplayNameOf(entity.name);
		return renderRow({
			id: entity.id,
			icon: nodeIcon(NODE_ICONS.entity),
			label: displayName ?? entity.name,
			caption: displayName && displayName !== entity.name ? entity.name : undefined,
			extraAction: renderChangeEntity?.(entity.name, {
				open: entityPickerOpen,
				onOpenChange: setEntityPickerOpen,
			}),
			keepActions: entityPickerOpen,
			addItems: entityAddItems(entity),
			children: containerChildren(entity),
		});
	};

	const renderAllAttributesNode = (node: AllAttributesNode) =>
		renderRow({
			id: node.id,
			icon: nodeIcon(NODE_ICONS.allAttributes),
			label: "All attributes",
			deleteTarget: { id: node.id, title: "Delete all attributes?", descendants: 0 },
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
			id: attr.id,
			// The column type's icon (#230); the generic one while metadata loads
			icon: nodeIcon({ role: "column", icon: attributeIcon(meta) }),
			label: attr.alias ? `${attr.name} (as ${attr.alias})` : attr.name,
			badges,
			deleteTarget: { id: attr.id, title: `Delete attribute ${attr.name}?`, descendants: 0 },
		});
	};

	const renderOrderNode = (order: OrderNode) => {
		const direction = order.descending ? "↓" : "↑";
		// Aggregate queries sort by alias (#90); show entityname prefix for link-entity orders
		const target = order.alias ? `${order.alias} (alias)` : (order.attribute ?? "");
		const displayName = order.entityname ? `${order.entityname}.${target}` : target;
		return renderRow({
			id: order.id,
			icon: nodeIcon(
				order.descending ? NODE_ICONS.orderDescending : NODE_ICONS.orderAscending,
			),
			label: `${displayName} ${direction}`,
			deleteTarget: { id: order.id, title: `Delete order ${displayName}?`, descendants: 0 },
		});
	};

	const renderFilterNode = (filter: FilterNode, containerName: string): ReactElement =>
		renderRow({
			id: filter.id,
			icon: nodeIcon(NODE_ICONS.filter),
			label: `Filter (${filter.conjunction})`,
			badges: badgeList(
				filter.hint === "union" && { text: "Union" },
				filter.isQuickFindFields && { text: "Quick find" },
			),
			addItems: filterAddItems(filter),
			deleteTarget: {
				id: filter.id,
				title: `Delete filter (${filter.conjunction})?`,
				descendants: countDescendants(filter),
			},
			children: [
				...filter.conditions.map((cond) => renderConditionNode(cond)),
				...filter.subfilters.map((subfilter) => renderFilterNode(subfilter, containerName)),
				...(filter.links ?? []).map((link) => renderLinkEntityNode(link, containerName)),
			],
		});

	const renderConditionNode = (condition: ConditionNode) => {
		// Format the display text based on operator and value
		const requiresValue = operatorRequiresValue(condition.operator);
		// Mid-edit a condition can have no attribute or operator yet (picking an attribute clears the
		// operator): say so instead of printing "undefined" (1.4.3)
		let displayText = `${condition.attribute || "(no attribute)"} ${condition.operator || "(no operator)"}`;

		if (requiresValue && condition.valueof) {
			// Compared to another attribute
			displayText += ` → ${condition.valueof}`;
		} else if (
			requiresValue &&
			condition.value !== undefined &&
			condition.value !== null &&
			condition.value !== ""
		) {
			displayText += ` = ${formatDisplayValue(condition.value)}`;
		}

		return renderRow({
			id: condition.id,
			icon: nodeIcon(NODE_ICONS.condition),
			label: displayText,
			deleteTarget: {
				id: condition.id,
				title: `Delete condition ${condition.attribute}?`,
				descendants: 0,
			},
		});
	};

	/** @param parentName - The entity / link-entity this link-entity joins from */
	const renderLinkEntityNode = (link: LinkEntityNode, parentName: string): ReactElement =>
		renderRow({
			id: link.id,
			icon: nodeIcon(NODE_ICONS.linkEntity),
			// Names the lookup when there's no alias (#25)
			label: linkEntityLabel(link, primaryIdOf(parentName)),
			hint: showsNoAttributesHint(link) ? "(no attributes)" : undefined,
			addItems: entityAddItems(link),
			deleteTarget: {
				id: link.id,
				title: `Delete link-entity ${link.alias || link.name}?`,
				descendants: countDescendants(link),
			},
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

			{/* Context menu: the row's Add items, then Delete (#24) */}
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
				<MenuPopover onClick={stopRowSelect}>
					<MenuList>
						{contextMenu.addItems && renderMenuItems(contextMenu.addItems)}
						{contextMenu.addItems && contextMenu.deleteTarget && <MenuDivider />}
						{contextMenu.deleteTarget && (
							<MenuItem
								className={styles.danger}
								icon={<Delete20Regular />}
								onClick={() =>
									contextMenu.deleteTarget &&
									requestDelete(contextMenu.deleteTarget)
								}
							>
								Delete
							</MenuItem>
						)}
					</MenuList>
				</MenuPopover>
			</Menu>

			{/* Deleting a node with items inside asks first (#24) */}
			<Dialog
				open={pendingDelete !== null}
				onOpenChange={(_, data) => !data.open && setPendingDelete(null)}
			>
				<DialogSurface>
					<DialogBody>
						<DialogTitle>{pendingDelete?.title}</DialogTitle>
						<DialogContent>
							{pendingDelete && deleteConfirmationText(pendingDelete.descendants)}
						</DialogContent>
						<DialogActions>
							<Button appearance="secondary" onClick={() => setPendingDelete(null)}>
								Cancel
							</Button>
							<Button
								appearance="primary"
								onClick={() => {
									if (pendingDelete) removeNode(pendingDelete.id);
									setPendingDelete(null);
								}}
							>
								Delete
							</Button>
						</DialogActions>
					</DialogBody>
				</DialogSurface>
			</Dialog>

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
