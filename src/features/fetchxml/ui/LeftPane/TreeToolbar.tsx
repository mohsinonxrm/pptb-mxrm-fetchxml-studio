/**
 * The tree toolbar (#192, #283; design D): Add, Delete, Undo, Redo and More above the query tree, in
 * the docked pane and the tree peek. A shared overflow toolbar (#232): in a narrow pane Redo moves
 * into More first, then Undo, then Delete, then Add (priorities Redo 60, Undo 70, Delete 90, Add
 * 100). More always holds Expand all, Collapse all and Change entity… (#283, owner decision 1).
 *
 * - Add lists what the selected node's "+" lists (treeAddItems), until #282's shared menu replaces it.
 * - Delete runs what the row's Delete runs: the confirmation for a node with items inside, then the
 *   focus moves on. The query and the root entity can't be deleted, and say so.
 * - Undo and Redo are icon-only, their Tooltip names the step ("Undo: Delete filter (Ctrl+Z)").
 *
 * Commands that can't act stay focusable, with the reason (#232's disabledReason, WithReason in More).
 * While the tree itself couldn't be shown (its error boundary's fallback), the commands that need it
 * (Delete, Select attributes…, Expand all, Collapse all, Change entity…) say so.
 *
 * Hidden before there's a query (the first-run picker), as in the design, but not while there's a
 * step to redo: undoing the first entity pick leaves no query, and Redo has to stay reachable.
 */
import { Fragment, type ReactElement } from "react";
import { MenuDivider, MenuItem, MenuList } from "@fluentui/react-components";
import {
	Add20Filled,
	Add20Regular,
	ArrowRedo20Filled,
	ArrowRedo20Regular,
	ArrowSwap20Regular,
	ArrowUndo20Filled,
	ArrowUndo20Regular,
	ChevronDoubleDown20Regular,
	ChevronDoubleUp20Regular,
	Delete20Filled,
	Delete20Regular,
	bundleIcon,
} from "@fluentui/react-icons";
import { OverflowToolbar, type BarCommand } from "../../../../shared/components/commandBar";
import { formatKeys, getEntry } from "../../../../app/shortcuts/registry";
import { deleteTargetOf, type DeleteTarget, type TreeRowNode } from "../../model/treeLabels";
import { withReason } from "../../../../shared/components/WithReason";
import { addItemsFor, renderAddMenuItems, type TreeAddHandlers } from "./treeAddItems";

const AddIcon = bundleIcon(Add20Filled, Add20Regular);
const DeleteIcon = bundleIcon(Delete20Filled, Delete20Regular);
const UndoIcon = bundleIcon(ArrowUndo20Filled, ArrowUndo20Regular);
const RedoIcon = bundleIcon(ArrowRedo20Filled, ArrowRedo20Regular);

/** Why Add and Delete can't act (#283) */
const TREE_TOOLBAR_REASONS = {
	noQuery: "Choose an entity first",
	addNothing: "Select an entity, a link-entity or a filter to add to it",
	deleteNothing: "Select an item in the tree to delete it",
	deleteQuery: "The query can't be deleted. Use New instead",
	deleteRoot: "The root entity can't be deleted. Use Change entity… instead",
	// The query tree's error boundary title (AppShell)
	treeNotShown: "The query tree couldn't be shown",
} as const;

/** What the toolbar asks of the tree, once there's a query */
export interface TreeToolbarTree {
	/** The selected node, which Add and Delete act on */
	selectedNode: TreeRowNode | null;
	/** What the Add items do: the same as the row's "+" */
	addHandlers: TreeAddHandlers;
	/** Deletes as the row's Delete does */
	onDelete: (target: DeleteTarget) => void;
	onExpandAll: () => void;
	onCollapseAll: () => void;
	/** Opens the root row's Change entity… (#280) */
	onChangeEntity: () => void;
	/**
	 * Is the tree on screen? False while its error boundary shows instead: Delete, Select
	 * attributes…, Expand all, Collapse all and Change entity… need it
	 */
	treeShown: boolean;
}

export interface TreeToolbarProps {
	/** Is there a query tree? */
	hasQuery: boolean;
	canUndo: boolean;
	canRedo: boolean;
	undoLabel: string | null;
	redoLabel: string | null;
	onUndo: () => void;
	onRedo: () => void;
	/** The tree's commands; without them (no query yet) Add and Delete wait for an entity */
	tree?: TreeToolbarTree;
}

/** "Undo: Delete filter (Ctrl+Z)", or plain "Undo" when there's nothing to undo (the reason follows) */
function commandLabel(verb: string, step: string | null, keys: string): string {
	return step ? `${verb}: ${step} (${keys})` : verb;
}

/** Why Delete can't act on the node, if it can't */
function deleteReason(node: TreeRowNode | null): string | undefined {
	if (!node) return TREE_TOOLBAR_REASONS.deleteNothing;
	if (node.type === "fetch") return TREE_TOOLBAR_REASONS.deleteQuery;
	if (node.type === "entity") return TREE_TOOLBAR_REASONS.deleteRoot;
	return undefined;
}

export function TreeToolbar({
	hasQuery,
	canUndo,
	canRedo,
	undoLabel,
	redoLabel,
	onUndo,
	onRedo,
	tree,
}: TreeToolbarProps) {
	if (!hasQuery && !canUndo && !canRedo) return null;
	const undoEntry = getEntry("undo");
	const redoEntry = getEntry("redo");

	const node = tree?.selectedNode ?? null;
	const notShown = tree && !tree.treeShown ? TREE_TOOLBAR_REASONS.treeNotShown : undefined;
	// Select attributes… opens the tree's own dialog
	const addItems =
		tree && node
			? addItemsFor(node, tree.addHandlers)?.map((item) =>
					item.key === "select" && notShown
						? { ...item, disabledReason: item.disabledReason ?? notShown }
						: item,
				)
			: undefined;
	const deleteTarget = tree && node ? deleteTargetOf(node) : undefined;

	const commands: BarCommand[] = [
		{
			id: "add",
			kind: "menu",
			group: "edit",
			label: "Add",
			icon: AddIcon,
			priority: 100,
			disabledReason: !tree
				? TREE_TOOLBAR_REASONS.noQuery
				: addItems?.length
					? undefined
					: TREE_TOOLBAR_REASONS.addNothing,
			menu: <MenuList>{addItems && renderAddMenuItems(addItems)}</MenuList>,
		},
		{
			id: "delete",
			kind: "button",
			group: "edit",
			label: "Delete",
			icon: DeleteIcon,
			iconOnly: true,
			danger: true,
			priority: 90,
			disabledReason: !tree ? TREE_TOOLBAR_REASONS.noQuery : (deleteReason(node) ?? notShown),
			onClick: () => {
				if (tree && deleteTarget) tree.onDelete(deleteTarget);
			},
		},
		{
			id: "undo",
			kind: "button",
			group: "history",
			label: commandLabel("Undo", undoLabel, formatKeys(undoEntry)[0]),
			icon: UndoIcon,
			iconOnly: true,
			priority: 70,
			disabledReason: canUndo ? undefined : "Nothing to undo",
			keyShortcuts: canUndo ? undoEntry.aria : undefined,
			onClick: onUndo,
		},
		{
			id: "redo",
			kind: "button",
			group: "history",
			label: commandLabel("Redo", redoLabel, formatKeys(redoEntry)[0]),
			icon: RedoIcon,
			iconOnly: true,
			priority: 60,
			disabledReason: canRedo ? undefined : "Nothing to redo",
			keyShortcuts: canRedo ? redoEntry.aria : undefined,
			onClick: onRedo,
		},
	];

	/** A More item that needs the tree: disabled with the reason while it isn't shown */
	const treeItem = (key: string, icon: ReactElement, label: string, onClick: () => void) => (
		<Fragment key={key}>
			{withReason(
				<MenuItem
					icon={icon}
					disabled={!!notShown}
					onClick={notShown ? undefined : onClick}
					{...(key === "change" ? { "aria-haspopup": "dialog" as const } : {})}
				>
					{label}
				</MenuItem>,
				notShown,
				"after",
			)}
		</Fragment>
	);
	// Change entity… opens its popover once More's menu has closed and handed focus back, so the
	// popover keeps the focus it moves into its picker (as OverflowToolbar does for its popovers)
	const moreExtra = tree && (
		<>
			{treeItem("expand", <ChevronDoubleDown20Regular />, "Expand all", tree.onExpandAll)}
			{treeItem("collapse", <ChevronDoubleUp20Regular />, "Collapse all", tree.onCollapseAll)}
			<MenuDivider />
			{treeItem("change", <ArrowSwap20Regular />, "Change entity…", () =>
				setTimeout(tree.onChangeEntity, 0),
			)}
		</>
	);

	return (
		<OverflowToolbar
			ariaLabel="Query tree commands"
			moreLabel="More tree commands"
			size="small"
			commands={commands}
			moreExtra={moreExtra || undefined}
		/>
	);
}
