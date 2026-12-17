/**
 * The tree toolbar (#192, #283; design D): Add, Delete, Undo, Redo and More above the query tree, in
 * the docked pane and the tree peek. A shared overflow toolbar (#232): in a narrow pane Redo moves
 * into More first, then Undo, then Delete, then Add (priorities Redo 60, Undo 70, Delete 90, Add
 * 100). More always holds Expand all, Collapse all and Change entity… (#283, owner decision 1).
 *
 * - Add lists the "add" part of the selected node's menu, and Delete runs its Delete, with its reason
 *   when it can't (#282, model/treeMenu.ts): the same definition the row's own menus show.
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
import type { FetchNode } from "../../model/nodes";
import type { TreeRowNode } from "../../model/treeLabels";
import { treeMenuFor, type TreeMenuActions, type TreeMenuSection } from "../../model/treeMenu";
import type { TreeLabels } from "../../model/displaySettings";
import { entityDisplayNameOf, sortIssueOf } from "../../state/cache";
import { withReason } from "../../../../shared/components/WithReason";
import { TreeMenu } from "./TreeMenu";

const AddIcon = bundleIcon(Add20Filled, Add20Regular);
const DeleteIcon = bundleIcon(Delete20Filled, Delete20Regular);
const UndoIcon = bundleIcon(ArrowUndo20Filled, ArrowUndo20Regular);
const RedoIcon = bundleIcon(ArrowRedo20Filled, ArrowRedo20Regular);

/** Why Add and Delete can't act (#283) */
const TREE_TOOLBAR_REASONS = {
	noQuery: "Choose an entity first",
	addNoSelection: "Select an item in the tree to add to it",
	addNothing: "Nothing can be added to the query or to All attributes. Select another item",
	deleteNothing: "Select an item in the tree to delete it",
	deleteQuery: "The query can't be deleted. Use New instead",
	// The query tree's error boundary title (AppShell)
	treeNotShown: "The query tree couldn't be shown",
} as const;

/** What the toolbar asks of the tree, once there's a query */
export interface TreeToolbarTree {
	fetchQuery: FetchNode;
	/** What the tree's rows show first: Add's header names what it adds to the same way (#442) */
	labels?: TreeLabels;
	/** The selected node, which Add and Delete act on */
	selectedNode: TreeRowNode | null;
	/** What the node's menu does, as from its row (#282); More's Change entity… too */
	actions: TreeMenuActions;
	onExpandAll: () => void;
	onCollapseAll: () => void;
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
	// The selected node's menu, as its row shows it (#282)
	const menu =
		tree && node
			? treeMenuFor(
					tree.fetchQuery,
					node,
					tree.labels === "logical" ? undefined : entityDisplayNameOf,
					sortIssueOf,
				)
			: [];
	const addSections = menu
		.filter((section) => section.key === "add")
		.map((section): TreeMenuSection => ({
			...section,
			// Select attributes… opens the tree's own dialog
			items: section.items.map((item) =>
				item.key === "select-attributes" && notShown
					? { ...item, disabledReason: item.disabledReason ?? notShown }
					: item,
			),
		}));
	const deleteItem = menu.flatMap((s) => s.items).find((item) => item.key === "delete");
	const deleteReason = !node
		? TREE_TOOLBAR_REASONS.deleteNothing
		: deleteItem
			? deleteItem.disabledReason
			: TREE_TOOLBAR_REASONS.deleteQuery;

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
				: addSections.length
					? undefined
					: node
						? TREE_TOOLBAR_REASONS.addNothing
						: TREE_TOOLBAR_REASONS.addNoSelection,
			menu: (
				<MenuList>
					{tree && <TreeMenu sections={addSections} actions={tree.actions} />}
				</MenuList>
			),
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
			disabledReason: !tree ? TREE_TOOLBAR_REASONS.noQuery : (deleteReason ?? notShown),
			onClick: () => {
				if (tree) deleteItem?.run(tree.actions);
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
				setTimeout(tree.actions.onChangeEntity, 0),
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
