/**
 * A query tree row's layout with its commands (#282): the root's Change entity… and one More actions
 * button, which opens the same menu as a right-click on the row.
 *
 * Fluent shows a row's actions on hover and focus, and unmounts them when the pointer leaves, which
 * would take an open menu (or the root's popover, #280) with them. So their visibility is controlled
 * here, from the first render (Fluent decides controlled or not once), and held while one is open.
 * Each row keeps its own state, so pointing across the tree doesn't render the whole tree.
 */
import { useState, type ElementType, type ReactNode } from "react";
import {
	Button,
	Menu,
	MenuList,
	MenuPopover,
	MenuTrigger,
	Tooltip,
	TreeItemLayout,
	makeStyles,
	mergeClasses,
	tokens,
	type TreeItemLayoutProps,
} from "@fluentui/react-components";
import { MoreHorizontal20Regular, ReOrderDotsVertical16Regular } from "@fluentui/react-icons";
import type { TreeMenuActions, TreeMenuSection } from "../../model/treeMenu";
import { TreeMenu } from "./TreeMenu";

const useStyles = makeStyles({
	actions: {
		display: "flex",
		gap: "4px",
	},
	// The gripper is among the row's commands, for the keyboard and screen readers, and drawn in the
	// indent left of the chevron: the slot around it mustn't be what it's placed in
	actionsSlot: { position: "static" },
	gripper: {
		position: "absolute",
		top: 0,
		bottom: 0,
		insetInlineStart: `calc((var(--fluent-TreeItem--level, 1) - 1) * ${tokens.spacingHorizontalXXL} - 24px)`,
		width: "24px",
		minWidth: "24px",
		height: "100%",
		minHeight: "24px",
		padding: 0,
		zIndex: 1,
		touchAction: "none",
		color: tokens.colorNeutralForeground3,
	},
	gripperButton: { cursor: "grab" },
	// The selected row's, with nothing pointing at it: the button takes its place on hover and focus
	gripperMark: {
		display: "flex",
		alignItems: "center",
		justifyContent: "center",
		pointerEvents: "none",
		"@media (forced-colors: active)": { color: "HighlightText" },
	},
});

/**
 * The row's commands act on it without selecting it: deleting another row from its menu keeps the
 * selected one, and its Properties (#282). Their menus render in portals, and React events bubble
 * through those too: a click on an item would select the row again, over the node it had just added
 * (#24, #25), and a right-click on one would open the row's menu a second time.
 */
const stop = (e: React.MouseEvent) => e.stopPropagation();
const stopContextMenu = (e: React.MouseEvent) => {
	e.preventDefault();
	e.stopPropagation();
};

export interface TreeRowLayoutProps extends Omit<TreeItemLayoutProps, "actions"> {
	/** The row's menu, read when it opens; none for a row without commands */
	menu?: () => TreeMenuSection[];
	menuActions: TreeMenuActions;
	/** A command before More actions */
	extraAction?: ReactNode;
	/** The row's gripper (#213), for a row that can move */
	gripper?: {
		/** Shown without pointing at the row: it's selected, or being moved */
		mark: boolean;
		onPointerDown: (event: React.PointerEvent<HTMLElement>) => void;
		/** The click that ends a drag doesn't open the menu */
		wasDragged: () => boolean;
		/** The Move menu's items, read when it opens */
		menu: () => ReactNode;
	};
	/** Keeps the commands shown: a popover of extraAction is open */
	keepActions?: boolean;
}

export function TreeRowLayout({
	menu,
	menuActions,
	extraAction,
	gripper,
	keepActions = false,
	iconBefore,
	...layout
}: TreeRowLayoutProps) {
	const styles = useStyles();
	const [visible, setVisible] = useState(false);
	const [openMenu, setOpenMenu] = useState<TreeMenuSection[] | null>(null);
	const [moveMenuOpen, setMoveMenuOpen] = useState(false);
	const commandsShown = keepActions || openMenu !== null || moveMenuOpen || visible;
	return (
		<TreeItemLayout
			{...layout}
			iconBefore={
				<>
					{gripper?.mark && !commandsShown && (
						<span
							className={mergeClasses(styles.gripper, styles.gripperMark)}
							aria-hidden
						>
							<ReOrderDotsVertical16Regular />
						</span>
					)}
					{iconBefore as ReactNode}
				</>
			}
			actions={
				menu || extraAction
					? {
							className: styles.actionsSlot,
							visible: commandsShown,
							onVisibilityChange: (_, data) => setVisible(data.visible),
							// Fluent spreads the slot's props onto its <div>, the state ones too: visible and
							// onVisibilityChange are left out of what reaches the DOM (#439)
							children: (
								Slot: ElementType,
								{
									visible: _visible,
									onVisibilityChange: _onChange,
									...slot
								}: Record<string, unknown>,
							) => (
								<Slot {...slot}>
									<div className={`actions ${styles.actions}`} onClick={stop}>
										{gripper && (
											<Menu
												open={moveMenuOpen}
												onOpenChange={(_, data) =>
													setMoveMenuOpen(
														data.open && !gripper.wasDragged(),
													)
												}
											>
												<MenuTrigger disableButtonEnhancement>
													<Tooltip
														content="Drag to move, or click for options"
														relationship="description"
													>
														<Button
															className={mergeClasses(
																styles.gripper,
																styles.gripperButton,
															)}
															appearance="transparent"
															size="small"
															icon={<ReOrderDotsVertical16Regular />}
															aria-label="Move"
															data-gripper=""
															onPointerDown={gripper.onPointerDown}
														/>
													</Tooltip>
												</MenuTrigger>
												<MenuPopover onContextMenu={stopContextMenu}>
													<MenuList>
														{moveMenuOpen && gripper.menu()}
													</MenuList>
												</MenuPopover>
											</Menu>
										)}
										{extraAction}
										{menu && (
											<Menu
												open={openMenu !== null}
												onOpenChange={(_, data) =>
													setOpenMenu(data.open ? menu() : null)
												}
											>
												<MenuTrigger disableButtonEnhancement>
													<Tooltip
														content="More actions"
														relationship="label"
													>
														<Button
															appearance="subtle"
															size="small"
															icon={<MoreHorizontal20Regular />}
															aria-label="More actions"
														/>
													</Tooltip>
												</MenuTrigger>
												<MenuPopover onContextMenu={stopContextMenu}>
													<MenuList>
														<TreeMenu
															sections={openMenu ?? []}
															actions={menuActions}
														/>
													</MenuList>
												</MenuPopover>
											</Menu>
										)}
									</div>
								</Slot>
							),
						}
					: undefined
			}
		/>
	);
}
