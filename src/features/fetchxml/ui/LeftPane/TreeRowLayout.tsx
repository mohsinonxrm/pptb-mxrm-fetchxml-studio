/**
 * A query tree row's layout with its commands (#282): the root's Change entity… and one More actions
 * button, which opens the same menu as a right-click on the row.
 *
 * Fluent shows a row's actions on hover and focus, and unmounts them when the pointer leaves, which
 * would take an open menu (or the root's popover, #280) with them. So their visibility is controlled
 * here, from the first render (Fluent decides controlled or not once), and held while one is open.
 * Each row keeps its own state, so pointing across the tree doesn't render the whole tree.
 */
import { useState, type ReactNode } from "react";
import {
	Button,
	Menu,
	MenuList,
	MenuPopover,
	MenuTrigger,
	Tooltip,
	TreeItemLayout,
	makeStyles,
	type TreeItemLayoutProps,
} from "@fluentui/react-components";
import { MoreHorizontal20Regular } from "@fluentui/react-icons";
import type { TreeMenuActions, TreeMenuSection } from "../../model/treeMenu";
import { TreeMenu } from "./TreeMenu";

const useStyles = makeStyles({
	actions: {
		display: "flex",
		gap: "4px",
	},
});

/**
 * The row menus render in a portal, and React events bubble through portals: a menu click reached the
 * row's onClick and re-selected the row, so the node the menu had just added (and selected) lost the
 * selection (#24, #25)
 */
const stopRowSelect = (e: React.MouseEvent) => e.stopPropagation();

export interface TreeRowLayoutProps extends Omit<TreeItemLayoutProps, "actions"> {
	/** The row's menu, read when it opens; none for a row without commands */
	menu?: () => TreeMenuSection[];
	menuActions: TreeMenuActions;
	/** A command before More actions */
	extraAction?: ReactNode;
	/** Keeps the commands shown: a popover of extraAction is open */
	keepActions?: boolean;
}

export function TreeRowLayout({
	menu,
	menuActions,
	extraAction,
	keepActions = false,
	...layout
}: TreeRowLayoutProps) {
	const styles = useStyles();
	const [visible, setVisible] = useState(false);
	const [openMenu, setOpenMenu] = useState<TreeMenuSection[] | null>(null);
	return (
		<TreeItemLayout
			{...layout}
			actions={
				menu || extraAction
					? {
							visible: keepActions || openMenu !== null || visible,
							onVisibilityChange: (_, data) => setVisible(data.visible),
							children: (
								<div className={`actions ${styles.actions}`}>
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
											<MenuPopover onClick={stopRowSelect}>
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
							),
						}
					: undefined
			}
		/>
	);
}
