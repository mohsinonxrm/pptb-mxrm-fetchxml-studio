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
								<div className={`actions ${styles.actions}`} onClick={stop}>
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
							),
						}
					: undefined
			}
		/>
	);
}
