/**
 * The gripper's menu (#213): what dragging does, with single clicks (WCAG 2.2 SC 2.5.7). Items that
 * can't act here stay, with the reason (owner decision 4).
 */
import { Fragment, type ReactElement } from "react";
import { Menu, MenuItem, MenuList, MenuPopover, MenuTrigger } from "@fluentui/react-components";
import {
	ArrowDown20Regular,
	ArrowDownload20Regular,
	ArrowUp20Regular,
	ArrowUpload20Regular,
	Filter20Regular,
} from "@fluentui/react-icons";
import { withReason } from "../../../../shared/components/WithReason";
import type { NodeId } from "../../model/nodes";
import {
	filterTargets,
	siblingMove,
	type MoveContext,
	type Place,
	type SiblingStep,
} from "../../model/treeMove";

const STEPS: { step: SiblingStep; label: string; icon: ReactElement; shortcut?: string }[] = [
	{ step: "up", label: "Move up", icon: <ArrowUp20Regular />, shortcut: "Alt+Up" },
	{ step: "down", label: "Move down", icon: <ArrowDown20Regular />, shortcut: "Alt+Down" },
	{ step: "top", label: "Move to top", icon: <ArrowUpload20Regular /> },
	{ step: "bottom", label: "Move to bottom", icon: <ArrowDownload20Regular /> },
];

export interface MoveMenuProps {
	ctx: MoveContext;
	nodeId: NodeId;
	onMove: (place: Place) => void;
}

export function MoveMenu({ ctx, nodeId, onMove }: MoveMenuProps) {
	const filters = filterTargets(ctx, nodeId);
	return (
		<>
			{STEPS.map(({ step, label, icon, shortcut }) => {
				const to = siblingMove(ctx, nodeId, step);
				const reason = "reason" in to ? to.reason : undefined;
				return (
					<Fragment key={step}>
						{withReason(
							<MenuItem
								icon={icon}
								secondaryContent={shortcut}
								disabled={!!reason}
								onClick={() => !("reason" in to) && onMove(to)}
							>
								{label}
							</MenuItem>,
							reason,
							"after",
						)}
					</Fragment>
				);
			})}
			{filters && "reason" in filters
				? withReason(
						<MenuItem icon={<Filter20Regular />} disabled>
							Move to filter
						</MenuItem>,
						filters.reason,
						"after",
					)
				: filters && (
						<Menu>
							<MenuTrigger disableButtonEnhancement>
								<MenuItem icon={<Filter20Regular />}>Move to filter</MenuItem>
							</MenuTrigger>
							<MenuPopover>
								<MenuList>
									{filters.map(({ filter, place }) => {
										// Filters can read the same: what's in one tells them apart
										const first = filter.conditions[0] ?? filter.subfilters[0];
										return (
											<MenuItem
												key={filter.id}
												icon={<Filter20Regular />}
												subText={
													first
														? `With ${ctx.names.row(first.id)}`
														: "Empty"
												}
												onClick={() => onMove(place)}
											>
												{ctx.names.parent(filter)}
											</MenuItem>
										);
									})}
								</MenuList>
							</MenuPopover>
						</Menu>
					)}
		</>
	);
}
