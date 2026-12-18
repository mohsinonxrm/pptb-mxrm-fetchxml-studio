/**
 * The Properties header (#284, design D): the node's icon and name as the pane's heading ("Condition ·
 * Annual Revenue"), its errors, the row's menu (Duplicate, Copy FetchXML, Delete, as the tree's, #282)
 * and the path to it, whose parts select those nodes. In the Properties drawer the drawer's title names
 * the node, so only the path shows.
 */
import { Fragment, useState, type ReactNode } from "react";
import {
	Badge,
	Breadcrumb,
	BreadcrumbButton,
	BreadcrumbDivider,
	BreadcrumbItem,
	Button,
	Menu,
	MenuList,
	MenuPopover,
	MenuTrigger,
	Subtitle2,
	Tooltip,
	makeStyles,
	tokens,
} from "@fluentui/react-components";
import { MoreHorizontal20Regular } from "@fluentui/react-icons";
import type { NodeId } from "../../../model/nodes";
import type { TreeMenuActions, TreeMenuSection } from "../../../model/treeMenu";
import { TreeMenu } from "../TreeMenu";

const useStyles = makeStyles({
	header: {
		display: "flex",
		flexDirection: "column",
		gap: tokens.spacingVerticalXXS,
		padding: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM} ${tokens.spacingVerticalXS}`,
		borderBottom: `${tokens.strokeWidthThin} solid ${tokens.colorNeutralStroke2}`,
	},
	titleRow: {
		display: "flex",
		alignItems: "center",
		gap: tokens.spacingHorizontalS,
		minWidth: 0,
		"& > svg, & > span[data-icon]": { flexShrink: 0 },
	},
	title: {
		margin: 0,
		flexGrow: 1,
		minWidth: 0,
		overflow: "hidden",
		whiteSpace: "nowrap",
		textOverflow: "ellipsis",
	},
	end: { flexShrink: 0, display: "flex", alignItems: "center", gap: tokens.spacingHorizontalXS },
	crumbs: { minWidth: 0 },
	// The list is the flex row: a deep path wraps in a narrow pane
	crumbList: { flexWrap: "wrap" },
	pathOnly: { padding: `${tokens.spacingVerticalXS} ${tokens.spacingHorizontalM}` },
});

export interface InspectorHeaderProps {
	icon: ReactNode;
	title: string;
	path: { id: NodeId; label: string }[];
	onSelect: (id: NodeId) => void;
	errorCount: number;
	/** The node's menu: its own commands and Delete; none for the query */
	menu?: () => TreeMenuSection[];
	menuActions: TreeMenuActions;
	/** The node's kind, lower case, for the menu button's name: "More actions for this condition" */
	kind?: string;
	/** In the drawer, whose title names the node */
	pathOnly?: boolean;
	/** Beside the menu: the pop-out pane's pin */
	extra?: ReactNode;
}

export function InspectorHeader({
	icon,
	title,
	path,
	onSelect,
	errorCount,
	menu,
	menuActions,
	pathOnly = false,
	extra,
	kind,
}: InspectorHeaderProps) {
	const styles = useStyles();
	const [sections, setSections] = useState<TreeMenuSection[] | null>(null);
	const crumbs = path.length > 1 && (
		<Breadcrumb
			size="small"
			aria-label="Path to this node"
			className={styles.crumbs}
			list={{ className: styles.crumbList }}
		>
			{path.map((part, i) => (
				<Fragment key={part.id}>
					<BreadcrumbItem>
						<BreadcrumbButton
							current={i === path.length - 1}
							onClick={() => i < path.length - 1 && onSelect(part.id)}
						>
							{part.label}
						</BreadcrumbButton>
					</BreadcrumbItem>
					{i < path.length - 1 && <BreadcrumbDivider />}
				</Fragment>
			))}
		</Breadcrumb>
	);
	if (pathOnly) return crumbs ? <div className={styles.pathOnly}>{crumbs}</div> : null;
	return (
		<div className={styles.header}>
			<div className={styles.titleRow}>
				{icon}
				<Subtitle2 as="h2" className={styles.title} title={title}>
					{title}
				</Subtitle2>
				<span className={styles.end}>
					{errorCount > 0 && (
						<Badge appearance="tint" color="danger" shape="rounded">
							{errorCount === 1 ? "1 error" : `${errorCount} errors`}
						</Badge>
					)}
					{menu && (
						<Menu
							open={sections !== null}
							onOpenChange={(_, data) => setSections(data.open ? menu() : null)}
							positioning="below-end"
						>
							<MenuTrigger disableButtonEnhancement>
								<Tooltip
									content={
										kind ? `More actions for this ${kind}` : "More actions"
									}
									relationship="label"
								>
									<Button
										appearance="subtle"
										size="small"
										icon={<MoreHorizontal20Regular />}
									/>
								</Tooltip>
							</MenuTrigger>
							<MenuPopover>
								<MenuList>
									<TreeMenu sections={sections ?? []} actions={menuActions} />
								</MenuList>
							</MenuPopover>
						</Menu>
					)}
					{extra}
				</span>
			</div>
			{crumbs}
		</div>
	);
}
