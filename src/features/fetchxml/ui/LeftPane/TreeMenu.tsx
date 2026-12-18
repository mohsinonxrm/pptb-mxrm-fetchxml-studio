/**
 * Renders the query tree's menu (#282, model/treeMenu.ts) inside a MenuList: the row menus show
 * every section, the tree toolbar's Add only what can be added.
 */
import { Fragment, type ReactElement } from "react";
import {
	MenuDivider,
	MenuGroup,
	MenuGroupHeader,
	MenuItem,
	makeStyles,
	tokens,
} from "@fluentui/react-components";
import {
	ArrowSort20Regular,
	ArrowSwap20Regular,
	CheckboxChecked20Regular,
	ColumnTriple20Regular,
	Copy20Regular,
	Delete20Regular,
	DocumentCopy20Regular,
	Filter20Regular,
	FilterAdd20Regular,
	MathSymbols20Regular,
	TableLink20Regular,
	TextAdd20Regular,
} from "@fluentui/react-icons";
import type {
	TreeMenuActions,
	TreeMenuItem,
	TreeMenuItemKey,
	TreeMenuSection,
} from "../../model/treeMenu";
import { withReason } from "../../../../shared/components/WithReason";

const ICONS: Record<TreeMenuItemKey, ReactElement> = {
	"all-attributes": <ColumnTriple20Regular />,
	"select-attributes": <CheckboxChecked20Regular />,
	attribute: <TextAdd20Regular />,
	order: <ArrowSort20Regular />,
	filter: <Filter20Regular />,
	condition: <MathSymbols20Regular />,
	"sub-filter": <FilterAdd20Regular />,
	"link-entity": <TableLink20Regular />,
	"filter-on": <Filter20Regular />,
	"order-by": <ArrowSort20Regular />,
	"change-entity": <ArrowSwap20Regular />,
	duplicate: <DocumentCopy20Regular />,
	copy: <Copy20Regular />,
	delete: <Delete20Regular />,
};

const useStyles = makeStyles({
	// As the command bars' danger commands (OverflowToolbar); the icon too, which Fluent tints on hover
	danger: {
		color: tokens.colorStatusDangerForeground1,
		":hover": { color: tokens.colorStatusDangerForeground1 },
		":hover:active": { color: tokens.colorStatusDangerForeground1 },
		"& svg": { color: tokens.colorStatusDangerForeground1 },
		"@media (forced-colors: active)": {
			color: "ButtonText",
			"& svg": { color: "ButtonText" },
		},
	},
});

export interface TreeMenuProps {
	sections: TreeMenuSection[];
	actions: TreeMenuActions;
}

export function TreeMenu({ sections, actions }: TreeMenuProps) {
	const styles = useStyles();
	const renderItem = (item: TreeMenuItem) => (
		<Fragment key={item.key}>
			{withReason(
				<MenuItem
					icon={ICONS[item.key]}
					secondaryContent={item.shortcut}
					className={item.danger && !item.disabledReason ? styles.danger : undefined}
					disabled={!!item.disabledReason}
					onClick={() => item.run(actions)}
					{...(item.opensDialog && { "aria-haspopup": "dialog" as const })}
				>
					{item.label}
				</MenuItem>,
				item.disabledReason,
				"after",
			)}
		</Fragment>
	);
	return (
		<>
			{sections.map((section, i) => (
				<Fragment key={section.key}>
					{i > 0 && <MenuDivider />}
					{section.header ? (
						<MenuGroup>
							<MenuGroupHeader>{section.header}</MenuGroupHeader>
							{section.items.map(renderItem)}
						</MenuGroup>
					) : (
						section.items.map(renderItem)
					)}
				</Fragment>
			))}
		</>
	);
}
