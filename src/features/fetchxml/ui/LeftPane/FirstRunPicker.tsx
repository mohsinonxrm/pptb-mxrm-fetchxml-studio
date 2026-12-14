/**
 * First run (#280): before there's a query, the top of the tree is the entity picker, with the
 * entity icon where the root will be. Picking an entity starts the query.
 */
import { Text, makeStyles, tokens, useId } from "@fluentui/react-components";
import { TreeNodeIcon } from "./TreeNodeIcon";
import { NODE_ICONS, type TreeIconStyle } from "../../model/treeIcons";
import { entityPickerHint, useEntityScope } from "../../state/entityScopeContext";
import { EntityPicker } from "./EntityPicker";
import { usePptbContext } from "../../../../shared/hooks/usePptbContext";

const useStyles = makeStyles({
	container: {
		display: "flex",
		flexDirection: "column",
		gap: tokens.spacingVerticalS,
		padding: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM}`,
	},
	row: {
		display: "flex",
		alignItems: "center",
		gap: tokens.spacingHorizontalS,
		minWidth: 0,
	},
	picker: {
		flex: 1,
		minWidth: 0,
	},
	hint: {
		color: tokens.colorNeutralForeground3,
		fontSize: tokens.fontSizeBase200,
	},
	text: {
		color: tokens.colorNeutralForeground2,
	},
});

export function FirstRunPicker({ iconStyle }: { iconStyle?: TreeIconStyle }) {
	const styles = useStyles();
	const scope = useEntityScope();
	const { connected } = usePptbContext();
	const hintId = useId("first-run-hint");
	return (
		<div className={styles.container}>
			<div className={styles.row}>
				<TreeNodeIcon
					role={NODE_ICONS.entity.role}
					icon={NODE_ICONS.entity.icon}
					iconStyle={iconStyle ?? "tinted"}
				/>
				<div className={styles.picker}>
					<EntityPicker
						value={null}
						ariaLabel="Choose an entity"
						ariaDescribedBy={hintId}
						placeholder="Choose an entity…"
						onPick={scope.changeEntity}
					/>
				</div>
			</div>
			{/* The pane bar above says when access is being checked or missing (ScopeBar) */}
			{!scope.accessLoading && !scope.noAccessMode && (
				<Text id={hintId} className={styles.hint}>
					{connected ? entityPickerHint(scope) : "Not connected"}
				</Text>
			)}
			<Text className={styles.text}>
				Choose an entity at the top of the tree to start a query.
			</Text>
		</div>
	);
}
