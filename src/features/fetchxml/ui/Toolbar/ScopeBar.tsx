/**
 * The top of the builder pane (#281, #280): the pane bar with the scope chip and the pane's command,
 * and, while access is checked or when there's none, why there's no chip. The Entity field that sat
 * below it is gone: the tree's root is the entity picker (#280).
 */
import type { ReactNode } from "react";
import { Spinner, makeStyles, tokens } from "@fluentui/react-components";
import { LockClosed20Regular } from "@fluentui/react-icons";
import { useEntityScope } from "../../state/entityScopeContext";
import { BuilderPaneBar } from "./BuilderPaneBar";

const useStyles = makeStyles({
	container: {
		display: "flex",
		flexDirection: "column",
		gap: "8px",
		padding: "8px 12px",
		borderBottom: `1px solid ${tokens.colorNeutralStroke1}`,
	},
	loading: {
		display: "flex",
		alignItems: "center",
		justifyContent: "center",
		padding: "16px",
	},
	noAccess: {
		padding: "8px 4px",
		color: tokens.colorNeutralForeground3,
		fontSize: "14px",
		textAlign: "center",
	},
});

export function ScopeBar({ action }: { action?: ReactNode }) {
	const styles = useStyles();
	const scope = useEntityScope();
	return (
		<div className={styles.container}>
			{/* The same bar while access is checked and after, so the pane command keeps its element
			    and focus (#234) */}
			<BuilderPaneBar chip={scope.chip} action={action} />
			{scope.accessLoading && (
				<div className={styles.loading}>
					<Spinner size="small" label="Checking access permissions…" />
				</div>
			)}
			{scope.noAccessMode && (
				<div className={styles.noAccess}>
					<LockClosed20Regular style={{ marginBottom: "8px" }} />
					<div>You don't have permission to read metadata (prvReadCustomization).</div>
					<div style={{ fontSize: "12px", marginTop: "4px" }}>
						Contact your system administrator to request access.
					</div>
				</div>
			)}
		</div>
	);
}
