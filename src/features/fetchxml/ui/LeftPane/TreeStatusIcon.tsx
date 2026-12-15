/**
 * A tree row's problems (#283): the query-rule errors and warnings Properties shows (owner decision
 * 3; info findings and Advisories-only items stay out). Shaped icons, not colour alone: a circle
 * for an error, a triangle for a warning. When several apply, the worst one shows and every message
 * is in its accessible name ("Error: …") and its tooltip.
 */
import { Tooltip, makeStyles, mergeClasses, tokens } from "@fluentui/react-components";
import { ErrorCircle16Filled, Warning16Filled } from "@fluentui/react-icons";

export interface TreeStatusFinding {
	severity: "error" | "warning";
	message: string;
}

const useStyles = makeStyles({
	icon: {
		display: "inline-flex",
		alignItems: "center",
		// Windows high contrast: the system text colour; the shapes tell them apart
		"@media (forced-colors: active)": {
			color: "CanvasText",
		},
	},
	// Fluent 2 status colours
	error: { color: tokens.colorStatusDangerForeground1 },
	warning: { color: tokens.colorStatusWarningForeground3 },
});

/** "Error: …" / "Warning: …", errors first */
function statusLines(findings: TreeStatusFinding[]): string[] {
	return [
		...findings.filter((f) => f.severity === "error"),
		...findings.filter((f) => f.severity === "warning"),
	].map((f) => `${f.severity === "error" ? "Error" : "Warning"}: ${f.message}`);
}

export function TreeStatusIcon({ findings }: { findings: TreeStatusFinding[] }) {
	const styles = useStyles();
	if (findings.length === 0) return null;
	const isError = findings.some((f) => f.severity === "error");
	const lines = statusLines(findings);
	return (
		<Tooltip
			relationship="description"
			content={
				<>
					{lines.map((line, i) => (
						<div key={i}>{line}</div>
					))}
				</>
			}
		>
			<span
				role="img"
				aria-label={lines.join(" ")}
				className={mergeClasses(styles.icon, isError ? styles.error : styles.warning)}
			>
				{isError ? <ErrorCircle16Filled /> : <Warning16Filled />}
			</span>
		</Tooltip>
	);
}
