/**
 * The builder pane's bar (#281): the scope chip, then the pane's own command (Collapse, or Pin in a
 * peek, #234), above the tree. A Fluent Toolbar in Overflow, as in the design (variation D, screen
 * 2): when the bar is too narrow, the chip compresses to an icon-only chip that opens the same
 * popover. The pane command never overflows: Overflow wraps only the chip's area, which takes the
 * room the command leaves, so no width has to be reserved for it. The chip truncates (with its
 * tooltip) down to 160 px before it compresses.
 *
 * The bar uses Fluent's Overflow directly rather than the shared OverflowToolbar (#232): that one
 * takes BarCommands (button, menu, split, toggle, popover), and the chip has two looks that share one
 * popover and a teaching popover, so it can't be described as one.
 */
import type { ReactNode } from "react";
import { Overflow, Toolbar, makeStyles, tokens } from "@fluentui/react-components";
import { ScopeChip, type ScopeChipProps } from "./ScopeChip";

const useStyles = makeStyles({
	tools: {
		display: "flex",
		alignItems: "center",
		gap: tokens.spacingHorizontalXS,
		width: "100%",
		minWidth: 0,
		padding: 0,
	},
	// The chip's area: Overflow's container, everything the pane command leaves
	chipArea: {
		display: "flex",
		alignItems: "center",
		flex: "1 1 auto",
		minWidth: 0,
		overflow: "hidden",
	},
	// The pane command, at the end
	end: {
		marginLeft: "auto",
		flexShrink: 0,
		display: "inline-flex",
	},
});

export interface BuilderPaneBarProps {
	/** The chip, once access has been checked; null while it's checked or when there's no access */
	chip: ScopeChipProps | null;
	/** The pane's own command: Collapse, or Pin in a peek (#234) */
	action?: ReactNode;
}

export function BuilderPaneBar({ chip, action }: BuilderPaneBarProps) {
	const styles = useStyles();
	return (
		<Toolbar size="small" aria-label="Builder pane" className={styles.tools}>
			<Overflow padding={0}>
				<div className={styles.chipArea}>
					{/* The same slot with or without the chip, so the pane command keeps its element
					    (and focus) when access has been checked (#234) */}
					{chip ? <ScopeChip {...chip} /> : <span />}
				</div>
			</Overflow>
			{action ? <span className={styles.end}>{action}</span> : null}
		</Toolbar>
	);
}
