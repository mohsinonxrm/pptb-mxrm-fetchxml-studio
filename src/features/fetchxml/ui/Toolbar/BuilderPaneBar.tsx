/**
 * The builder pane's bar (#281): the scope chip, then the pane's own command (Collapse, or Pin in a
 * peek, #234), above the tree. A Fluent Toolbar in Overflow, as in the design (variation D, screen
 * 2): when the bar is too narrow, the chip compresses to an icon-only chip that opens the same
 * popover. The pane command never overflows.
 *
 * The bar uses Fluent's Overflow directly rather than the shared OverflowToolbar (#232): that one
 * takes BarCommands (button, menu, split, toggle, popover), and the chip has two looks that share one
 * popover and a teaching popover, so it can't be described as one.
 */
import type { ReactNode } from "react";
import { Overflow, Toolbar, makeStyles, tokens } from "@fluentui/react-components";
import { ScopeChip, type ScopeChipProps } from "./ScopeChip";

/**
 * Room Overflow leaves at the bar's end before the chip compresses: the pane command (a 24 px small
 * button), the gap before it, and a little air.
 */
export const PANE_BAR_END_PX = 44;

const useStyles = makeStyles({
	tools: {
		display: "flex",
		alignItems: "center",
		gap: tokens.spacingHorizontalXS,
		width: "100%",
		minWidth: 0,
		padding: 0,
	},
	// The chip sits at the start, the pane command at the end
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
		<Overflow padding={action ? PANE_BAR_END_PX : 8}>
			<Toolbar size="small" aria-label="Builder pane" className={styles.tools}>
				{/* The same slot with or without the chip, so the pane command keeps its element (and
				    focus) when access has been checked (#234) */}
				{chip ? <ScopeChip {...chip} /> : <span />}
				{action ? <span className={styles.end}>{action}</span> : null}
			</Toolbar>
		</Overflow>
	);
}
