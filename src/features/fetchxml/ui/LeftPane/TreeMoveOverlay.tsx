/**
 * What a move looks like while it's under way (#213): the line or the filter it would land in, the
 * label by the pointer, and the bar for a keyboard move. It keeps its own state, so following the
 * pointer doesn't render the tree. All of it is for the eye: the announcer says the same.
 */
import { useImperativeHandle, useState, type ReactNode, type Ref } from "react";
import { Caption1, Caption1Strong, Portal, makeStyles, tokens } from "@fluentui/react-components";
import { Prohibited16Regular } from "@fluentui/react-icons";

export interface MoveView {
	mode: "pointer" | "keyboard";
	/** 'condition', for the keyboard's bar */
	noun: string;
	label: string;
	icon: ReactNode;
	/** Where it would go, in words */
	where?: string;
	/** Why it can't go here */
	reason?: string;
	/** In the tree's scrolled content */
	line?: { top: number; left: number };
	into?: { top: number; left: number; width: number; height: number };
	/** The pointer, in the window */
	pointer?: { x: number; y: number };
}

export interface TreeMoveOverlayHandle {
	show: (view: MoveView | null) => void;
}

const useStyles = makeStyles({
	line: {
		position: "absolute",
		right: tokens.spacingHorizontalS,
		height: "2px",
		pointerEvents: "none",
		zIndex: 2,
		backgroundColor: tokens.colorCompoundBrandStroke,
		"::before": {
			content: '""',
			position: "absolute",
			left: "-6px",
			top: "-4px",
			width: "6px",
			height: "6px",
			borderRadius: tokens.borderRadiusCircular,
			border: `${tokens.strokeWidthThick} solid ${tokens.colorCompoundBrandStroke}`,
			backgroundColor: tokens.colorNeutralBackground1,
		},
		"@media (forced-colors: active)": {
			forcedColorAdjust: "none",
			backgroundColor: "Highlight",
			"::before": {
				border: `${tokens.strokeWidthThick} solid Highlight`,
				backgroundColor: "Canvas",
			},
		},
	},
	into: {
		position: "absolute",
		boxSizing: "border-box",
		pointerEvents: "none",
		zIndex: 2,
		borderRadius: tokens.borderRadiusMedium,
		border: `${tokens.strokeWidthThick} solid ${tokens.colorCompoundBrandStroke}`,
		"@media (forced-colors: active)": {
			border: `${tokens.strokeWidthThick} solid Highlight`,
		},
	},
	// Over everything while dragging: its cursor shows wherever the pointer is, and nothing under it
	// reacts to the pointer passing by
	layer: {
		position: "fixed",
		inset: 0,
		cursor: "grabbing",
		touchAction: "none",
	},
	refused: { cursor: "not-allowed" },
	label: {
		position: "fixed",
		pointerEvents: "none",
		maxWidth: "320px",
		boxSizing: "border-box",
		display: "flex",
		flexDirection: "column",
		gap: tokens.spacingVerticalXXS,
		padding: `${tokens.spacingVerticalXS} ${tokens.spacingHorizontalS}`,
		color: tokens.colorNeutralForeground1,
		backgroundColor: tokens.colorNeutralBackground1,
		borderRadius: tokens.borderRadiusMedium,
		border: `${tokens.strokeWidthThin} solid ${tokens.colorNeutralStroke1}`,
		boxShadow: tokens.shadow8,
	},
	name: {
		display: "flex",
		alignItems: "center",
		gap: tokens.spacingHorizontalXS,
		minWidth: 0,
		"& > :last-child": {
			overflow: "hidden",
			whiteSpace: "nowrap",
			textOverflow: "ellipsis",
		},
		"& svg": { flexShrink: 0 },
	},
	where: { color: tokens.colorNeutralForeground2 },
	reason: {
		display: "flex",
		gap: tokens.spacingHorizontalXS,
		color: tokens.colorStatusDangerForeground1,
		"& svg": { flexShrink: 0 },
	},
	bar: {
		position: "sticky",
		// Over the tree's own padding
		bottom: "-8px",
		zIndex: 3,
		display: "flex",
		flexDirection: "column",
		margin: "0 -8px -8px",
		padding: `${tokens.spacingVerticalXS} ${tokens.spacingHorizontalM}`,
		backgroundColor: tokens.colorNeutralBackground3,
		borderTop: `${tokens.strokeWidthThin} solid ${tokens.colorNeutralStroke2}`,
	},
});

export function TreeMoveOverlay({
	handle,
	onWheel,
}: {
	handle: Ref<TreeMoveOverlayHandle>;
	/** The layer is over the tree: scrolling it is passed on */
	onWheel: (deltaY: number) => void;
}) {
	const styles = useStyles();
	const [view, show] = useState<MoveView | null>(null);
	useImperativeHandle(handle, () => ({ show }), []);
	if (!view) return null;
	const { mode, noun, label, icon, where, reason, line, into, pointer } = view;
	return (
		<>
			{line && <div className={styles.line} style={line} data-move-line="" aria-hidden />}
			{into && <div className={styles.into} style={into} data-move-into="" aria-hidden />}
			{mode === "pointer" && pointer && (
				<Portal>
					<div
						className={`${styles.layer} ${reason ? styles.refused : ""}`}
						onWheel={(e) => onWheel(e.deltaY)}
						aria-hidden
					>
						<div
							className={styles.label}
							data-move-label=""
							style={{
								left: Math.max(
									8,
									Math.min(pointer.x + 14, window.innerWidth - 328),
								),
								// Above the pointer near the window's end
								...(pointer.y > window.innerHeight - 96
									? { bottom: window.innerHeight - pointer.y + 12 }
									: { top: pointer.y + 16 }),
							}}
						>
							<span className={styles.name}>
								{icon}
								<Caption1Strong>{label}</Caption1Strong>
							</span>
							{reason ? (
								<Caption1 className={styles.reason}>
									<Prohibited16Regular />
									{reason}
								</Caption1>
							) : (
								where && <Caption1 className={styles.where}>{where}</Caption1>
							)}
						</div>
					</div>
				</Portal>
			)}
			{mode === "keyboard" && (
				<div className={styles.bar} data-move-bar="" aria-hidden>
					<span className={styles.name}>
						<Caption1Strong>{`Moving ${noun} "${label}"`}</Caption1Strong>
					</span>
					<Caption1 className={styles.where}>{where}</Caption1>
					<Caption1 className={styles.where}>
						↑ ↓ choose a place · Enter drop · Esc cancel
					</Caption1>
				</div>
			)}
		</>
	);
}
