/**
 * A query tree row's text on its one line (#283), with a tooltip that has all of it when the pane is
 * too narrow and it ends in "…" (#454): on hover, and on the row's keyboard focus. The tooltip is for
 * the eye only: the row's accessible name and description hold the full text at any width.
 */
import { useEffect, useRef, useState } from "react";
import { Tooltip, makeStyles, tokens } from "@fluentui/react-components";

const useStyles = makeStyles({
	// The logical name after the label (#280, #283): quieter, on the same line
	caption: {
		marginLeft: tokens.spacingHorizontalXS,
		color: tokens.colorNeutralForeground3,
		fontSize: tokens.fontSizeBase200,
	},
	// "(no attributes)" after a link-entity (#24)
	hint: {
		color: tokens.colorNeutralForeground4,
		marginLeft: "6px",
		fontStyle: "italic",
	},
	// A long list of values doesn't fill the screen
	line: {
		display: "-webkit-box",
		WebkitBoxOrient: "vertical",
		WebkitLineClamp: 8,
		overflow: "hidden",
		overflowWrap: "anywhere",
	},
});

/** Fluent's own delay before a tooltip shows */
const SHOW_DELAY_MS = 250;

export interface TreeRowTextProps {
	label: string;
	/** The logical form (`statecode eq = 0`) */
	caption?: string;
	/** Whether the tree is wide enough for captions */
	showCaption: boolean;
	hint?: string;
	/** A value the label cut short itself (a lookup's GUID): in the tooltip at any width (#283) */
	fullValue?: string;
}

export function TreeRowText({ label, caption, showCaption, hint, fullValue }: TreeRowTextProps) {
	const styles = useStyles();
	const text = useRef<HTMLSpanElement>(null);
	/** Whether the tooltip is wanted, and whether the row was cut off when that began */
	const [shown, setShown] = useState<{ isCut: boolean } | null>(null);
	/** As the row is drawn now: its commands take room on hover */
	const measure = () => {
		const box = text.current?.parentElement;
		return { isCut: !!box && box.scrollWidth > box.clientWidth };
	};
	// Read from the row as it is, so the tooltip follows a change to it (Undo, names that arrive)
	const isCut = !!shown?.isCut;
	const lines = !shown
		? []
		: [
				isCut && (hint ? `${label} ${hint}` : label),
				// The logical form has it too
				(!isCut || !caption?.includes(fullValue ?? "")) && fullValue,
				isCut && caption !== label && caption,
			].filter((line): line is string => !!line);

	// Focus is on the row, not on this text
	useEffect(() => {
		const row = text.current?.closest<HTMLElement>('[role="treeitem"]');
		if (!row) return;
		let timer: ReturnType<typeof setTimeout> | undefined;
		const show = () => {
			clearTimeout(timer);
			timer = setTimeout(() => {
				if (document.activeElement === row && row.matches(":focus-visible"))
					setShown(measure());
			}, SHOW_DELAY_MS);
		};
		const hide = () => {
			clearTimeout(timer);
			setShown(null);
		};
		const onFocus = (e: FocusEvent) => (e.target === row ? show() : undefined);
		const onBlur = (e: FocusEvent) => (e.target === row ? hide() : undefined);
		row.addEventListener("focusin", onFocus);
		row.addEventListener("focusout", onBlur);
		return () => {
			clearTimeout(timer);
			row.removeEventListener("focusin", onFocus);
			row.removeEventListener("focusout", onBlur);
		};
	}, []);

	return (
		<Tooltip
			relationship="inaccessible"
			visible={lines.length > 0}
			onVisibleChange={(_, data) => setShown(data.visible ? measure() : null)}
			content={lines.map((line) => (
				<span key={line} className={styles.line}>
					{line}
				</span>
			))}
			// Beside the row, so it covers neither the rows around it nor the row's commands
			positioning={{
				position: "after",
				target: text.current?.closest<HTMLElement>(".fui-TreeItemLayout"),
			}}
		>
			<span ref={text}>
				{label}
				{showCaption && caption && (
					<span className={styles.caption} aria-hidden="true">
						{caption}
					</span>
				)}
				{hint && <span className={styles.hint}>{hint}</span>}
			</span>
		</Tooltip>
	);
}
