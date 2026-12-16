/**
 * The entity picker (#280): a searchable Combobox over the entities in scope. Each option is the
 * display name, then the logical name and entity set ("Account", "account · accounts"); typing
 * matches any of them. Used by the tree's root (Change entity…), the root's properties and the
 * first-run picker. With no connection its list says "Not connected".
 */
import { useEffect, useMemo, useRef, useState } from "react";
import { Combobox, Option, makeStyles, tokens } from "@fluentui/react-components";
import { entityDisplayName, useEntityScope } from "../../state/entityScopeContext";
import { usePptbContext } from "../../../../shared/hooks/usePptbContext";

const useStyles = makeStyles({
	// Fluent's Combobox has a built-in minimum width (~250px); in a narrow pane it drew over other
	// controls (#53), so it shrinks with the pane
	combobox: {
		minWidth: 0,
		width: "100%",
	},
	input: {
		minWidth: 0,
		width: "100%",
	},
	option: {
		display: "flex",
		flexDirection: "column",
		minWidth: 0,
	},
	caption: {
		color: tokens.colorNeutralForeground3,
		fontSize: tokens.fontSizeBase200,
		lineHeight: tokens.lineHeightBase200,
	},
});

/** The keys that move through the open list */
const LIST_KEYS = new Set(["ArrowDown", "ArrowUp", "Home", "End", "PageDown", "PageUp"]);

export interface EntityPickerProps {
	/** The query's root entity (logical name), or null on first run */
	value: string | null;
	onPick: (logicalName: string) => void;
	/** The picker's accessible name, when no visible label names it */
	ariaLabel?: string;
	ariaLabelledBy?: string;
	ariaDescribedBy?: string;
	placeholder?: string;
	autoFocus?: boolean;
	/** Open the list as soon as it mounts (Change entity… from the tree row) */
	defaultOpen?: boolean;
}

export function EntityPicker({
	value,
	onPick,
	ariaLabel,
	ariaLabelledBy,
	ariaDescribedBy,
	placeholder = "Search entities",
	autoFocus,
	defaultOpen,
}: EntityPickerProps) {
	const styles = useStyles();
	const scope = useEntityScope();
	const { connected } = usePptbContext();

	const options = useMemo(
		() =>
			scope.entities.map((entity) => ({
				value: entity.LogicalName,
				text: entityDisplayName(entity, entity.LogicalName),
				caption: [entity.LogicalName, entity.EntitySetName].filter(Boolean).join(" · "),
			})),
		[scope.entities],
	);
	// An entity outside the scope shows by its logical name (#57)
	const selectedText = (logical: string | null) =>
		logical ? (options.find((o) => o.value === logical)?.text ?? logical) : "";

	// The field shows the query's entity, reset only when that name changes, never while typing: a list
	// that's equal but a new array (a re-render upstream) wiped what was typed (PPTB check)
	const selectedLabel = selectedText(value);
	const [query, setQuery] = useState(selectedLabel);
	useEffect(() => {
		setQuery(selectedLabel);
	}, [selectedLabel]);

	// Typing replaces the entity shown, from the first letter (#450): its name is selected when the field
	// gets the focus or the list opens. In the next frame, because a click puts the cursor in the text
	// first; not once something is typed.
	const inputRef = useRef<HTMLInputElement>(null);
	const selectShownName = () =>
		requestAnimationFrame(() => {
			const input = inputRef.current;
			if (input && input === document.activeElement && input.value === selectedLabel)
				input.select();
		});
	// Whether the user moved through the list with the keys since they last typed or opened it with the mouse
	const movedInList = useRef(false);

	const search = query.trim().toLowerCase();
	const showsSelection = query === selectedText(value);
	const filtered = useMemo(
		() =>
			!search || showsSelection
				? options
				: options.filter(
						(o) =>
							o.text.toLowerCase().includes(search) ||
							o.caption.toLowerCase().includes(search),
					),
		[options, search, showsSelection],
	);
	// ~2,000 Options, built once per list or search, not on every render while the picker has focus
	// (Fluent renders the listbox while the field is focused) (review). The space keeps the option's
	// name readable: "Account account · accounts".
	const optionNodes = useMemo(
		() =>
			filtered.map((o) => (
				<Option key={o.value} value={o.value} text={o.text}>
					<span className={styles.option}>
						<span>{o.text}</span> <span className={styles.caption}>{o.caption}</span>
					</span>
				</Option>
			)),
		[filtered, styles.option, styles.caption],
	);

	const unavailable = !connected
		? "Not connected"
		: scope.accessLoading
			? "Checking access permissions…"
			: scope.noAccessMode
				? "You don't have permission to read metadata"
				: scope.entitiesLoading
					? "Loading…"
					: options.length === 0
						? scope.entitiesError
							? "Couldn't load the entities"
							: !scope.hasScope
								? "Choose a scope to list entities"
								: "No entities found"
						: null;

	return (
		<Combobox
			ref={inputRef}
			className={styles.combobox}
			input={{ className: styles.input }}
			aria-label={ariaLabel}
			aria-labelledby={ariaLabelledBy}
			aria-describedby={ariaDescribedBy}
			placeholder={placeholder}
			value={query}
			selectedOptions={value ? [value] : []}
			onChange={(e) => {
				movedInList.current = false;
				setQuery(e.target.value);
			}}
			onFocus={selectShownName}
			onKeyDown={(e) => {
				if (LIST_KEYS.has(e.key)) movedInList.current = true;
			}}
			onOptionSelect={(e, data) => {
				// Not a pick: Fluent clears the selection when the typed text doesn't start an option's
				// name. Taking it as one wiped what was typed (#450).
				if (!data.optionValue) return;
				// Fluent highlights the first entity when the text is cleared, and Tab or Enter picks what's
				// highlighted: leaving an empty field isn't choosing that entity (#450 review)
				if (e.type === "keydown" && !query.trim() && !movedInList.current) {
					setQuery(selectedLabel);
					return;
				}
				// Any pick: the same entity changes nothing (Change entity ignores it), but the row's
				// popover still closes (review)
				onPick(data.optionValue);
				// The picker shows the query's entity; a change that's cancelled leaves it as it was
				setQuery(selectedText(value));
			}}
			onOpenChange={(e, data) => {
				if (data.open) {
					// Not on close: Fluent closes the list before it reports the pick
					if (e.type !== "keydown") movedInList.current = false;
					selectShownName();
				} else setQuery(selectedText(value));
			}}
			// Below the field, as tall as the room there: with ~2,000 entities the list is taller than the
			// window. Measured against the window, not the popover or the scrolling Properties panel
			// around the field, or Fluent moves it beside the field (PPTB check).
			positioning={{
				position: "below",
				align: "start",
				autoSize: "height",
				// Never beside the field: below, and as tall as fits
				pinned: true,
				overflowBoundary: "window",
			}}
			autoFocus={autoFocus}
			defaultOpen={defaultOpen}
		>
			{unavailable ? (
				<Option disabled value="" text={unavailable}>
					{unavailable}
				</Option>
			) : filtered.length === 0 ? (
				<Option disabled value="" text="No entities found">
					No entities found
				</Option>
			) : (
				optionNodes
			)}
		</Combobox>
	);
}
