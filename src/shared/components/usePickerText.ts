/**
 * The text of a searchable picker (a Fluent Combobox that holds one value), shared by every picker
 * (#450, #460). Fluent reports more than picks through onOptionSelect, and taking those for a choice
 * erased what was typed and changed values nobody meant to change:
 *
 * - **Typing** text that starts no option's name clears Fluent's selection and reports a select with
 *   no value.
 * - **Tab or Enter** picks the highlighted option. Fluent highlights one as soon as the list opens:
 *   the current value, or the first option when the value isn't in the list.
 * - **Enter on the "nothing found" row** reports an empty value.
 *
 * So: the field shows the value's name, selected when the field gets the focus or its list opens, so
 * typing replaces it. Typing only searches. Tab and Enter pick once the user has typed or moved
 * through the list. Leaving without a pick shows the value's name again, except that leaving an
 * emptied field clears the value where the picker can be cleared (the X button is mouse only).
 */
import { useEffect, useRef, useState } from "react";
import { createElement } from "react";
import { Option, tokens, type ComboboxProps } from "@fluentui/react-components";

/** The keys that move through an open list */
const LIST_KEYS = new Set(["ArrowDown", "ArrowUp", "Home", "End", "PageDown", "PageUp"]);

export interface PickerTextOptions {
	/** The value's name as the field shows it; "" without a value */
	shown: string;
	onPick: (optionValue: string) => void;
	/** Clears the value: the X button, or leaving the field emptied. Without it, neither does anything */
	onClear?: () => void;
}

type PickerProps = Pick<
	ComboboxProps,
	"value" | "onChange" | "onFocus" | "onBlur" | "onKeyDown" | "onOptionSelect" | "onOpenChange"
> & { ref: React.Ref<HTMLInputElement> };

export function usePickerText({ shown, onPick, onClear }: PickerTextOptions): {
	/** What to filter the options by: "" while the field shows the value, so every option is listed */
	search: string;
	/** For the Combobox */
	pickerProps: PickerProps;
} {
	const [text, setText] = useState(shown);
	// Reset only when the value's name changes, never while typing: an equal list that's a new array
	// (a render upstream) must not wipe what's typed
	useEffect(() => {
		setText(shown);
	}, [shown]);

	const inputRef = useRef<HTMLInputElement>(null);
	// In the next frame, because a click puts the cursor in the text first; not once something is typed
	const selectShown = () => {
		requestAnimationFrame(() => {
			const input = inputRef.current;
			if (input && input === document.activeElement && input.value === shown) input.select();
		});
	};
	// Whether the keys moved through the list since the last typing, or opening with the mouse
	const movedInList = useRef(false);
	// The user deleted the value's text, and hasn't typed, picked or pressed Escape since
	const emptied = useRef(false);
	const leave = () => {
		setText(shown);
		if (emptied.current) {
			emptied.current = false;
			onClear?.();
		}
	};

	const search = text === shown ? "" : text.trim();
	return {
		search,
		pickerProps: {
			ref: inputRef,
			value: text,
			onChange: (e) => {
				movedInList.current = false;
				emptied.current = !!shown && !e.target.value.trim();
				setText(e.target.value);
			},
			onFocus: selectShown,
			onBlur: () => {
				movedInList.current = false;
				leave();
			},
			onKeyDown: (e) => {
				if (LIST_KEYS.has(e.key)) movedInList.current = true;
				if (e.key === "Escape") emptied.current = false;
			},
			onOptionSelect: (e, data) => {
				if (data.optionValue) {
					// Tab or Enter on what Fluent highlighted by itself isn't a choice
					if (e.type === "keydown" && !search && !movedInList.current) return leave();
					emptied.current = false;
					setText(shown);
					onPick(data.optionValue);
					return;
				}
				// The X button reports no option at all; typing does too, and the "nothing found" row
				// reports an option with no value
				if (e.type === "click" && data.optionText === undefined) onClear?.();
			},
			onOpenChange: (e, data) => {
				if (data.open) {
					// Not on close: Fluent closes the list before it reports the pick
					if (e.type !== "keydown") movedInList.current = false;
					selectShown();
				} else if (e.type !== "click" || e.target !== inputRef.current) {
					// A click in the text moves the cursor (and Fluent closes the list): keep what's typed
					setText(shown);
				}
			},
		},
	};
}

export interface PickerOption {
	value: string;
	/** What's searched, and what the option reads as one line: "Account Name (name)" */
	children: string;
	/** Shown on two lines instead (#284): the name, then the logical name or stored value */
	primary?: string;
	secondary?: string;
}

/**
 * The options that match the search, for useComboboxFilter's optionToText: by what the list shows,
 * which has the value in it. An exact value comes first and is what Fluent highlights, so typing
 * telephone1 and Enter picks Main Phone (telephone1), not Address 1: Phone (address1_telephone1).
 */
export function matchPickerOptions(options: readonly PickerOption[], search: string) {
	const needle = search.toLowerCase();
	const exact = (o: PickerOption) => o.value.toLowerCase() === needle;
	const matches = options.filter((o) => !needle || o.children.toLowerCase().includes(needle));
	const found = matches.filter(exact);
	const others = matches.filter((o) => !exact(o));
	// Fluent looks for an option that starts with the text in the list from before the last letter, and
	// keeps that highlight while the option is listed. New keys make the others new options, so it
	// highlights the first one: the exact match.
	return [
		...found.map((o) => ({ ...o, reactKey: o.value })),
		...others.map((o) => ({
			...o,
			reactKey: found.length > 0 ? `${o.value} (not exact)` : o.value,
		})),
	];
}

/** An option on two lines (#284): the name, then the logical name or stored value, smaller */
function renderPickerOption(option: string | { value: string }) {
	if (typeof option === "string")
		return createElement(Option, { key: option, value: option, text: option }, option);
	const o = option as PickerOption & { reactKey: string };
	return createElement(
		Option,
		{ key: o.reactKey, value: o.value, text: o.children },
		o.primary === undefined
			? o.children
			: createElement(
					"span",
					{ style: { display: "flex", flexDirection: "column", minWidth: 0 } },
					createElement("span", null, o.primary),
					o.secondary &&
						createElement(
							"span",
							{
								style: {
									color: tokens.colorNeutralForeground3,
									fontSize: tokens.fontSizeBase200,
									lineHeight: tokens.lineHeightBase200,
								},
							},
							o.secondary,
						),
				),
	);
}

/** For useComboboxFilter: the options are already matched, and Fluent highlights by what they show */
export const PICKER_FILTER = {
	renderOption: renderPickerOption,
	filter: () => true,
	optionToText: (option: string | { value: string }) =>
		typeof option === "string" ? option : (option as PickerOption).children,
	optionToReactKey: (option: string | { value: string }) =>
		typeof option === "string"
			? option
			: (option as PickerOption & { reactKey: string }).reactKey,
};
