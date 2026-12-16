/**
 * The text of a searchable picker (a Fluent Combobox that holds one value), shared by every picker
 * (#450, #460). Fluent reports more than picks through onOptionSelect, and taking those for a choice
 * erased what was typed and cleared values:
 *
 * - **Typing** text that starts no option's name clears Fluent's selection and reports a select with
 *   no value.
 * - **Tab or Enter** picks the highlighted option, also the first one, which Fluent highlights when
 *   the text is cleared, though nobody chose it.
 * - **Enter on the "nothing found" row** reports an empty value.
 *
 * So: the field shows the value's name, selected when the field gets the focus or its list opens, so
 * typing replaces it. Typing only searches. Leaving without a pick shows the value's name again.
 */
import { useEffect, useRef, useState } from "react";
import type { ComboboxProps } from "@fluentui/react-components";

/** The keys that move through an open list */
const LIST_KEYS = new Set(["ArrowDown", "ArrowUp", "Home", "End", "PageDown", "PageUp"]);

export interface PickerTextOptions {
	/** The value's name as the field shows it; "" without a value */
	shown: string;
	onPick: (optionValue: string) => void;
	/** The clear button. Without it, clearing does nothing */
	onClear?: () => void;
}

type PickerProps = Pick<
	ComboboxProps,
	"value" | "onChange" | "onFocus" | "onKeyDown" | "onOptionSelect" | "onOpenChange"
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

	return {
		search: text === shown ? "" : text.trim(),
		pickerProps: {
			ref: inputRef,
			value: text,
			onChange: (e) => {
				movedInList.current = false;
				setText(e.target.value);
			},
			onFocus: selectShown,
			onKeyDown: (e) => {
				if (LIST_KEYS.has(e.key)) movedInList.current = true;
			},
			onOptionSelect: (e, data) => {
				if (data.optionValue) {
					// Leaving an empty field isn't choosing the first option
					const unchosen = e.type === "keydown" && !text.trim() && !movedInList.current;
					setText(shown);
					if (!unchosen) onPick(data.optionValue);
					return;
				}
				// The clear button reports no option at all; typing does too, and the "nothing found" row
				// reports an option with no value
				if (e.type === "click" && data.optionText === undefined) onClear?.();
			},
			onOpenChange: (e, data) => {
				if (data.open) {
					// Not on close: Fluent closes the list before it reports the pick
					if (e.type !== "keydown") movedInList.current = false;
					selectShown();
				} else setText(shown);
			},
		},
	};
}
