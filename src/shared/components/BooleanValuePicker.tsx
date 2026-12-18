/**
 * Shared Boolean Value Picker component using Fluent UI v9 Combobox
 * Loads true/false labels from TwoOptions attribute metadata
 * Displays custom labels like "Yes - true" / "No - false" or "On - true" / "Off - false"
 */

import { useState, useEffect } from "react";
import { Combobox, useComboboxFilter } from "@fluentui/react-components";
import { loadAttributeWithOptionSet } from "../../features/fetchxml/api/dataverseMetadata";
import type { AttributeMetadata } from "../../features/fetchxml/api/pptbClient";
import { LIST_POSITIONING } from "./listPositioning";
import { PICKER_FILTER, matchPickerOptions, usePickerText } from "./usePickerText";

interface BooleanOption {
	value: boolean;
	label: string;
	displayText: string; // "Label - value" format
}

interface BooleanValuePickerProps {
	entityLogicalName: string;
	attributeLogicalName: string;
	value?: boolean | string; // Can be boolean, "true"/"false", or "1"/"0"
	onChange: (value: boolean | undefined) => void;
	placeholder?: string;
	disabled?: boolean;
}

export function BooleanValuePicker({
	entityLogicalName,
	attributeLogicalName,
	value,
	onChange,
	placeholder = "Select true or false",
	disabled = false,
}: BooleanValuePickerProps) {
	const [options, setOptions] = useState<BooleanOption[]>([]);
	const [loading, setLoading] = useState(false);
	const [error, setError] = useState<string | null>(null);

	// Load boolean labels from attribute metadata
	useEffect(() => {
		if (!entityLogicalName || !attributeLogicalName) {
			setOptions([]);
			return;
		}

		setLoading(true);
		setError(null);

		loadAttributeWithOptionSet(entityLogicalName, attributeLogicalName)
			.then((attr: AttributeMetadata) => {
				if (!attr.OptionSet) {
					// Fallback to default labels if metadata doesn't have OptionSet
					console.warn("No OptionSet found for boolean attribute, using defaults");
					setOptions([
						{ value: true, label: "Yes", displayText: "Yes - true" },
						{ value: false, label: "No", displayText: "No - false" },
					]);
					setLoading(false);
					return;
				}

				// TwoOptions attributes have TrueOption and FalseOption
				const trueLabel =
					attr.OptionSet.TrueOption?.Label?.UserLocalizedLabel?.Label || "Yes";
				const falseLabel =
					attr.OptionSet.FalseOption?.Label?.UserLocalizedLabel?.Label || "No";

				setOptions([
					{ value: true, label: trueLabel, displayText: `${trueLabel} - true` },
					{ value: false, label: falseLabel, displayText: `${falseLabel} - false` },
				]);
				setLoading(false);
			})
			.catch((err: unknown) => {
				console.error("Failed to load boolean attribute metadata:", err);
				// Fallback to defaults on error
				setOptions([
					{ value: true, label: "Yes", displayText: "Yes - true" },
					{ value: false, label: "No", displayText: "No - false" },
				]);
				setLoading(false);
			});
	}, [entityLogicalName, attributeLogicalName]);

	// The value as the field shows it, and as the list marks it
	const hasValue = value !== undefined && value !== null && value !== "";
	const picked = !hasValue
		? undefined
		: typeof value === "string"
			? value === "true" || value === "1"
			: Boolean(value);
	const shown = hasValue ? (options.find((o) => o.value === picked)?.label ?? String(value)) : "";
	const { search, pickerProps } = usePickerText({
		shown,
		onPick: (optionValue) => onChange(optionValue === "true"),
		onClear: () => onChange(undefined),
	});

	// Searched by label and by true / false, as the list shows them
	const comboboxOptions = options.map((opt) => ({
		children: opt.displayText,
		value: String(opt.value), // Combobox uses string values
		// The label, then the stored value (#284)
		primary: opt.label,
		secondary: String(opt.value),
	}));
	const filteredChildren = useComboboxFilter(
		search,
		matchPickerOptions(comboboxOptions, search),
		{
			...PICKER_FILTER,
			noOptionsMessage: loading ? "Loading…" : error || "No options",
		},
	);

	return (
		<Combobox
			positioning={LIST_POSITIONING}
			// What's typed is searched, not written (#453)
			spellCheck={false}
			placeholder={placeholder}
			{...pickerProps}
			selectedOptions={hasValue ? [String(picked)] : []}
			disabled={disabled || loading}
			clearable
		>
			{filteredChildren}
		</Combobox>
	);
}
