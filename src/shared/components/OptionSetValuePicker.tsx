/**
 * Shared OptionSet Value Picker component using Fluent UI v9 Combobox
 * Loads option values from attribute metadata and displays as searchable dropdown
 * Supports Picklist, State, and Status attribute types
 */

import { useState, useEffect } from "react";
import { Combobox, useComboboxFilter } from "@fluentui/react-components";
import { loadAttributeWithOptionSet } from "../../features/fetchxml/api/dataverseMetadata";
import type { AttributeMetadata } from "../../features/fetchxml/api/pptbClient";
import { LIST_POSITIONING } from "./listPositioning";
import { PICKER_FILTER, matchPickerOptions, usePickerText } from "./usePickerText";

interface OptionSetOption {
	value: number;
	label: string;
	displayText: string; // "Label - Value" format
}

interface OptionSetValuePickerProps {
	entityLogicalName: string;
	attributeLogicalName: string;
	value?: number | string; // Can be number or string representation
	onChange: (value: number | undefined) => void;
	placeholder?: string;
	disabled?: boolean;
}

export function OptionSetValuePicker({
	entityLogicalName,
	attributeLogicalName,
	value,
	onChange,
	placeholder = "Select a value",
	disabled = false,
}: OptionSetValuePickerProps) {
	const [options, setOptions] = useState<OptionSetOption[]>([]);
	const [loading, setLoading] = useState(false);
	const [error, setError] = useState<string | null>(null);

	// Load option set values when entity/attribute changes
	useEffect(() => {
		if (!entityLogicalName || !attributeLogicalName) {
			setOptions([]);
			return;
		}

		setLoading(true);
		setError(null);

		loadAttributeWithOptionSet(entityLogicalName, attributeLogicalName)
			.then((attr: AttributeMetadata) => {
				if (!attr.OptionSet?.Options) {
					setError("No options found for this attribute");
					setOptions([]);
					setLoading(false);
					return;
				}

				// Convert metadata options to our format
				const optionsList: OptionSetOption[] = attr.OptionSet.Options.map((opt) => {
					const label = opt.Label?.UserLocalizedLabel?.Label || `Option ${opt.Value}`;
					return {
						value: opt.Value,
						label,
						displayText: `${label} - ${opt.Value}`,
					};
				});

				setOptions(optionsList);
				setLoading(false);
			})
			.catch((err: unknown) => {
				console.error("Failed to load option set values:", err);
				setError("Failed to load options");
				setLoading(false);
			});
	}, [entityLogicalName, attributeLogicalName]);

	// The value as the field shows it, and as the list marks it
	const hasValue = value !== undefined && value !== null && value !== "";
	const picked = hasValue ? parseInt(String(value), 10) : undefined;
	const shown = hasValue ? (options.find((o) => o.value === picked)?.label ?? String(value)) : "";
	const { search, pickerProps } = usePickerText({
		shown,
		onPick: (optionValue) => onChange(Number(optionValue)),
		onClear: () => onChange(undefined),
	});

	// Searched by label and by value, as the list shows them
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
			noOptionsMessage: loading ? "Loading options…" : error || "No options found",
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
