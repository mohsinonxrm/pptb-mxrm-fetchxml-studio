/**
 * Shared Attribute Picker component using Fluent UI v9 Combobox
 * Loads attributes from metadata and displays as searchable dropdown
 */

import { useState, useEffect } from "react";
import { Combobox, useComboboxFilter } from "@fluentui/react-components";
import { loadEntityAttributes } from "../../features/fetchxml/api/dataverseMetadata";
import { useAdvancedFindOnly } from "../../features/fetchxml/state/metadataScope";
import type { AttributeMetadata } from "../../features/fetchxml/api/pptbClient";
import { LIST_POSITIONING } from "./listPositioning";
import { PICKER_FILTER, matchPickerOptions, usePickerText } from "./usePickerText";

interface AttributePickerProps {
	entityLogicalName: string;
	value: string;
	onChange: (logicalName: string) => void;
	placeholder?: string;
	disabled?: boolean;
	/** Filter to only show attributes of these types */
	filterByTypes?: string[];
}

export function AttributePicker({
	entityLogicalName,
	value,
	onChange,
	placeholder = "Select or type attribute name",
	disabled = false,
	filterByTypes,
}: AttributePickerProps) {
	const [attributes, setAttributes] = useState<AttributeMetadata[]>([]);
	const [loading, setLoading] = useState(false);
	const [error, setError] = useState<string | null>(null);
	const advancedFindOnly = useAdvancedFindOnly();

	// Load attributes when the entity or the "Advanced Find only" setting changes (#57)
	useEffect(() => {
		if (!entityLogicalName) {
			setAttributes([]);
			return;
		}

		setLoading(true);
		setError(null);

		loadEntityAttributes(entityLogicalName, advancedFindOnly)
			.then((attrs: AttributeMetadata[]) => {
				// Apply type filtering if specified
				let filteredAttrs = attrs;
				if (filterByTypes && filterByTypes.length > 0) {
					filteredAttrs = attrs.filter((a) =>
						filterByTypes.includes(a.AttributeType || ""),
					);
				}
				setAttributes(filteredAttrs);
				setLoading(false);
			})
			.catch((err: unknown) => {
				console.error("Failed to load attributes:", err);
				setError("Failed to load attributes");
				setLoading(false);
			});
	}, [entityLogicalName, filterByTypes, advancedFindOnly]);

	// The value shows even when it isn't in the list (e.g. an attribute Advanced Find hides while
	// "Advanced Find only" is on, #85, #57)
	const picked = value ?? "";
	const pickedAttribute = attributes.find((a) => a.LogicalName === picked);
	const shown = pickedAttribute
		? `${pickedAttribute.DisplayName?.UserLocalizedLabel?.Label || pickedAttribute.SchemaName} (${picked})`
		: picked;
	const { search, pickerProps } = usePickerText({
		shown,
		// The same one again changes nothing: a change clears a condition's value
		onPick: (attribute) => {
			if (attribute !== value) onChange(attribute);
		},
		onClear: () => onChange(""),
	});

	// Convert attributes to options for filtering
	const options = attributes.map((attr) => {
		const displayName = attr.DisplayName?.UserLocalizedLabel?.Label || attr.SchemaName;
		const label = `${displayName} (${attr.LogicalName})`;
		return {
			children: label,
			value: attr.LogicalName,
			primary: displayName,
			secondary: attr.LogicalName,
		};
	});

	const filteredChildren = useComboboxFilter(search, matchPickerOptions(options, search), {
		...PICKER_FILTER,
		noOptionsMessage: "No attributes match your search.",
	});

	// Track the selected option for visual indicator (but don't populate the input)
	const selectedOptions = picked ? [picked] : [];

	if (error) {
		// Fallback to a free-text input on error. Keeps
		// selectedOptions: React reuses this Combobox, and Fluent's controlled state becomes undefined
		// (and crashes the app) if the prop disappears.
		return (
			<Combobox
				positioning={LIST_POSITIONING}
				// Logical names aren't words (#453)
				spellCheck={false}
				selectedOptions={selectedOptions}
				value={picked}
				onChange={(ev) => onChange(ev.target.value)}
				placeholder={placeholder}
				disabled={disabled}
			/>
		);
	}

	return (
		<Combobox
			positioning={LIST_POSITIONING}
			// Logical names aren't words (#453)
			spellCheck={false}
			{...pickerProps}
			selectedOptions={selectedOptions}
			placeholder={
				!entityLogicalName
					? "Choose the entity first"
					: loading
						? "Loading attributes…"
						: placeholder
			}
			// Without an entity there's nothing to choose from: a new link-entity's comes first (#455)
			disabled={disabled || loading || !entityLogicalName}
			// Disabled only until the attributes load: focus on its way here waits for it (#282)
			aria-busy={loading || undefined}
			clearable
		>
			{filteredChildren}
		</Combobox>
	);
}
