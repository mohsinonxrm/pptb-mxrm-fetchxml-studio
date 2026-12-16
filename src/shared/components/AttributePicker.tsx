/**
 * Shared Attribute Picker component using Fluent UI v9 Combobox
 * Loads attributes from metadata and displays as searchable dropdown
 */

import { useState, useEffect } from "react";
import { Combobox, useComboboxFilter, useId, type ComboboxProps } from "@fluentui/react-components";
import { loadEntityAttributes } from "../../features/fetchxml/api/dataverseMetadata";
import { useAdvancedFindOnly } from "../../features/fetchxml/state/metadataScope";
import type { AttributeMetadata } from "../../features/fetchxml/api/pptbClient";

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
	const comboId = useId("attribute-combobox");
	const [attributes, setAttributes] = useState<AttributeMetadata[]>([]);
	const [loading, setLoading] = useState(false);
	const [error, setError] = useState<string | null>(null);
	const [query, setQuery] = useState<string>("");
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

	// Sync query with value when value changes or attributes load. The value shows even when it isn't
	// in the list (e.g. an attribute Advanced Find hides while "Advanced Find only" is on, #85, #57).
	useEffect(() => {
		if (value && value !== "new_attribute") {
			const attr = attributes.find((a) => a.LogicalName === value);
			if (attr) {
				const displayName = attr.DisplayName?.UserLocalizedLabel?.Label || attr.SchemaName;
				setQuery(`${displayName} (${attr.LogicalName})`);
			} else {
				// If attribute not found in metadata, just show the logical name
				setQuery(value);
			}
		} else if (!value || value === "new_attribute") {
			setQuery("");
		}
	}, [value, attributes]);

	// Convert attributes to options for filtering
	const options = attributes.map((attr) => {
		const displayName = attr.DisplayName?.UserLocalizedLabel?.Label || attr.SchemaName;
		const label = `${displayName} (${attr.LogicalName})`;
		return {
			children: label,
			value: attr.LogicalName,
		};
	});

	// Use Fluent UI filtering
	const filteredChildren = useComboboxFilter(query, options, {
		noOptionsMessage: "No attributes match your search.",
	});

	const onOptionSelect: ComboboxProps["onOptionSelect"] = (_e, data) => {
		if (data.optionValue) {
			setQuery(data.optionText ?? "");
			onChange(data.optionValue);
		} else {
			// Clear button clicked - clear the attribute
			setQuery("");
			onChange("");
		}
	};

	// Track the selected option for visual indicator (but don't populate the input)
	const selectedOptions = value && value !== "new_attribute" ? [value] : [];

	if (error) {
		// Fallback to a free-text input on error (e.g. a new link-entity's placeholder name). Keeps
		// selectedOptions: React reuses this Combobox, and Fluent's controlled state becomes undefined
		// (and crashes the app) if the prop disappears.
		return (
			<Combobox
				aria-labelledby={comboId}
				selectedOptions={selectedOptions}
				value={query}
				onChange={(ev) => {
					const inputValue = ev.target.value;
					setQuery(inputValue);
					onChange(inputValue);
				}}
				placeholder={placeholder}
				disabled={disabled}
			/>
		);
	}

	return (
		<Combobox
			aria-labelledby={comboId}
			onOptionSelect={onOptionSelect}
			selectedOptions={selectedOptions}
			value={query}
			onChange={(ev) => setQuery(ev.target.value)}
			placeholder={loading ? "Loading attributes…" : placeholder}
			disabled={disabled || loading}
			// Disabled only until the attributes load: focus on its way here waits for it (#282)
			aria-busy={loading || undefined}
			clearable
		>
			{filteredChildren}
		</Combobox>
	);
}
