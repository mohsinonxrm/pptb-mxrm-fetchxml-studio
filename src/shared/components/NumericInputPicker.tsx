/**
 * Shared Numeric Input Picker component using Fluent UI v9 Input
 * Handles Integer, BigInt, Decimal, Double and Money attribute types
 * Sets min/max values and precision based on metadata
 *
 * Money (#284): written as typed, so a value keeps every digit (922337203685477.5807 is past what a
 * JavaScript number holds); no rounding, as its precision is usually its currency's.
 */

import { useState, useEffect } from "react";
import { Input, useId } from "@fluentui/react-components";
import type { AttributeMetadata } from "../../features/fetchxml/api/pptbClient";

interface NumericInputPickerProps {
	attribute: AttributeMetadata;
	value?: number | string;
	/** A Money value is the text as typed */
	onChange: (value: number | string | undefined) => void;
	placeholder?: string;
	disabled?: boolean;
	/** Before the number: a currency symbol */
	contentBefore?: string;
	/** Its accessible name, when no Field label names it */
	"aria-label"?: string;
}

/** A number as written: digits, an optional sign and decimals */
const NUMBER_TEXT = /^[+-]?(\d+\.?\d*|\.\d+)$/;

export function NumericInputPicker({
	attribute,
	value,
	onChange,
	placeholder = "Enter a number",
	disabled = false,
	contentBefore,
	"aria-label": ariaLabel,
}: NumericInputPickerProps) {
	const isMoney = attribute.AttributeType === "Money";
	const inputId = useId("numeric-input");
	const [inputValue, setInputValue] = useState<string>("");

	// Format number to avoid scientific notation
	const formatNumber = (num: number): string => {
		if (Math.abs(num) < 1e-10 && num !== 0) {
			// Very small numbers - use high precision
			return num.toFixed(20).replace(/\.?0+$/, "");
		} else if (Number.isInteger(num)) {
			// Integer - no decimal point needed
			return num.toString();
		} else {
			// Decimal - preserve precision but remove trailing zeros
			return num.toFixed(10).replace(/\.?0+$/, "");
		}
	};

	// Sync input value with prop value
	useEffect(() => {
		if (isMoney && typeof value === "string" && NUMBER_TEXT.test(value.trim())) {
			setInputValue(value.trim());
		} else if (value !== undefined && value !== null && value !== "") {
			const numValue = typeof value === "number" ? value : parseFloat(String(value));
			setInputValue(isNaN(numValue) ? String(value) : formatNumber(numValue));
		} else {
			setInputValue("");
		}
	}, [value, isMoney]);

	// Determine input step based on attribute type and precision
	const getStep = (): number | undefined => {
		const attrType = attribute.AttributeType;

		// Integer and BigInt: whole numbers only
		if (attrType === "Integer" || attrType === "BigInt") {
			return 1;
		}

		// Decimal and Double: use precision if available
		if (
			(attrType === "Decimal" || attrType === "Double") &&
			attribute.Precision !== undefined
		) {
			// step = 10^(-precision), e.g., precision 2 → step 0.01
			return Math.pow(10, -attribute.Precision);
		}

		return undefined;
	};

	// Round value to the attribute's precision
	const roundToPrecision = (val: number): number => {
		const attrType = attribute.AttributeType;

		// Integer and BigInt: round to whole number
		if (attrType === "Integer" || attrType === "BigInt") {
			return Math.round(val);
		}

		// Decimal and Double: round to precision
		if (
			(attrType === "Decimal" || attrType === "Double") &&
			attribute.Precision !== undefined
		) {
			const multiplier = Math.pow(10, attribute.Precision);
			return Math.round(val * multiplier) / multiplier;
		}

		return val;
	};

	// Handle input change
	const handleChange: React.ChangeEventHandler<HTMLInputElement> = (ev) => {
		const newValue = ev.target.value;
		setInputValue(newValue);

		// Parse and validate
		if (newValue === "") {
			onChange(undefined);
			return;
		}

		if (isMoney) {
			if (NUMBER_TEXT.test(newValue.trim())) onChange(newValue.trim());
			return;
		}
		const parsed = parseFloat(newValue);
		if (!isNaN(parsed)) {
			// Round to precision to avoid floating-point errors
			const rounded = roundToPrecision(parsed);
			onChange(rounded);
		}
	};

	// Handle blur to validate min/max
	const handleBlur = () => {
		if (inputValue === "") {
			onChange(undefined);
			return;
		}

		const parsed = parseFloat(inputValue);
		if (isNaN(parsed)) {
			// Invalid number, clear
			setInputValue("");
			onChange(undefined);
			return;
		}

		if (isMoney) {
			// Outside the column's range, it's brought to the nearest end, as for other numbers
			const tooLow = attribute.MinValue !== undefined && parsed < attribute.MinValue;
			const tooHigh = attribute.MaxValue !== undefined && parsed > attribute.MaxValue;
			if (tooLow || tooHigh) {
				const end = tooLow ? attribute.MinValue! : attribute.MaxValue!;
				setInputValue(String(end));
				onChange(String(end));
			}
			return;
		}

		// Round to precision first to avoid floating-point errors
		let constrainedValue = roundToPrecision(parsed);

		// Enforce min/max constraints
		if (attribute.MinValue !== undefined && constrainedValue < attribute.MinValue) {
			constrainedValue = attribute.MinValue;
		}

		if (attribute.MaxValue !== undefined && constrainedValue > attribute.MaxValue) {
			constrainedValue = attribute.MaxValue;
		}

		// Update if constrained or rounded
		if (constrainedValue !== parsed) {
			setInputValue(String(constrainedValue));
			onChange(constrainedValue);
		}
	};

	return (
		<Input
			id={inputId}
			type="number"
			value={inputValue}
			onChange={handleChange}
			onBlur={handleBlur}
			placeholder={placeholder}
			disabled={disabled}
			contentBefore={contentBefore}
			aria-label={ariaLabel}
			min={attribute.MinValue}
			max={attribute.MaxValue}
			step={isMoney ? "any" : getStep()}
		/>
	);
}
