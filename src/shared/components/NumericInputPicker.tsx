/**
 * Shared Numeric Input Picker component using Fluent UI v9 Input
 * Handles Integer, BigInt, Decimal, Double and Money attribute types
 * Sets min/max values and precision based on metadata
 *
 * Money (#284): written as typed, so a value keeps every digit (12345678901.23 isn't exactly a
 * JavaScript number); no rounding, as its precision is usually its currency's, and no bringing into
 * the column's range: a filter value outside it is valid FetchXML (revenue gt -5).
 */

import { useState, useEffect } from "react";
import { Input } from "@fluentui/react-components";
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

/** A Money value to write: as typed, or 1e5 as 100000; undefined when it isn't a number */
function moneyText(typed: string): string | undefined {
	const text = typed.trim();
	if (NUMBER_TEXT.test(text)) return text;
	const number = Number(text);
	if (text === "" || !Number.isFinite(number)) return undefined;
	return number.toLocaleString("en-US", { useGrouping: false, maximumFractionDigits: 20 });
}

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
			// Decimal: as the number reads (toFixed would add digits to 12345678901.23, #284)
			const text = String(num);
			return /e/i.test(text) ? num.toFixed(10).replace(/\.?0+$/, "") : text;
		}
	};

	// Sync input value with prop value
	useEffect(() => {
		if (
			isMoney &&
			(typeof value === "number" || NUMBER_TEXT.test(String(value ?? "").trim()))
		) {
			// As written: a number from the parser is shown as it was in the FetchXML
			setInputValue(String(value).trim());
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
			const text = moneyText(newValue);
			if (text !== undefined) onChange(text);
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

		if (isMoney) return;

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
