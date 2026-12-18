/**
 * The two values of between and not-between (#284): From and To, one above the other, each a Field.
 * Numbers, Money (with the organization's currency symbol) and dates. Values from FetchXML come as
 * text (<value> elements) and are shown as written.
 */

import type { ReactElement } from "react";
import { Field, makeStyles, tokens } from "@fluentui/react-components";
import { NumericInputPicker } from "./NumericInputPicker";
import { DateTimeInputPicker } from "./DateTimeInputPicker";
import type { AttributeMetadata } from "../../features/fetchxml/api/pptbClient";
import { dateValueContext, timeZoneHint } from "../../features/fetchxml/model/dateTimeValues";
import { useDataverseTimeZone } from "../hooks/useDataverseTimeZone";

const useStyles = makeStyles({
	container: {
		display: "flex",
		flexDirection: "column",
		gap: tokens.spacingVerticalS,
		width: "100%",
	},
	// Like a Field hint, once under both dates (#207)
	hint: {
		color: tokens.colorNeutralForeground3,
		fontSize: tokens.fontSizeBase200,
		lineHeight: tokens.lineHeightBase200,
	},
});

type Bound = number | string | undefined;

interface BetweenInputPickerProps {
	attribute: AttributeMetadata;
	value?: [Bound, Bound];
	onChange: (value: [Bound, Bound]) => void;
	/** Before each number: the currency symbol, for Money */
	contentBefore?: string;
	/** What's wrong with the values, under From */
	validation?: { state: "error" | "warning" | "none"; message: string | ReactElement };
}

const NUMERIC = new Set(["Integer", "BigInt", "Decimal", "Double", "Money"]);

export function BetweenInputPicker({
	attribute,
	value = [undefined, undefined],
	onChange,
	contentBefore,
	validation,
}: BetweenInputPickerProps) {
	const styles = useStyles();
	const [value1, value2] = value;
	const isNumeric = NUMERIC.has(attribute.AttributeType ?? "");
	const isDateTime = attribute.AttributeType === "DateTime";
	const timeZone = useDataverseTimeZone();
	const hint = isDateTime
		? timeZoneHint(dateValueContext(attribute, undefined, timeZone), timeZone)
		: undefined;

	const bound = (label: string, current: Bound, set: (v: Bound) => void, first = false) => (
		<Field
			label={label}
			required
			validationState={first ? validation?.state : undefined}
			validationMessage={first ? validation?.message : undefined}
		>
			{isNumeric ? (
				<NumericInputPicker
					attribute={attribute}
					value={current}
					onChange={set}
					contentBefore={contentBefore}
				/>
			) : isDateTime ? (
				<DateTimeInputPicker
					attribute={attribute}
					value={typeof current === "string" ? current : undefined}
					onChange={set}
					showTimeZoneHint={false}
				/>
			) : (
				<span />
			)}
		</Field>
	);

	return (
		<div className={styles.container}>
			{bound("From", value1, (v) => onChange([v, value2]), true)}
			{bound("To", value2, (v) => onChange([value1, v]))}
			{hint && <span className={styles.hint}>{hint}</span>}
		</div>
	);
}
