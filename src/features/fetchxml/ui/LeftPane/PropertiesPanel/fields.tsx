/**
 * Field building blocks for the property editors (#90b), Fluent UI v9 only.
 * - InfoLabel instead of a Tooltip on an icon: Fluent says tooltips must not sit on static icons,
 *   and InfoLabel is keyboard accessible and can hold a "Learn more" link.
 * - Checkbox keeps its own label (Fluent: don't use Field's label for a Checkbox); Field is only
 *   added for a hint or validation message.
 * - SpinButton for bounded integers; empty means "not set".
 */
import { isValidElement, type ReactElement, type ReactNode } from "react";
import {
	Button,
	Checkbox,
	Field,
	InfoLabel,
	Link,
	SpinButton,
	Text,
	makeStyles,
	tokens,
	type LabelProps,
} from "@fluentui/react-components";
import { useEditorStyles } from "./editorStyles";

export type Content = string | ReactElement;
export type Validation = { state: "error" | "warning" | "none"; message: Content } | undefined;

/** InfoLabel popover content: text plus an optional "Learn more" link to Microsoft Learn. */
export function Info({ text, href }: { text: ReactNode; href?: string }) {
	return (
		<>
			{text}
			{href && (
				<>
					{text ? " " : null}
					<Link href={href} target="_blank" rel="noreferrer" inline>
						Learn more
					</Link>
				</>
			)}
		</>
	);
}

const useHeadingStyles = makeStyles({
	// Looks as the semibold Label it was; an h3 under the pane's h2 (#279)
	sectionHeading: {
		margin: 0,
		fontSize: tokens.fontSizeBase300,
		lineHeight: tokens.lineHeightBase300,
		fontWeight: tokens.fontWeightSemibold,
		color: tokens.colorNeutralForeground1,
	},
});

export function SectionHeading({ children }: { children: ReactNode }) {
	const styles = useHeadingStyles();
	return <h3 className={styles.sectionHeading}>{children}</h3>;
}

/** At most this long, one sentence: a hint under the field rather than a popover (#284) */
const SHORT_HELP = 100;

/**
 * Short help as a hint under the field (#284, owner decision of 2026-12-17): one sentence, without
 * the field's own hint. Its ⓘ stays only for a Learn more link.
 */
function splitHelp(info: Content | undefined, hint: Content | undefined) {
	if (!isValidElement(info) || info.type !== Info) return { info, hint };
	const { text, href } = info.props as { text: ReactNode; href?: string };
	const short =
		typeof text === "string" && text.length <= SHORT_HELP && !/[.!?]\s+\S/.test(text.trim());
	if (!short) return { info, hint };
	// A hint the field has besides (a list that's limited, a value loading) comes after it, so the
	// help doesn't move between the hint and the popover
	return {
		hint:
			hint === undefined ? (
				text
			) : (
				<>
					{text} {hint}
				</>
			),
		info: href ? <Info text="" href={href} /> : undefined,
	};
}

const infoLabel = (label: Content, info?: Content) =>
	info
		? {
				children: (_: unknown, props: LabelProps) => (
					<InfoLabel {...props} info={info}>
						{label}
					</InfoLabel>
				),
			}
		: label;

/**
 * Field with an InfoLabel (Fluent "Field › Info button" pattern). `firstField` marks the field an
 * add from the tree's menu puts focus in (#282, focusFirstField.ts), when it isn't simply the first one;
 * `valueField` marks a condition's value, where Filter on this attribute puts it.
 */
export function InfoField({
	label,
	info,
	hint,
	required,
	validation,
	firstField,
	valueField,
	busy,
	children,
}: {
	label: Content;
	info?: Content;
	hint?: Content;
	required?: boolean;
	validation?: Validation;
	firstField?: boolean;
	valueField?: boolean;
	/** What it holds may still be swapped for another control, once the attribute's type has loaded */
	busy?: boolean;
	children: ReactElement;
}) {
	const help = splitHelp(info, hint);
	return (
		<Field
			label={infoLabel(label, help.info)}
			hint={help.hint}
			required={required}
			validationState={validation?.state}
			validationMessage={validation?.message}
			{...(firstField && { "data-first-field": "" })}
			{...(valueField && { "data-value-field": "" })}
			{...(busy && { "aria-busy": true })}
		>
			{children}
		</Field>
	);
}

/** Checkbox whose own label is an InfoLabel; wrapped in a Field only for a hint or validation. */
export function InfoCheckbox({
	label,
	info,
	checked,
	onChange,
	disabled,
	hint,
	validation,
}: {
	label: Content;
	info?: Content;
	checked: boolean;
	onChange: (checked: boolean) => void;
	disabled?: boolean;
	hint?: Content;
	validation?: Validation;
}) {
	const help = splitHelp(info, hint);
	const box = (
		<Checkbox
			checked={checked}
			disabled={disabled}
			onChange={(_, data) => onChange(data.checked === true)}
			label={infoLabel(label, help.info)}
		/>
	);
	if (!help.hint && !validation?.message) return box;
	return (
		<Field
			hint={help.hint}
			validationState={validation?.state}
			validationMessage={validation?.message}
		>
			{box}
		</Field>
	);
}

/** SpinButton field: empty = not set; out-of-range values are flagged, never clamped silently. */
export function NumberField({
	label,
	info,
	hint,
	value,
	min,
	max,
	rangeSeverity = "error",
	placeholder,
	disabled,
	onChange,
	validation,
}: {
	label: Content;
	info?: Content;
	hint?: Content;
	value: number | undefined;
	min?: number;
	max?: number;
	/** How to flag values outside min/max (warning when the limit is documented but not enforced) */
	rangeSeverity?: "error" | "warning";
	placeholder?: string;
	disabled?: boolean;
	onChange: (value: number | undefined) => void;
	validation?: Validation;
}) {
	const outOfRange =
		value !== undefined &&
		((min !== undefined && value < min) || (max !== undefined && value > max));
	const range: Validation = outOfRange
		? {
				state: rangeSeverity,
				message:
					max === undefined
						? `Must be at least ${min?.toLocaleString()}.`
						: `Must be from ${min?.toLocaleString()} to ${max.toLocaleString()}.`,
			}
		: undefined;
	return (
		<InfoField label={label} info={info} hint={hint} validation={validation ?? range}>
			<SpinButton
				value={value ?? null}
				min={min}
				max={max}
				placeholder={placeholder}
				disabled={disabled}
				onChange={(_, data) => {
					if (data.value !== undefined && data.value !== null)
						return onChange(data.value);
					const raw = (data.displayValue ?? "").trim();
					if (raw === "") return onChange(undefined);
					const parsed = Number(raw);
					if (Number.isFinite(parsed)) onChange(Math.trunc(parsed));
				}}
			/>
		</InfoField>
	);
}

/** A setting that doesn't apply where it is (parsed XML or after a mode change), with a Remove action. */
export function LeftoverSetting({
	text,
	validation,
	onRemove,
}: {
	text: string;
	validation: NonNullable<Validation>;
	onRemove: () => void;
}) {
	const styles = useEditorStyles();
	return (
		<Field validationState={validation.state} validationMessage={validation.message}>
			<div className={styles.leftover}>
				<Text>{text}</Text>
				<Button size="small" onClick={onRemove}>
					Remove
				</Button>
			</div>
		</Field>
	);
}
