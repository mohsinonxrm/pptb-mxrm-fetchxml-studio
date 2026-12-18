/**
 * Property editor for <condition>: attribute, operator, value(s) or valueof, and entityname (#90b).
 * Operators and value pickers follow the attribute's metadata.
 * https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/reference/condition
 */

import { useState, useEffect, useMemo, useRef } from "react";
import { Input, Dropdown, Option, Radio, RadioGroup } from "@fluentui/react-components";
import type { ConditionNode, FetchNode } from "../../../../model/nodes";
import type { RuleFinding } from "../../../../model/fetchxmlRules";
import { VALUEOF_OPERATORS, valueofScopes } from "../../../../model/fetchxmlRules";
import { getValueOfCompatibleTypes } from "../../../../model/attributeCapabilities";
import { AttributePicker } from "../../../../../../shared/components/AttributePicker";
import { OptionSetValuePicker } from "../../../../../../shared/components/OptionSetValuePicker";
import { BooleanValuePicker } from "../../../../../../shared/components/BooleanValuePicker";
import { NumericInputPicker } from "../../../../../../shared/components/NumericInputPicker";
import { DateTimeInputPicker } from "../../../../../../shared/components/DateTimeInputPicker";
import { BetweenInputPicker } from "../../../../../../shared/components/BetweenInputPicker";
import { MultiValuePicker } from "../../../../../../shared/components/MultiValuePicker";
import {
	adaptValueForOperator,
	getOperatorsForAttribute,
	operatorLabel,
	keepsOperator,
	operatorNeedsTime,
	operatorRequiresValue,
	operatorValueShape,
} from "../../../../model/operators";
import {
	loadAllEntityAttributes,
	loadAttributeDetailedMetadata,
} from "../../../../api/dataverseMetadata";
import type { AttributeMetadata } from "../../../../api/pptbClient";
import {
	collectLinkEntityReferences,
	isConditionInRootEntityFilter,
} from "../../../../model/treeUtils";
import { DOCS } from "../docLinks";
import { useEditorStyles } from "../editorStyles";
import {
	Info,
	InfoField,
	LeftoverSetting,
	NumberField,
	SectionHeading,
	type Validation,
} from "../fields";
import { useEntityInfo } from "../useEditorMetadata";
import { useAdvancedFindOnly } from "../../../../state/metadataScope";
import { useBaseCurrencySymbol } from "../../../../../../shared/hooks/useBaseCurrencySymbol";
import { MetadataLoadWarning } from "../MetadataLoadWarning";
import { findingFor, worst } from "../ruleFindings";
import { convertWildcardValue, isWildcardOperator } from "../../../../model/wildcards";
import { isGuid } from "../../../../api/recordSearch";
import { ValueOfPicker, type ValueOfTypeStatus } from "./ValueOfPicker";

/**
 * Types Dataverse is known not to compare with another attribute (#279): multi-select choices run
 * eq / ne on their stored text, not the choices, and gt..le fail (attributeCapabilities.ts)
 */
const NOT_COMPARABLE_TYPES = new Set(["MultiSelectPicklist"]);
import { WildcardValueField } from "./WildcardValueField";
import { LIST_POSITIONING } from "../../../../../../shared/components/listPositioning";
import { HierarchyValueField } from "./HierarchyValueField";

const THIS_ENTITY = "__this";
const OPTION_SET_TYPES = new Set(["Picklist", "State", "Status"]);
const NUMERIC_TYPES = new Set(["Integer", "BigInt", "Decimal", "Double", "Money"]);
/** Their label text is on a …name attribute (#284) */
const LABEL_TEXT_TYPES = new Set([
	"Picklist",
	"State",
	"Status",
	"Boolean",
	"Lookup",
	"Customer",
	"Owner",
]);
/** Attribute types whose value is a GUID: Dataverse rejects anything else (0x80040203 FormatException, #98) */
const GUID_TYPES = new Set(["Uniqueidentifier", "Lookup", "Customer", "Owner"]);
/** Operators that take a record ID of a hierarchical entity (query-hierarchical-data, #98) */
const HIERARCHY_OPERATORS = new Set(["under", "not-under", "above", "eq-or-under", "eq-or-above"]);
/** Whole number from a stored value (parsed FetchXML keeps numbers as numbers; strings are possible) */
const toInteger = (v: unknown): number | undefined => {
	const n =
		typeof v === "number"
			? v
			: typeof v === "string" && /^-?\d+$/.test(v.trim())
				? Number(v)
				: NaN;
	return Number.isInteger(n) ? n : undefined;
};

interface ConditionEditorProps {
	node: ConditionNode;
	/** The entity / link-entity whose filter holds the condition */
	entityName: string;
	fetchQuery: FetchNode;
	/** Query-rule findings for this node (fetchxmlRules.ts) */
	findings: readonly RuleFinding[];
	onUpdate: (updates: Record<string, unknown>) => void;
	/**
	 * A results-grid column filter (#23): the column fixes the attribute, so only the operator and
	 * value(s) are shown. The condition isn't in the tree yet; entityName is the column's entity.
	 */
	columnFilter?: boolean;
}

export function ConditionEditor({
	node,
	entityName,
	fetchQuery,
	findings,
	onUpdate,
	columnFilter = false,
}: ConditionEditorProps) {
	const styles = useEditorStyles();
	const [selectedAttribute, setSelectedAttribute] = useState<AttributeMetadata | null>(null);
	// Which attribute's metadata has been read (found or not), so loading is told apart from failing
	const [attributeReadFor, setAttributeReadFor] = useState<string | null>(null);

	// Joined link-entities entityname can name. Not one it would name by the root entity's name (an
	// unaliased self-join, or a link-entity aliased with the root's name): the root's name means the
	// root entity (verified live, #401)
	const linkEntityReferences = useMemo(
		() =>
			collectLinkEntityReferences(fetchQuery).filter(
				(r) => r.identifier !== fetchQuery.entity.name,
			),
		[fetchQuery],
	);
	// entityname applies to conditions in the root entity's filters (filters on link-entity, after the join)
	const isInRootFilter = useMemo(
		() => isConditionInRootEntityFilter(fetchQuery, node.id),
		[fetchQuery, node.id],
	);
	// The root entity's own name means the root (verified live, #401); otherwise the alias, or the
	// logical name of exactly one joined link-entity (both verified live, #345).
	const byName = linkEntityReferences.filter((r) => r.entityName === node.entityname);
	const entityTarget =
		node.entityname && node.entityname !== fetchQuery.entity.name
			? (linkEntityReferences.find((r) => r.identifier === node.entityname) ??
				(byName.length === 1 ? byName[0] : undefined))
			: undefined;
	const effectiveEntityName =
		isInRootFilter && entityTarget ? entityTarget.entityName : entityName;

	// What "alias.attribute" can reach from where this condition is
	const valueofScope = useMemo(
		() => valueofScopes(fetchQuery).get(node.id),
		[fetchQuery, node.id],
	);
	// Hierarchy operators need a hierarchical entity (#87)
	const { isHierarchical, metadata: entityMetadata } = useEntityInfo(effectiveEntityName);
	// Operators from the attribute's metadata: type, multi-select, primary key, date-only behaviour (#87)
	const availableOperators = useMemo(
		() => getOperatorsForAttribute(selectedAttribute ?? undefined, isHierarchical),
		[selectedAttribute, isHierarchical],
	);
	const compatibleTypes = useMemo(
		() => getValueOfCompatibleTypes(selectedAttribute?.AttributeType),
		[selectedAttribute?.AttributeType],
	);

	// The attribute's metadata decides the operators and the value picker
	useEffect(() => {
		let cancelled = false;
		if (!node.attribute || !effectiveEntityName) {
			setSelectedAttribute(null);
			return;
		}
		// A lookup, not a picker: every attribute, so hidden ones keep their operators (#57)
		loadAllEntityAttributes(effectiveEntityName)
			.then(async (attributes: AttributeMetadata[]) => {
				const attr = attributes.find((a) => a.LogicalName === node.attribute);
				const type = attr?.AttributeType;
				let detailed = attr;
				// Ranges, precision and date formats come from the type-cast metadata
				if (attr && type && (NUMERIC_TYPES.has(type) || type === "DateTime")) {
					try {
						detailed = await loadAttributeDetailedMetadata(
							effectiveEntityName,
							node.attribute,
							type,
						);
					} catch (error) {
						console.error(
							`Failed to load detailed metadata for ${node.attribute}:`,
							error,
						);
					}
				}
				if (cancelled) return;
				setSelectedAttribute(detailed ?? null);
				setAttributeReadFor(`${effectiveEntityName}|${node.attribute}`);
			})
			.catch((error) => {
				console.error("Failed to load attribute metadata for operator filtering:", error);
				if (cancelled) return;
				setSelectedAttribute(null);
				setAttributeReadFor(`${effectiveEntityName}|${node.attribute}`);
			});
		return () => {
			cancelled = true;
		};
	}, [node.attribute, effectiveEntityName]);

	const comparesToAttribute = node.valueof !== undefined;

	// Every attribute of the entity, to judge the operator when another one is chosen (#282). The
	// picker loads the same list.
	const [entityAttributes, setEntityAttributes] = useState<AttributeMetadata[]>([]);
	useEffect(() => {
		let cancelled = false;
		setEntityAttributes([]);
		if (columnFilter || !effectiveEntityName) return;
		loadAllEntityAttributes(effectiveEntityName).then(
			(attributes) => {
				if (!cancelled) setEntityAttributes(attributes);
			},
			() => {
				// The type stays unknown: the operator is kept, and the picker says it couldn't load
			},
		);
		return () => {
			cancelled = true;
		};
	}, [columnFilter, effectiveEntityName]);

	/**
	 * Another attribute (or none): the value goes, the operator stays while the new attribute's
	 * Operator list has it (#282, owner decision), so a new condition is attribute, then value
	 */
	const latestPick = useRef(0);
	const pickAttribute = async (logicalName: string) => {
		const pick = ++latestPick.current;
		let attribute = entityAttributes.find((a) => a.LogicalName === logicalName);
		// "Last x hours" and the like aren't for date-only attributes, which only the detailed
		// metadata tells
		if (attribute?.AttributeType === "DateTime" && operatorNeedsTime(node.operator)) {
			try {
				attribute = await loadAttributeDetailedMetadata(
					effectiveEntityName,
					logicalName,
					"DateTime",
				);
			} catch {
				// Not known: the operator stays
			}
			// Another attribute was chosen meanwhile
			if (pick !== latestPick.current) return;
		}
		onUpdate({
			attribute: logicalName || undefined,
			...(!keepsOperator(node.operator, attribute, isHierarchical) && {
				operator: undefined,
			}),
			value: undefined,
			valueof: comparesToAttribute ? "" : undefined,
		});
	};

	const requiresValue = operatorRequiresValue(node.operator);
	const operatorDef = availableOperators.find((op) => op.value === node.operator);
	/** An operator as the Operator field reads it here: "Contains", "Matches pattern" (#284) */
	const labelOf = (operator: string, value?: unknown) =>
		operatorLabel(operator, { value, attributeType: selectedAttribute?.AttributeType });
	// Text operators match a choice's, a two-option's or a lookup's label on its …name attribute
	// (FetchXML rejects them on the attribute itself; #284, owner decision 1)
	const advancedFindOnly = useAdvancedFindOnly();
	// Money values show the organization's currency symbol (#284, owner decision 4)
	const isMoney = selectedAttribute?.AttributeType === "Money";
	const baseCurrencySymbol = useBaseCurrencySymbol(isMoney);
	const moneySymbol = isMoney ? baseCurrencySymbol : undefined;
	const labelAttribute =
		selectedAttribute?.AttributeType && LABEL_TEXT_TYPES.has(selectedAttribute.AttributeType)
			? entityAttributes.find((a) => a.LogicalName === `${node.attribute}name`)
			: undefined;
	const labelHint =
		labelAttribute &&
		`To match the label text, filter on ${labelAttribute.LogicalName}.${
			advancedFindOnly && labelAttribute.IsValidForAdvancedFind?.Value === false
				? " It's listed when Advanced Find only is off, in the scope."
				: ""
		}`;
	// The operator decides the value's shape first, then the attribute's type (#87)
	const shape = operatorValueShape(node.operator);
	const requiresTwoValues = shape === "two";
	const requiresMultipleValues = shape === "multiple";
	const isSingleValue =
		shape === "single" ||
		(shape === "two" && !selectedAttribute) ||
		(shape === "multiple" && !selectedAttribute);
	const operatorComparesAttributes = VALUEOF_OPERATORS.has(node.operator);
	// Only type pairs verified to work are offered (getValueOfCompatibleTypes)
	const canCompareToAttribute = operatorComparesAttributes && compatibleTypes.length > 0;
	// What's known about the type, for Compare to › Another attribute (#279)
	const attributeTypeLabel =
		selectedAttribute?.AttributeTypeName?.Value?.replace(/Type$/, "") ??
		selectedAttribute?.AttributeType;
	const valueofTypeStatus: ValueOfTypeStatus =
		attributeReadFor !== `${effectiveEntityName}|${node.attribute}`
			? "loading"
			: !selectedAttribute?.AttributeType
				? "unknown"
				: compatibleTypes.length > 0
					? "ok"
					: NOT_COMPARABLE_TYPES.has(selectedAttribute.AttributeType)
						? "incomparable"
						: "unverified";
	const valueofFinding = findingFor(findings, "valueof");
	// Query Advisor advice on the value (leading wildcards, #97); value-shape findings are shown inline
	const valueAdvice = findingFor(
		findings.filter((f) => f.kind === "advice"),
		"value",
	);
	// What Dataverse would reject about the value: under the value, as the header counts it (#284)
	const valueError = findingFor(
		findings.filter((f) => f.severity === "error"),
		"value",
	);
	const attributeType = selectedAttribute?.AttributeType;
	// Multi-select choices are AttributeType Virtual; the type name tells them apart (#87)
	const isMultiSelect = selectedAttribute?.AttributeTypeName?.Value === "MultiSelectPicklistType";
	// Value pickers by operator (#98): the wildcard helper where the value is typed as text, and a
	// record picker for the hierarchy operators on the primary key
	const typedAsText =
		!(
			attributeType &&
			(OPTION_SET_TYPES.has(attributeType) || NUMERIC_TYPES.has(attributeType))
		) &&
		attributeType !== "Boolean" &&
		attributeType !== "DateTime" &&
		!isMultiSelect;
	const usesWildcardField = typedAsText && isWildcardOperator(node.operator);
	const usesHierarchyField =
		HIERARCHY_OPERATORS.has(node.operator) && !!selectedAttribute?.IsPrimaryId;
	// A GUID value that isn't one (verified live: 0x80040203 System.FormatException)
	const guidValue = typeof node.value === "string" ? node.value : "";
	const guidValidation: Validation =
		attributeType &&
		GUID_TYPES.has(attributeType) &&
		guidValue.trim() !== "" &&
		!isGuid(guidValue)
			? { state: "error", message: "Enter an ID like 00000000-0000-0000-0000-000000000000." }
			: undefined;

	const showEntity =
		!columnFilter && ((isInRootFilter && linkEntityReferences.length > 0) || !!node.entityname);
	const entityLabel = node.entityname
		? (entityTarget?.displayLabel ?? node.entityname)
		: `This entity (${entityName})`;

	const renderLiteralValue = () => {
		// eq / ne on a multi-select choice: one option value, the form verified live (#95)
		if ((attributeType && OPTION_SET_TYPES.has(attributeType)) || isMultiSelect) {
			return (
				<OptionSetValuePicker
					entityLogicalName={effectiveEntityName}
					attributeLogicalName={node.attribute}
					value={typeof node.value === "number" ? node.value : undefined}
					onChange={(val) => onUpdate({ value: val })}
					placeholder="Select a value"
				/>
			);
		}
		if (attributeType === "Boolean") {
			return (
				<BooleanValuePicker
					entityLogicalName={effectiveEntityName}
					attributeLogicalName={node.attribute}
					value={
						typeof node.value === "boolean"
							? node.value
							: typeof node.value === "string"
								? node.value === "true" || node.value === "1"
								: undefined
					}
					onChange={(val) => onUpdate({ value: val })}
					placeholder="Select true or false"
				/>
			);
		}
		if (attributeType && NUMERIC_TYPES.has(attributeType) && selectedAttribute) {
			return (
				<NumericInputPicker
					attribute={selectedAttribute}
					value={
						typeof node.value === "number" || typeof node.value === "string"
							? node.value
							: undefined
					}
					contentBefore={moneySymbol}
					onChange={(val) => onUpdate({ value: val })}
					placeholder="Enter a number"
				/>
			);
		}
		if (attributeType === "DateTime" && selectedAttribute) {
			return (
				<DateTimeInputPicker
					attribute={selectedAttribute}
					value={typeof node.value === "string" ? node.value : undefined}
					operator={node.operator}
					onChange={(val) => onUpdate({ value: val })}
					placeholder="Select a date"
				/>
			);
		}
		return (
			<Input
				value={
					typeof node.value === "string" || typeof node.value === "number"
						? String(node.value)
						: ""
				}
				onChange={(_, data) => onUpdate({ value: data.value || undefined })}
				placeholder="Value"
			/>
		);
	};

	return (
		<div className={styles.container}>
			{/* Metadata that couldn't load, with Retry (#201) */}
			<MetadataLoadWarning entityName={effectiveEntityName} />
			<div className={styles.section}>
				{!columnFilter && <SectionHeading>Condition</SectionHeading>}

				{showEntity && (
					<InfoField
						label="Entity"
						validation={findingFor(findings, "entityname")}
						info={
							<Info
								text="Filter on a link-entity's attribute after the join instead of within it, usually with an outer link-entity (for example, records with no related record). Uses the link-entity's alias, or its name when it has none."
								href={DOCS.filtersOnLinkEntity}
							/>
						}
					>
						<Dropdown
							positioning={LIST_POSITIONING}
							value={entityLabel}
							selectedOptions={[
								entityTarget?.identifier ?? node.entityname ?? THIS_ENTITY,
							]}
							onOptionSelect={(_, data) => {
								// The same link-entity (perhaps named by its logical name): nothing changes
								if (
									data.optionValue ===
									(entityTarget?.identifier ?? node.entityname ?? THIS_ENTITY)
								)
									return;
								// The attribute belongs to the chosen entity, so start over
								onUpdate({
									entityname:
										data.optionValue === THIS_ENTITY
											? undefined
											: data.optionValue,
									attribute: undefined,
									operator: undefined,
									value: undefined,
									valueof: undefined,
								});
							}}
						>
							<Option value={THIS_ENTITY}>{`This entity (${entityName})`}</Option>
							{node.entityname && !entityTarget && (
								<Option value={node.entityname} text={node.entityname}>
									<span className={styles.optionText}>
										{node.entityname}
										<span className={styles.optionSecondary}>
											{node.entityname === fetchQuery.entity.name
												? "The root entity"
												: "Not a link-entity in this query"}
										</span>
									</span>
								</Option>
							)}
							{isInRootFilter &&
								linkEntityReferences.map((ref) => (
									<Option key={ref.nodeId} value={ref.identifier}>
										{ref.displayLabel}
									</Option>
								))}
						</Dropdown>
					</InfoField>
				)}

				{!columnFilter && (
					<InfoField
						label="Attribute"
						required
						firstField
						validation={
							!node.attribute
								? { state: "error", message: "Choose an attribute to filter on." }
								: undefined
						}
						info={
							<Info
								text={`The logical name of the ${effectiveEntityName} attribute to filter on.`}
								href={DOCS.condition}
							/>
						}
					>
						<AttributePicker
							entityLogicalName={effectiveEntityName}
							value={node.attribute}
							onChange={(logicalName) => void pickAttribute(logicalName)}
							placeholder="Select an attribute"
						/>
					</InfoField>
				)}

				<InfoField
					label="Operator"
					required
					hint={labelHint}
					validation={findingFor(findings, "operator")}
					info={
						<Info
							text={[
								operatorDef?.description,
								isMultiSelect && !operatorDef?.description
									? "For a choices attribute, contain-values matches records where any of the given options is selected."
									: undefined,
								"The operators listed depend on the attribute's type.",
							]
								.filter(Boolean)
								.join(" ")}
							href={
								operatorDef?.docsUrl ??
								(isMultiSelect ? DOCS.choices : DOCS.operators)
							}
						/>
					}
				>
					<Dropdown
						positioning={LIST_POSITIONING}
						value={
							operatorDef
								? labelOf(operatorDef.value, node.value)
								: (node.operator ?? "")
						}
						selectedOptions={node.operator ? [node.operator] : []}
						onOptionSelect={(_, data) => {
							const operator = data.optionValue ?? "";
							// Keep the value only when the new operator takes the same shape (#87); only eq / ne /
							// gt / ge / lt / le compare to another attribute (0x80048415). Between wildcard
							// operators the text is kept and the wildcards follow the operator (#98).
							const kept = adaptValueForOperator(node.operator, operator, node.value);
							onUpdate({
								operator,
								value: convertWildcardValue(
									node.operator,
									operator,
									kept,
								) as ConditionNode["value"],
								...(comparesToAttribute && !VALUEOF_OPERATORS.has(operator)
									? { valueof: undefined }
									: {}),
							});
						}}
						placeholder="Select an operator"
					>
						{node.operator && !operatorDef && availableOperators.length > 0 && (
							<Option value={node.operator} text={node.operator}>
								<span className={styles.optionText}>
									{node.operator}
									<span className={styles.optionSecondary}>
										Not listed for this attribute type
									</span>
								</span>
							</Option>
						)}
						{availableOperators.map((op) => (
							<Option key={op.value} value={op.value}>
								{labelOf(
									op.value,
									op.value === node.operator ? node.value : undefined,
								)}
							</Option>
						))}
					</Dropdown>
				</InfoField>

				{(shape === "integer" || shape === "year") && (
					<NumberField
						label={shape === "year" ? "Fiscal year" : "Number"}
						value={toInteger(node.value)}
						min={shape === "year" ? 1000 : 1}
						max={shape === "year" ? 9999 : undefined}
						onChange={(value) => onUpdate({ value })}
						validation={
							toInteger(node.value) === undefined
								? {
										state: "error",
										message:
											shape === "year"
												? "Enter a four-digit fiscal year."
												: "Enter a whole number above 0.",
									}
								: undefined
						}
						info={
							<Info
								text={
									shape === "year"
										? "A four-digit fiscal year, per the environment's fiscal year settings."
										: "A whole number above 0 (for example 7 for the last 7 days). Dataverse rejects 0, negative numbers and dates."
								}
								href={DOCS.operators}
							/>
						}
					/>
				)}

				{shape === "fiscalPeriodYear" && (
					<>
						<NumberField
							label="Fiscal period"
							value={Array.isArray(node.value) ? toInteger(node.value[0]) : undefined}
							min={1}
							onChange={(period) =>
								onUpdate({
									value: [
										period ?? "",
										Array.isArray(node.value) ? (node.value[1] ?? "") : "",
									],
								})
							}
							validation={
								!Array.isArray(node.value) || toInteger(node.value[0]) === undefined
									? {
											state: "error",
											message: "Enter the fiscal period (1 or more).",
										}
									: undefined
							}
							info={
								<Info
									text="The period number within the fiscal year: a month, quarter or semester, depending on the environment's fiscal year settings. A period that doesn't exist returns no records."
									href={DOCS.operators}
								/>
							}
						/>
						<NumberField
							label="Fiscal year"
							value={Array.isArray(node.value) ? toInteger(node.value[1]) : undefined}
							min={1000}
							max={9999}
							onChange={(year) =>
								onUpdate({
									value: [
										Array.isArray(node.value) ? (node.value[0] ?? "") : "",
										year ?? "",
									],
								})
							}
							validation={
								!Array.isArray(node.value) || toInteger(node.value[1]) === undefined
									? { state: "error", message: "Enter a four-digit fiscal year." }
									: undefined
							}
							info={<Info text="A four-digit fiscal year." href={DOCS.operators} />}
						/>
					</>
				)}

				{requiresValue && requiresMultipleValues && selectedAttribute && (
					<InfoField
						label="Values"
						validation={valueError}
						info={
							<Info
								text="Each value is written as a <value> element."
								href={DOCS.condition}
							/>
						}
					>
						<MultiValuePicker
							entityLogicalName={effectiveEntityName}
							attributeLogicalName={node.attribute}
							attribute={selectedAttribute}
							value={Array.isArray(node.value) ? node.value : undefined}
							onChange={(val) => onUpdate({ value: val })}
							placeholder="Enter values (comma-separated)"
						/>
					</InfoField>
				)}

				{requiresValue &&
					requiresTwoValues &&
					!requiresMultipleValues &&
					selectedAttribute && (
						// From and To label themselves (#284)
						<BetweenInputPicker
							attribute={selectedAttribute}
							value={
								Array.isArray(node.value) && node.value.length === 2
									? [node.value[0], node.value[1]]
									: [undefined, undefined]
							}
							onChange={(val) => onUpdate({ value: val })}
							contentBefore={moneySymbol}
							validation={valueError}
						/>
					)}

				{isSingleValue &&
					!columnFilter &&
					(operatorComparesAttributes || comparesToAttribute) && (
						<InfoField
							label="Compare to"
							validation={
								valueofFinding?.state === "error" ? valueofFinding : undefined
							}
							hint={
								!canCompareToAttribute && !comparesToAttribute && selectedAttribute
									? `Comparing a ${selectedAttribute.AttributeTypeName?.Value?.replace(/Type$/, "") ?? selectedAttribute.AttributeType} attribute to another attribute isn't verified to work, so it isn't offered.`
									: undefined
							}
							info={
								<Info
									text="A fixed value, or another attribute of the same record or of a link-entity. Comparing attributes works only with eq, ne, gt, ge, lt and le. The docs require the same type; FetchXML Studio also offers the type pairs verified to work (for example Money with Decimal)."
									href={DOCS.filterOnColumnValues}
								/>
							}
						>
							<RadioGroup
								layout="vertical"
								value={comparesToAttribute ? "attribute" : "value"}
								onChange={(_, data) =>
									onUpdate(
										data.value === "attribute"
											? { value: undefined, valueof: "" }
											: { valueof: undefined, value: undefined },
									)
								}
							>
								<Radio value="value" label="A value" />
								<Radio
									value="attribute"
									label="Another attribute"
									disabled={!canCompareToAttribute && !comparesToAttribute}
								/>
							</RadioGroup>
						</InfoField>
					)}

				{isSingleValue &&
					(comparesToAttribute ? (
						<ValueOfPicker
							fetchQuery={fetchQuery}
							rootEntityName={fetchQuery.entity.name}
							effectiveEntityName={effectiveEntityName}
							onRootRecord={isInRootFilter && !entityTarget}
							scope={valueofScope}
							sameAlias={isInRootFilter ? node.entityname : valueofScope?.selfAlias}
							valueof={node.valueof ?? ""}
							compatibleTypes={compatibleTypes}
							typeStatus={valueofTypeStatus}
							typeLabel={attributeTypeLabel}
							onChange={(valueof) => onUpdate({ valueof: valueof ?? "" })}
						/>
					) : usesWildcardField ? (
						<WildcardValueField
							key={node.id}
							operator={node.operator}
							value={node.value}
							advice={worst(valueError, valueAdvice)}
							onChange={(value) => onUpdate({ value })}
						/>
					) : usesHierarchyField ? (
						<HierarchyValueField
							key={node.id}
							entityName={effectiveEntityName}
							metadata={entityMetadata}
							value={node.value}
							onChange={(value) => onUpdate({ value })}
						/>
					) : (
						<InfoField
							label="Value"
							valueField
							busy={valueofTypeStatus === "loading"}
							validation={worst(guidValidation, valueError, valueAdvice)}
							info={
								<Info
									text="The value to compare the attribute with."
									href={DOCS.filterRows}
								/>
							}
						>
							{renderLiteralValue()}
						</InfoField>
					))}

				{/* Settings Dataverse ignores here (parsed XML or after an operator change) */}
				{!requiresValue && node.valueof !== undefined && (
					<LeftoverSetting
						text={`Compare to: ${node.valueof || "(empty)"}`}
						validation={{
							state: "warning",
							message:
								valueofFinding?.message ??
								(node.operator
									? `The '${node.operator}' operator doesn't compare to a value.`
									: "Choose an operator first: eq, ne, gt, ge, lt or le compare to another attribute."),
						}}
						onRemove={() => onUpdate({ valueof: undefined })}
					/>
				)}
				{/* condition/@aggregate isn't in the condition reference (#98: labelled undocumented) */}
				{node.aggregate && (
					<LeftoverSetting
						text={`Aggregate (undocumented): ${node.aggregate}`}
						validation={{
							state: "warning",
							message:
								findingFor(findings, "aggregate")?.message ??
								"Dataverse ignores aggregate on a condition. FetchXML can't filter on aggregate values.",
						}}
						onRemove={() => onUpdate({ aggregate: undefined })}
					/>
				)}
			</div>
		</div>
	);
}
