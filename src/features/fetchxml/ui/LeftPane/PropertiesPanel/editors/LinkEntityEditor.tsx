/**
 * Property editor for <link-entity>: name, from / to, link-type, alias and intersect (#90b, #86).
 * https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/reference/link-entity
 *
 * Verified live (2026-10-14): a link-entity inside a filter must be any / not any / all / not all;
 * joined link-entities accept all nine types; exists, in and the four filter types return nothing,
 * so attribute, all-attributes and order fail there (0x80041121). Filters and nested link-entities
 * are fine with every type.
 */

import { useState, useEffect, useRef } from "react";
import {
	Button,
	Dialog,
	DialogActions,
	DialogBody,
	DialogContent,
	DialogSurface,
	DialogTitle,
	Dropdown,
	Input,
	Link,
	Option,
	OptionGroup,
} from "@fluentui/react-components";
import { debugLog } from "../../../../../../shared/utils/debug";
import type { LinkEntityNode, LinkType } from "../../../../model/nodes";
import type { RuleFinding } from "../../../../model/fetchxmlRules";
import { NON_RETURNING_LINK_TYPES } from "../../../../model/fetchxmlRules";
import { sanitizeAlias } from "../../../../model/aliasUtils";
import { AttributePicker } from "../../../../../../shared/components/AttributePicker";
import {
	RelationshipPicker,
	type RelationshipLoadIssue,
	type RelationshipOption,
} from "../../../../../../shared/components/RelationshipPicker";
import { planManyToManyJoin } from "../../../../model/manyToMany";
import { loadEntityMetadata } from "../../../../api/dataverseMetadata";
import { useBuilder } from "../../../../state/builderContext";
import { collectTakenAliases, generateUniqueAlias } from "../../../../model/aliasUtils";
import { findLinkAliasReferences, type LinkAliasReference } from "../../../../model/treeUtils";
import { DOCS } from "../docLinks";
import { useEditorStyles } from "../editorStyles";
import {
	Info,
	InfoCheckbox,
	InfoField,
	LeftoverSetting,
	SectionHeading,
	type Validation,
} from "../fields";
import { LIST_POSITIONING } from "../../../../../../shared/components/listPositioning";
import { findingFor } from "../ruleFindings";

/** Descriptions follow the link-entity reference and filter-rows (including the inverted all / not all). */
const LINK_TYPES: Record<LinkType, { label: string; description: string }> = {
	inner: { label: "Inner", description: "Default. Only records with a matching related record." },
	outer: { label: "Outer", description: "Also records without a matching related record." },
	exists: {
		label: "Exists",
		description: "Like inner, using EXISTS: each record once, no related attributes.",
	},
	in: {
		label: "In",
		description: "Like inner, using IN: each record once, no related attributes.",
	},
	matchfirstrowusingcrossapply: {
		label: "Match first row",
		description: "Like inner, matching only one related record: each record once.",
	},
	any: {
		label: "Any",
		description: "Records with at least one related record matching this link-entity's filter.",
	},
	"not any": {
		label: "Not any",
		description: "Records with no related record matching this link-entity's filter.",
	},
	all: {
		label: "All",
		description:
			"Records with related records, none of which match the filter. Invert the filter to require every related record to match.",
	},
	"not all": { label: "Not all", description: "The same as Any, despite the name." },
	// Kept when parsed, not offered: not in the reference, but Dataverse accepts it
	natural: {
		label: "Natural",
		description: "Not in the FetchXML reference; Dataverse accepts it.",
	},
};
const JOIN_TYPES: LinkType[] = ["inner", "outer", "exists", "in", "matchfirstrowusingcrossapply"];
const RELATED_TYPES: LinkType[] = ["any", "not any", "all", "not all"];

interface LinkEntityEditorProps {
	node: LinkEntityNode;
	/** The entity / link-entity this link-entity joins from */
	parentEntityName: string;
	/** The link-entity is inside a filter (any / not any / all / not all only) */
	inFilter: boolean;
	/** Query-rule findings for this node (fetchxmlRules.ts) */
	findings: readonly RuleFinding[];
	onUpdate: (updates: Record<string, unknown>) => void;
}

/** Shown while the link-entity this one sits in has no entity yet (#345) */
const PARENT_NOT_SET =
	"Set up the link-entity this one is inside first: pick its relationship or enter its entity.";

export function LinkEntityEditor({
	node,
	parentEntityName,
	inFilter,
	findings,
	onUpdate,
}: LinkEntityEditorProps) {
	const styles = useEditorStyles();
	const { addLinkEntityWithConfig, fetchQuery, updateNode, history } = useBuilder();
	// The conditions and orders that use this link-entity's alias, taken when an alias edit starts:
	// they follow the rename by node, even if the alias briefly matches another one while typing
	const aliasReferences = useRef<LinkAliasReference[] | null>(null);
	// The alias before that edit, put back when one that can't be used is typed
	const aliasBefore = useRef<string | undefined>(undefined);
	// The root entity's name typed as the alias (#457, owner decision): Dataverse reads entityname with
	// it as the root entity, so the query keeps the alias it had. The field shows it while typing, as
	// "account_2" starts with it, and the reason stays after leaving until the alias changes.
	const [refused, setRefused] = useState<"typing" | "left" | null>(null);
	const rootName = fetchQuery?.entity.name ?? "";
	useEffect(() => setRefused((current) => (current === "left" ? null : current)), [node.alias]);

	/** Points the references taken above at the new alias; with no alias they keep the old one (flagged) */
	const renameAliasReferences = (references: LinkAliasReference[], alias: string | undefined) => {
		if (!alias) return;
		for (const ref of references) {
			updateNode(
				ref.nodeId,
				ref.field === "valueof"
					? { valueof: `${alias}.${ref.attribute}` }
					: { entityname: alias },
			);
		}
	};

	const handleAliasChange = (value: string) => {
		const alias = sanitizeAlias(value) || undefined;
		if (!aliasReferences.current) {
			aliasBefore.current = node.alias;
			aliasReferences.current = node.alias
				? findLinkAliasReferences(fetchQuery, node.id, node.alias)
				: [];
		}
		// A query that came with this alias may have it back: Dataverse runs it
		if (alias && alias === rootName && aliasBefore.current !== rootName) {
			setRefused("typing");
			// Not the part typed on the way ("accoun")
			applyAlias(aliasBefore.current);
			return;
		}
		setRefused(null);
		applyAlias(alias);
	};

	const applyAlias = (alias: string | undefined) => {
		const references = aliasReferences.current ?? [];
		// One undo step with the references it renames, merging while typing like any field (#192)
		history.transaction(
			"Edit link-entity",
			() => {
				onUpdate({ alias });
				renameAliasReferences(references, alias);
			},
			{ mergeKey: `${node.id}:alias`, target: node.id },
		);
	};
	const [pendingLinkType, setPendingLinkType] = useState<LinkType | null>(null);
	const [relationshipError, setRelationshipError] = useState<string | null>(null);
	// The picker couldn't load relationships or their display names (#201)
	const [loadIssue, setLoadIssue] = useState<RelationshipLoadIssue | undefined>(undefined);

	// Offer the relationship picker until the link-entity has an entity. Not while its name is typed:
	// the field would move with each first and last letter (#455)
	const isBlank = !node.name;
	const typingEntity = useRef<{ wasBlank: boolean } | null>(null);
	const [useRelationshipPicker, setUseRelationshipPicker] = useState(isBlank);
	useEffect(() => {
		if (!typingEntity.current) setUseRelationshipPicker(isBlank);
	}, [node.id, isBlank]);
	const leaveEntityField = () => {
		const wasBlank = typingEntity.current?.wasBlank;
		typingEntity.current = null;
		setUseRelationshipPicker(isBlank);
		// Typed for a new one: it gets an alias, as with a relationship. Without one, a second join to
		// the same entity can't be filtered or sorted by.
		if (wasBlank && node.name && !node.alias && fetchQuery)
			onUpdate({
				alias: generateUniqueAlias(node.name, collectTakenAliases(fetchQuery, node.id)),
			});
	};

	const returned = [
		node.attributes.length > 0 &&
			`${node.attributes.length} attribute${node.attributes.length === 1 ? "" : "s"}`,
		node.allAttributes?.enabled && "all attributes",
		node.orders.length > 0 &&
			`${node.orders.length} sort${node.orders.length === 1 ? "" : "s"}`,
	].filter((x): x is string => !!x);
	const returnedCount =
		node.attributes.length + (node.allAttributes?.enabled ? 1 : 0) + node.orders.length;

	const handleLinkTypeChange = (linkType: LinkType) => {
		if (NON_RETURNING_LINK_TYPES.has(linkType) && returned.length > 0) {
			setPendingLinkType(linkType);
		} else {
			onUpdate({ linkType });
		}
	};

	const confirmLinkTypeChange = (removeReturned: boolean) => {
		if (pendingLinkType) {
			onUpdate(
				removeReturned
					? {
							linkType: pendingLinkType,
							attributes: [],
							allAttributes: undefined,
							orders: [],
						}
					: { linkType: pendingLinkType },
			);
		}
		setPendingLinkType(null);
	};

	/**
	 * N:N (#85): join through the intersect entity with two nested link-entities, as documented
	 * (join-tables#many-to-many-relationships). This link-entity becomes the intersect entity and the
	 * related entity is added inside it, with the alias, so its attributes go there.
	 */
	const applyManyToMany = async (relationship: RelationshipOption) => {
		setRelationshipError(null);
		try {
			if (!relationship.intersectEntity)
				throw new Error("the relationship has no intersect entity.");
			const target =
				relationship.referencingEntity === parentEntityName
					? relationship.referencedEntity
					: relationship.referencingEntity;
			const [parentMetadata, targetMetadata] = await Promise.all([
				loadEntityMetadata(parentEntityName),
				loadEntityMetadata(target),
			]);
			const join = planManyToManyJoin(
				parentEntityName,
				parentMetadata.PrimaryIdAttribute,
				{
					Entity1LogicalName: relationship.referencingEntity,
					Entity2LogicalName: relationship.referencedEntity,
					Entity1IntersectAttribute: relationship.referencingAttribute,
					Entity2IntersectAttribute: relationship.referencedAttribute,
					IntersectEntityName: relationship.intersectEntity,
				},
				() => targetMetadata.PrimaryIdAttribute,
			);
			if (!join)
				throw new Error(`${parentEntityName} isn't part of ${relationship.schemaName}.`);
			// One undo step (#192)
			history.transaction(
				"Edit link-entity",
				() => {
					onUpdate({
						name: join.intersect.name,
						from: join.intersect.from,
						to: join.intersect.to,
						intersect: true,
						alias: undefined,
						relationshipType: "NN",
					});
					addLinkEntityWithConfig(
						node.id,
						join.target.name,
						join.target.from,
						join.target.to,
						"inner",
						"NN",
					);
				},
				{ target: node.id },
			);
			setUseRelationshipPicker(false);
		} catch (error) {
			setRelationshipError(
				`Couldn't build the many-to-many join: ${error instanceof Error ? error.message : String(error)}`,
			);
		}
	};

	const handleRelationshipSelect = (relationship: RelationshipOption) => {
		if (relationship.type === "NN") {
			void applyManyToMany(relationship);
			return;
		}
		debugLog("linkEntityEditor", "Relationship selected:", {
			nodeId: node.id,
			parentEntityName,
			relationship,
		});
		const updates: Record<string, unknown> = {
			name: "",
			from: "",
			to: "",
			relationshipType: relationship.type,
		};

		// from = the related entity's attribute, to = the parent's attribute
		if (relationship.type === "1N") {
			if (relationship.referencedEntity === parentEntityName) {
				updates.name = relationship.referencingEntity;
				updates.from = relationship.referencingAttribute;
				updates.to = relationship.referencedAttribute;
			} else {
				updates.name = relationship.referencedEntity;
				updates.from = relationship.referencedAttribute;
				updates.to = relationship.referencingAttribute;
			}
		} else if (relationship.type === "N1") {
			if (relationship.referencingEntity === parentEntityName) {
				updates.name = relationship.referencedEntity;
				updates.from = relationship.referencedAttribute;
				updates.to = relationship.referencingAttribute;
			} else {
				updates.name = relationship.referencingEntity;
				updates.from = relationship.referencingAttribute;
				updates.to = relationship.referencedAttribute;
			}
		}
		// A new link-entity gets an alias for the related entity; one that has an alias keeps it
		if (!node.alias && typeof updates.name === "string" && updates.name && fetchQuery)
			updates.alias = generateUniqueAlias(
				updates.name,
				collectTakenAliases(fetchQuery, node.id),
			);
		onUpdate(updates);
		setUseRelationshipPicker(false);
	};

	const offered = inFilter ? RELATED_TYPES : [...JOIN_TYPES, ...RELATED_TYPES];
	const linkTypeOption = (type: LinkType, secondary = LINK_TYPES[type]?.description) => (
		<Option key={type} value={type} text={LINK_TYPES[type]?.label ?? type}>
			<span className={styles.optionText}>
				{LINK_TYPES[type]?.label ?? type}
				<span className={styles.optionSecondary}>{secondary}</span>
			</span>
		</Option>
	);

	const fromToAdvice: Validation = !node.name
		? undefined // The entity first (#455)
		: !node.from && !node.to
			? {
					state: "warning",
					message:
						"Neither attribute is set: Dataverse uses the system many-to-many relationship between the entities, and fails (0x80041102) if there isn't one.",
				}
			: !node.from || !node.to
				? {
						state: "warning",
						message:
							"Set both attributes. With only one, Dataverse tries to work out the other from the relationship definitions.",
					}
				: undefined;

	return (
		<div className={styles.container}>
			{useRelationshipPicker && (
				<div className={styles.section}>
					<SectionHeading>Relationship</SectionHeading>
					<InfoField
						label="Relationship"
						firstField
						hint={
							!parentEntityName ? (
								PARENT_NOT_SET
							) : loadIssue?.kind === "names" ? (
								<>
									Showing logical names: display names couldn't be loaded (
									{loadIssue.message}).{" "}
									<Link as="button" onClick={loadIssue.retry}>
										Retry
									</Link>
								</>
							) : (
								"Fills in the entity and the attributes to match. A many-to-many relationship adds its intersect entity with the related entity inside it. Or set them below."
							)
						}
						validation={
							relationshipError
								? { state: "error", message: relationshipError }
								: loadIssue?.kind === "relationships"
									? {
											state: "error",
											message: (
												<>
													{loadIssue.message}{" "}
													<Link as="button" onClick={loadIssue.retry}>
														Retry
													</Link>
												</>
											),
										}
									: undefined
						}
						info={
							<Info
								text={`The relationships of ${parentEntityName || "the link-entity this one is inside"}.`}
								href={DOCS.joinTables}
							/>
						}
					>
						<RelationshipPicker
							entityLogicalName={parentEntityName}
							onChange={handleRelationshipSelect}
							onLoadIssue={setLoadIssue}
							placeholder="Select a relationship…"
							disabled={!parentEntityName}
						/>
					</InfoField>
				</div>
			)}

			<div className={styles.section}>
				<SectionHeading>Link-entity</SectionHeading>

				<InfoField
					label="Entity"
					required
					validation={
						!node.name
							? {
									state: "error",
									message: "Enter the logical name of the related entity.",
								}
							: undefined
					}
					info={
						<Info
							text="The logical name of the related entity."
							href={DOCS.linkEntity}
						/>
					}
				>
					<Input
						className={styles.mono}
						value={node.name}
						onFocus={() => {
							typingEntity.current = { wasBlank: isBlank };
						}}
						onChange={(_, data) => onUpdate({ name: data.value })}
						onBlur={leaveEntityField}
						placeholder="e.g. contact"
					/>
				</InfoField>

				<InfoField
					label="From attribute"
					validation={fromToAdvice}
					info={
						<Info
							text={`The ${node.name || "related entity"} attribute that matches the To attribute. Not technically required, but usually set. Both attributes should have the same type.`}
							href={DOCS.linkEntityFromTo}
						/>
					}
				>
					<AttributePicker
						entityLogicalName={node.name}
						value={node.from ?? ""}
						onChange={(logicalName) => onUpdate({ from: logicalName || undefined })}
						placeholder="Select an attribute"
						disabled={!node.name}
					/>
				</InfoField>

				<InfoField
					label="To attribute"
					hint={parentEntityName ? undefined : PARENT_NOT_SET}
					info={
						<Info
							text={`The ${parentEntityName || "parent"} attribute that matches the From attribute. Not technically required, but usually set.`}
							href={DOCS.linkEntityFromTo}
						/>
					}
				>
					<AttributePicker
						entityLogicalName={parentEntityName}
						value={node.to ?? ""}
						onChange={(logicalName) => onUpdate({ to: logicalName || undefined })}
						placeholder="Select an attribute"
						disabled={!parentEntityName}
					/>
				</InfoField>

				<InfoField
					label="Link type"
					validation={findingFor(findings, "link-type")}
					hint={
						inFilter
							? "Inside a filter, a link-entity checks related records and returns nothing."
							: undefined
					}
					info={
						<Info
							text={
								LINK_TYPES[node.linkType]?.description ??
								"How the related records are matched."
							}
							href={DOCS.linkEntity}
						/>
					}
				>
					<Dropdown
						positioning={LIST_POSITIONING}
						value={LINK_TYPES[node.linkType]?.label ?? node.linkType}
						selectedOptions={[node.linkType]}
						onOptionSelect={(_, data) =>
							data.optionValue && handleLinkTypeChange(data.optionValue as LinkType)
						}
					>
						{!offered.includes(node.linkType) &&
							linkTypeOption(
								node.linkType,
								inFilter ? "Not allowed inside a filter" : undefined,
							)}
						{inFilter ? (
							RELATED_TYPES.map((t) => linkTypeOption(t))
						) : (
							<>
								<OptionGroup label="Join">
									{JOIN_TYPES.map((t) => linkTypeOption(t))}
								</OptionGroup>
								<OptionGroup label="Filter on related records">
									{RELATED_TYPES.map((t) => linkTypeOption(t))}
								</OptionGroup>
							</>
						)}
					</Dropdown>
				</InfoField>

				<InfoField
					label="Alias"
					validation={
						(refused !== "typing" && findingFor(findings, "alias")) ||
						(refused
							? {
									// Once left, the field has the alias it had, which is fine
									state: refused === "typing" ? "error" : "warning",
									message: `An alias can't be the root entity's name: Dataverse reads "${rootName}" as the root entity.`,
								}
							: undefined)
					}
					info={
						<Info
							text="The name to use for this link-entity in conditions (entity, compare to) and sorts. Without one, Dataverse generates a name ({name}{N}) that the query can't reference. Letters, digits and underscores; starts with a letter or underscore."
							href={DOCS.linkEntity}
						/>
					}
				>
					<Input
						className={styles.mono}
						value={refused === "typing" ? rootName : (node.alias ?? "")}
						onChange={(_, data) => handleAliasChange(data.value)}
						onBlur={() => {
							if (refused === "typing") setRefused("left");
							aliasReferences.current = null;
						}}
						placeholder="e.g. parent_account"
					/>
				</InfoField>

				<InfoCheckbox
					label="Intersect"
					checked={!!node.intersect}
					onChange={(checked) => onUpdate({ intersect: checked ? true : undefined })}
					info={
						<Info
							text="Shows that this link-entity only joins (typically the intersect entity of a many-to-many relationship) and returns no attributes on purpose. It doesn't change how the query runs."
							href={DOCS.linkEntity}
						/>
					}
				/>

				{node.visible !== undefined && (
					<LeftoverSetting
						text={`Visible: ${node.visible}`}
						validation={{
							state: "none",
							message:
								findingFor(findings, "visible")?.message ??
								"Dataverse ignores visible.",
						}}
						onRemove={() => onUpdate({ visible: undefined })}
					/>
				)}
			</div>

			<Dialog
				modalType="alert"
				open={pendingLinkType !== null}
				onOpenChange={(_, data) => !data.open && setPendingLinkType(null)}
			>
				<DialogSurface>
					<DialogBody>
						<DialogTitle>
							Change the link type to{" "}
							{pendingLinkType ? LINK_TYPES[pendingLinkType].label : ""}?
						</DialogTitle>
						<DialogContent>
							The {pendingLinkType ? LINK_TYPES[pendingLinkType].label : ""} link type
							returns no attributes, so Dataverse rejects this link-entity&apos;s{" "}
							{returned.join(" and ")}. Remove {returnedCount === 1 ? "it" : "them"}{" "}
							now? Its filters and nested link-entities are kept.
						</DialogContent>
						<DialogActions position="start">
							<Button onClick={() => confirmLinkTypeChange(false)}>
								Change only
							</Button>
						</DialogActions>
						<DialogActions position="end">
							<Button onClick={() => setPendingLinkType(null)}>Cancel</Button>
							<Button
								appearance="primary"
								onClick={() => confirmLinkTypeChange(true)}
							>
								Change and remove
							</Button>
						</DialogActions>
					</DialogBody>
				</DialogSurface>
			</Dialog>
		</div>
	);
}
