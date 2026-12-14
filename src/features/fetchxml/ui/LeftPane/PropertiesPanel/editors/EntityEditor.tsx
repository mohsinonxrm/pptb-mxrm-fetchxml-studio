/**
 * Property editor for the root <entity>: the entity picker (#280: changing it starts the query over,
 * after asking when the query has content), the entity's names, and the report prefiltering
 * attributes (#90b).
 * https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/reference/entity
 */

import {
	Accordion,
	AccordionHeader,
	AccordionItem,
	AccordionPanel,
	Badge,
	Input,
} from "@fluentui/react-components";
import type { EntityNode } from "../../../../model/nodes";
import { DOCS } from "../docLinks";
import { useEditorStyles } from "../editorStyles";
import { Info, InfoCheckbox, InfoField } from "../fields";
import { useEntityInfo } from "../useEditorMetadata";
import { EntityPicker } from "../../EntityPicker";
import { useEntityScope } from "../../../../state/entityScopeContext";
import { MetadataLoadWarning } from "../MetadataLoadWarning";

interface EntityEditorProps {
	node: EntityNode;
	onUpdate: (updates: Record<string, unknown>) => void;
}

export function EntityEditor({ node, onUpdate }: EntityEditorProps) {
	const styles = useEditorStyles();
	const { metadata } = useEntityInfo(node.name);
	const displayName = metadata?.DisplayName?.UserLocalizedLabel?.Label;
	const scope = useEntityScope();
	const parameterName = node.prefilterParameterName ?? "";
	const prefilteringSet = !!node.enablePrefiltering || parameterName !== "";

	return (
		<div className={styles.container}>
			{/* Metadata that couldn't load, with Retry (#201) */}
			<MetadataLoadWarning entityName={node.name} />
			<div className={styles.section}>
				<InfoField
					label="Entity"
					hint="Changing it starts the query over for that entity. You can undo it."
					info={<Info text="The entity the query is based on." href={DOCS.entity} />}
				>
					<EntityPicker value={node.name} onPick={scope.changeEntity} />
				</InfoField>
				<dl className={styles.facts}>
					<dt>Display name</dt>
					<dd>{displayName ?? "—"}</dd>
					<dt>Logical name</dt>
					<dd className={styles.mono}>{node.name}</dd>
					<dt>Entity set</dt>
					<dd className={styles.mono}>{metadata?.EntitySetName ?? "—"}</dd>
				</dl>
			</div>

			<Accordion collapsible defaultOpenItems={prefilteringSet ? ["prefilter"] : []}>
				<AccordionItem value="prefilter">
					<AccordionHeader>
						<span className={styles.accordionHeader}>
							Report prefiltering
							{prefilteringSet && (
								<Badge appearance="tint" size="small" color="informative">
									set
								</Badge>
							)}
						</span>
					</AccordionHeader>
					<AccordionPanel>
						<div className={styles.accordionPanel}>
							<InfoCheckbox
								label="Enable prefiltering"
								checked={!!node.enablePrefiltering}
								onChange={(checked) =>
									onUpdate({ enablePrefiltering: checked ? true : undefined })
								}
								info={
									<Info
										text="For SQL Server Reporting Services (Fetch-based) reports: lets people filter the report's records with Advanced Find before it runs. Dataverse ignores these attributes when the query runs here."
										href={DOCS.reportPrefiltering}
									/>
								}
							/>
							{(node.enablePrefiltering || parameterName) && (
								<InfoField
									label="Parameter name"
									validation={
										parameterName && !parameterName.startsWith("CRM_")
											? {
													state: "warning",
													message:
														"Start the name with CRM_ so the report hides the parameter.",
												}
											: undefined
									}
									info={
										<Info
											text="The report parameter that receives the prefilter."
											href={DOCS.reportPrefiltering}
										/>
									}
								>
									<Input
										className={styles.mono}
										value={parameterName}
										placeholder="CRM_FilteredAccount"
										onChange={(_, data) =>
											onUpdate({
												prefilterParameterName: data.value || undefined,
											})
										}
									/>
								</InfoField>
							)}
						</div>
					</AccordionPanel>
				</AccordionItem>
			</Accordion>
		</div>
	);
}
