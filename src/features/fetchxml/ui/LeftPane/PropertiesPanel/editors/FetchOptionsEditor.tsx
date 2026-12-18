/**
 * Property editor for the <fetch> element: every attribute in the FetchXML reference (#90b).
 * https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/reference/fetch
 *
 * The options are a table (#285): a search finds any of them, and advanced ones show with
 * "Show advanced", or when they're set.
 */

import { Fragment, useEffect, useId, useRef, useState, type ReactNode } from "react";
import {
	Button,
	Caption1,
	Checkbox,
	Dropdown,
	Field,
	Input,
	MessageBar,
	MessageBarBody,
	Option,
	SearchBox,
	Switch,
	Tag,
	TagGroup,
	Text,
	makeStyles,
	tokens,
} from "@fluentui/react-components";
import type { FetchNode } from "../../../../model/nodes";
import type { RuleFinding } from "../../../../model/fetchxmlRules";
import { getDataSourceIssue } from "../../../../model/attributeCapabilities";
import {
	planAggregateOff,
	hasAggregateOffChanges,
	type AggregateOffPlan,
} from "../../../../model/aggregateToggle";
import { useBuilder } from "../../../../state/builderContext";
import { DOCS } from "../docLinks";
import { useEditorStyles } from "../editorStyles";
import { Info, InfoCheckbox, InfoField, NumberField, SectionHeading } from "../fields";
import { findingFor, worst } from "../ruleFindings";
import { useEntityInfo } from "../useEditorMetadata";
import { MetadataLoadWarning } from "../MetadataLoadWarning";
import { filterQueryOptions, type QueryOptionEntry } from "../queryOptionsFilter";
import { useAnnouncer } from "../../../../../../shared/feedback/useAnnouncer";
import { LIST_POSITIONING } from "../../../../../../shared/components/listPositioning";
import { AggregateOffDialog } from "./AggregateOffDialog";

/** Documented query hint names (fetch reference › options) and the SQL Server hint each applies. */
const DOCUMENTED_HINTS: readonly { name: string; sql: string }[] = [
	{ name: "ForceOrder", sql: "FORCE ORDER" },
	{ name: "DisableRowGoal", sql: "USE HINT DISABLE_OPTIMIZER_ROWGOAL" },
	{ name: "EnableOptimizerHotfixes", sql: "USE HINT ENABLE_QUERY_OPTIMIZER_HOTFIXES" },
	{ name: "LoopJoin", sql: "LOOP JOIN" },
	{ name: "MergeJoin", sql: "MERGE JOIN" },
	{ name: "HashJoin", sql: "HASH JOIN" },
	{ name: "NO_PERFORMANCE_SPOOL", sql: "NO_PERFORMANCE_SPOOL" },
	{
		name: "ENABLE_HIST_AMENDMENT_FOR_ASC_KEYS",
		sql: "USE HINT ENABLE_HIST_AMENDMENT_FOR_ASC_KEYS",
	},
];

const useStyles = makeStyles({
	// Stays in view while the options scroll under it
	tools: {
		position: "sticky",
		top: 0,
		zIndex: 1,
		display: "flex",
		flexWrap: "wrap",
		alignItems: "center",
		gap: tokens.spacingHorizontalS,
		paddingBlock: tokens.spacingVerticalXS,
		backgroundColor: tokens.colorNeutralBackground1,
	},
	search: { flex: "1 1 160px", minWidth: 0 },
	empty: {
		display: "flex",
		flexDirection: "column",
		alignItems: "flex-start",
		gap: tokens.spacingVerticalS,
	},
	// An advanced option shown because it's set, with the note that says so as its description
	setGroup: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalXXS },
});

/** How long the search waits for typing to pause before saying how many options it shows */
export const SEARCH_SETTLE_MS = 700;

interface QueryOption extends QueryOptionEntry {
	render: () => ReactNode;
}

interface FetchOptionsEditorProps {
	node: FetchNode;
	/** Query-rule findings for this node (fetchxmlRules.ts) */
	findings: readonly RuleFinding[];
	onUpdate: (updates: Record<string, unknown>) => void;
	/** Kept by the Properties panel, so it lasts while another node is selected (#285) */
	showAdvanced: boolean;
	onShowAdvancedChange: (show: boolean) => void;
}

export function FetchOptionsEditor({
	node,
	findings,
	onUpdate,
	showAdvanced,
	onShowAdvancedChange,
}: FetchOptionsEditorProps) {
	const styles = useEditorStyles();
	const own = useStyles();
	const { options } = node;
	const { retrieveAllRecords, setRetrieveAllRecords, updateNode, removeNode, history } =
		useBuilder();
	const entityInfo = useEntityInfo(node.entity.name);
	const [aggregateOffPlan, setAggregateOffPlan] = useState<AggregateOffPlan | null>(null);
	const [search, setSearch] = useState("");
	const searchRef = useRef<HTMLInputElement>(null);
	// Advanced options that have been set while this editor was open: clearing one keeps its field
	// until another node is selected, so it doesn't vanish mid-edit (#98)
	const [kept, setKept] = useState<ReadonlySet<string>>(() => new Set());

	const flag = (field: keyof FetchNode["options"]) => (checked: boolean) =>
		onUpdate({ [field]: checked ? true : undefined });

	// Turning aggregate off: offer to clean up aggregate-only settings (D4)
	const handleAggregateChange = (checked: boolean) => {
		if (checked) return onUpdate({ aggregate: true });
		const plan = planAggregateOff(node);
		if (hasAggregateOffChanges(plan)) return setAggregateOffPlan(plan);
		onUpdate({ aggregate: undefined });
	};
	const applyAggregateOff = (plan: AggregateOffPlan) => {
		// One undo step (#192)
		history.transaction(
			"Turn off aggregate",
			() => {
				for (const { nodeId, updates } of plan.updates) updateNode(nodeId, updates);
				for (const nodeId of plan.removeNodeIds) removeNode(nodeId);
				onUpdate({ aggregate: undefined, aggregateLimit: undefined });
			},
			{ target: node.id },
		);
		setAggregateOffPlan(null);
	};

	// top can't be combined with count, page or returntotalrecordcount (0x80040203)
	const hasTop = options.top !== undefined;
	const hasPaging =
		options.count !== undefined ||
		options.page !== undefined ||
		options.returnTotalRecordCount === true;
	const topConflict = findingFor(findings, "top");
	const notWithTop = "Not available with Maximum rows (top).";
	const notWithPaging =
		"Not available with paging (page size, page number or total record count).";

	const hints = options.queryHints ?? [];
	const documentedNames = new Set(DOCUMENTED_HINTS.map((h) => h.name.toLowerCase()));
	const otherHints = hints.filter((h) => !documentedNames.has(h.toLowerCase()));
	const hasHint = (name: string) => hints.some((h) => h.toLowerCase() === name.toLowerCase());
	const toggleHint = (name: string, on: boolean) => {
		const next = on
			? [...hints, name]
			: hints.filter((h) => h.toLowerCase() !== name.toLowerCase());
		onUpdate({ queryHints: next.length > 0 ? next : undefined });
	};

	const retentionEnabled = entityInfo.metadata?.IsRetentionEnabled;
	const dataSourceIssue = getDataSourceIssue(options.dataSource, {
		logicalName: node.entity.name,
		isRetentionEnabled: retentionEnabled,
	});
	const dataSourceLabel =
		options.dataSource === "retained"
			? "Retained data (long-term retention)"
			: options.dataSource === "bin"
				? "bin (undocumented)"
				: (options.dataSource ?? "Active data (default)");
	const isAggregate = options.aggregate === true;

	const all: QueryOption[] = [
		{
			key: "top",
			section: "Results",
			label: "Maximum rows (top)",
			terms: "limit",
			render: () => (
				<NumberField
					label="Maximum rows (top)"
					value={options.top}
					min={1}
					max={5000}
					rangeSeverity="warning"
					placeholder="No limit"
					disabled={hasPaging && !hasTop}
					hint={hasPaging && !hasTop ? notWithPaging : undefined}
					validation={worst(topConflict, findingFor(findings, "top"))}
					onChange={(value) => onUpdate({ top: value })}
					info={
						<Info
							text="Returns at most this many records (up to 5,000). Can't be combined with paging."
							href={DOCS.limitRows}
						/>
					}
				/>
			),
		},
		{
			key: "distinct",
			section: "Results",
			label: "Distinct rows",
			terms: "duplicates",
			render: () => (
				<InfoCheckbox
					label="Distinct rows"
					checked={options.distinct === true}
					onChange={flag("distinct")}
					validation={findingFor(findings, "distinct")}
					info={
						<Info
							text="Leaves out duplicate rows from the results."
							href={DOCS.distinctResults}
						/>
					}
				/>
			),
		},
		{
			key: "aggregate",
			section: "Results",
			label: "Aggregate query",
			terms: "group by count sum average minimum maximum",
			render: () => (
				<InfoCheckbox
					label="Aggregate query"
					checked={isAggregate}
					onChange={handleAggregateChange}
					validation={findingFor(findings, "aggregate")}
					info={
						<Info
							text="Groups records and calculates values (count, sum, average, minimum, maximum). Every attribute then needs Group by or an aggregate function, and an alias."
							href={DOCS.aggregate}
						/>
					}
				/>
			),
		},
		{
			key: "total",
			section: "Results",
			label: "Return total record count",
			terms: "returntotalrecordcount",
			render: () => (
				<InfoCheckbox
					label="Return total record count"
					checked={options.returnTotalRecordCount === true}
					onChange={flag("returnTotalRecordCount")}
					disabled={hasTop && !options.returnTotalRecordCount}
					hint={hasTop && !options.returnTotalRecordCount ? notWithTop : undefined}
					validation={options.returnTotalRecordCount ? topConflict : undefined}
					info={
						<Info
							text="Returns how many records match the query, up to 5,000 (500 for elastic entities), shown with the results. When more match, the count shows as 5,000+."
							href={DOCS.countRows}
						/>
					}
				/>
			),
		},
		{
			key: "raw",
			section: "Results",
			label: "Sort option sets by value",
			terms: "useraworderby choices order",
			advanced: true,
			set: options.useRawOrderBy === true,
			render: () => (
				<InfoCheckbox
					label="Sort option sets by value"
					checked={options.useRawOrderBy === true}
					onChange={flag("useRawOrderBy")}
					info={
						<Info
							text="Sorts option set (choice) attributes by their integer value instead of their label, for every option set attribute the query sorts by."
							href={DOCS.orderRows}
						/>
					}
				/>
			),
		},
		{
			key: "retrieveAll",
			section: "Paging",
			label: "Retrieve all records",
			terms: "every page",
			render: () => (
				// The stored value is kept while top is set, so clearing top turns it back on (#285)
				<Field
					hint={
						hasTop
							? notWithTop
							: "Run loads every page, which can take a while on large entities. The Results tab shows progress and Stop."
					}
				>
					<Switch
						label="Retrieve all records"
						checked={retrieveAllRecords && !hasTop}
						disabled={hasTop}
						onChange={(_, data) => setRetrieveAllRecords(data.checked)}
					/>
				</Field>
			),
		},
		{
			key: "count",
			section: "Paging",
			label: "Page size (count)",
			render: () => (
				<NumberField
					label="Page size (count)"
					value={options.count}
					min={1}
					max={5000}
					rangeSeverity="warning"
					placeholder="5,000"
					disabled={hasTop && options.count === undefined}
					hint={hasTop && options.count === undefined ? notWithTop : undefined}
					validation={
						options.count !== undefined
							? worst(topConflict, findingFor(findings, "count"))
							: undefined
					}
					onChange={(value) => onUpdate({ count: value })}
					info={
						<Info
							text="Number of records per page (up to 5,000)."
							href={DOCS.pageResults}
						/>
					}
				/>
			),
		},
		{
			key: "page",
			section: "Paging",
			label: "Page number",
			advanced: true,
			set: options.page !== undefined,
			render: () => (
				<NumberField
					label="Page number"
					value={options.page}
					min={1}
					placeholder="1"
					disabled={hasTop && options.page === undefined}
					hint={hasTop && options.page === undefined ? notWithTop : undefined}
					validation={
						options.page !== undefined
							? worst(topConflict, findingFor(findings, "page"))
							: undefined
					}
					onChange={(value) => onUpdate({ page: value })}
					info={
						<Info text="Which page to return, starting at 1." href={DOCS.pageResults} />
					}
				/>
			),
		},
		{
			key: "cookie",
			section: "Paging",
			label: "Paging cookie",
			terms: "paging-cookie",
			advanced: true,
			set: options.pagingCookie !== undefined,
			render: () => (
				<InfoField
					label="Paging cookie"
					hint="Copy it from the previous page's results."
					info={
						<Info
							text="Makes retrieving the next page more efficient. It must come from the page before the one requested."
							href={DOCS.pageResults}
						/>
					}
				>
					<Input
						className={styles.mono}
						value={options.pagingCookie ?? ""}
						placeholder="<cookie … />"
						onChange={(_, data) => onUpdate({ pagingCookie: data.value || undefined })}
					/>
				</InfoField>
			),
		},
		{
			key: "dataSource",
			section: "Data source",
			label: "Read from",
			terms: "datasource retained long-term retention",
			render: () => (
				<InfoField
					label="Read from"
					validation={
						dataSourceIssue
							? { state: "error", message: dataSourceIssue }
							: findingFor(findings, "datasource")
					}
					info={
						<Info
							text="Retained data queries records moved to Dataverse long-term retention. The entity must have long-term retention enabled."
							href={DOCS.dataRetention}
						/>
					}
				>
					<Dropdown
						positioning={LIST_POSITIONING}
						value={dataSourceLabel}
						selectedOptions={[options.dataSource ?? "active"]}
						onOptionSelect={(_, data) =>
							onUpdate({
								dataSource:
									data.optionValue === "active" ? undefined : data.optionValue,
							})
						}
					>
						<Option value="active">Active data (default)</Option>
						<Option
							value="retained"
							text="Retained data (long-term retention)"
							disabled={
								retentionEnabled === false && options.dataSource !== "retained"
							}
						>
							<span className={styles.optionText}>
								Retained data (long-term retention)
								{retentionEnabled === false && (
									<span className={styles.optionSecondary}>
										Not enabled for {node.entity.name}
									</span>
								)}
							</span>
						</Option>
						{options.dataSource === "bin" && (
							<Option value="bin">bin (undocumented)</Option>
						)}
					</Dropdown>
				</InfoField>
			),
		},
		{
			key: "late",
			section: "Performance",
			label: "Late materialize",
			terms: "latematerialize",
			advanced: true,
			set: options.latematerialize === true,
			render: () => (
				<InfoCheckbox
					label="Late materialize"
					checked={options.latematerialize === true}
					onChange={flag("latematerialize")}
					info={
						<Info
							text="Breaks the query into smaller parts and reassembles the results. Can help queries with many joins or many lookup and calculated attributes; can make simple queries slower."
							href={DOCS.lateMaterialize}
						/>
					}
				/>
			),
		},
		{
			key: "hints",
			section: "Performance",
			label: "Query hints (options)",
			terms: `sql ${[...DOCUMENTED_HINTS.map((h) => h.name), ...otherHints].join(" ")}`,
			advanced: true,
			set: hints.length > 0,
			render: () => (
				<>
					<InfoField
						label="Query hints (options)"
						info={
							<Info
								text="SQL Server query hints, passed through the options attribute."
								href={DOCS.fetchOptions}
							/>
						}
					>
						<div className={styles.checkboxGroup}>
							<MessageBar intent="warning" layout="multiline">
								<MessageBarBody>
									Use query hints only when Microsoft support recommends them.
									Incorrect use can damage query performance.
								</MessageBarBody>
							</MessageBar>
							{DOCUMENTED_HINTS.map((hint) => (
								<Checkbox
									key={hint.name}
									checked={hasHint(hint.name)}
									onChange={(_, data) =>
										toggleHint(hint.name, data.checked === true)
									}
									label={
										<span className={styles.optionText}>
											<span className={styles.mono}>{hint.name}</span>
											<Caption1 className={styles.secondary}>
												{hint.sql}
											</Caption1>
										</span>
									}
								/>
							))}
						</div>
					</InfoField>
					{otherHints.length > 0 && (
						<InfoField
							label="Other hints (kept as written)"
							info="Not documented option names. Dataverse accepts them, but Microsoft doesn't document what they do."
						>
							<TagGroup
								onDismiss={(_, data) => toggleHint(String(data.value), false)}
								aria-label="Other query hints"
							>
								{otherHints.map((hint) => (
									<Tag
										key={hint}
										value={hint}
										dismissible
										dismissIcon={{ "aria-label": `Remove ${hint}` }}
										appearance="outline"
									>
										{hint}
									</Tag>
								))}
							</TagGroup>
						</InfoField>
					)}
				</>
			),
		},
		{
			key: "aggregateLimit",
			section: "Performance",
			label: "Aggregate row limit",
			terms: "aggregatelimit",
			advanced: true,
			set: options.aggregateLimit !== undefined,
			render: () => {
				const off = !isAggregate && options.aggregateLimit === undefined;
				return (
					<NumberField
						label="Aggregate row limit"
						value={options.aggregateLimit}
						min={1}
						max={50000}
						placeholder="50,000"
						disabled={off}
						hint={
							off
								? "Only for aggregate queries."
								: "Leave empty for the 50,000-row default."
						}
						validation={findingFor(findings, "aggregatelimit")}
						onChange={(value) => onUpdate({ aggregateLimit: value })}
						info={
							<Info
								text="Aggregates over at most this many records, below the 50,000-record default. When the limit is reached there's no error: the result covers at most limit + 1 arbitrary records."
								href={DOCS.aggregateLimit}
							/>
						}
					/>
				);
			},
		},
		{
			key: "noLock",
			section: "Performance",
			label: "No lock (legacy)",
			terms: "no-lock nolock",
			advanced: true,
			set: options.noLock === true,
			render: () => (
				<InfoCheckbox
					label="No lock (legacy)"
					checked={options.noLock === true}
					onChange={flag("noLock")}
					info={
						<Info
							text="Legacy setting, no longer necessary: Dataverse doesn't need it to avoid shared locks."
							href={DOCS.noLock}
						/>
					}
				/>
			),
		},
		{
			// Not in the fetch element reference: kept as written (#98)
			key: "utcOffset",
			section: "Time zone",
			label: "UTC offset (undocumented)",
			terms: "utc-offset",
			advanced: true,
			set: options.utcOffset !== undefined,
			render: () => (
				<NumberField
					label="UTC offset (undocumented)"
					value={options.utcOffset}
					min={-720}
					max={720}
					rangeSeverity="warning"
					placeholder="Not set"
					onChange={(value) => onUpdate({ utcOffset: value })}
					info={
						<Info
							text="Not in the fetch element reference; kept as written. Time zone offset in minutes for date and time filters, from −720 to 720. Clear it to remove it from the query."
							href={DOCS.fetch}
						/>
					}
				/>
			),
		},
	];

	const newlySet = all.filter((o) => o.set && !kept.has(o.key));
	if (newlySet.length > 0) setKept(new Set([...kept, ...newlySet.map((o) => o.key)]));
	const entries = all.map((o) => ({ ...o, kept: kept.has(o.key) }));
	const view = filterQueryOptions(entries, search, showAdvanced);
	const query = search.trim();

	// Say how many options a search shows once typing pauses, not on every key (#285)
	const announce = useAnnouncer();
	const announceRef = useRef(announce);
	announceRef.current = announce;
	const shownCount = view.shown.length;
	useEffect(() => {
		if (!query) return;
		const timer = setTimeout(
			() =>
				announceRef.current(
					shownCount > 0
						? `${shownCount} ${shownCount === 1 ? "option" : "options"} shown`
						: `No options match "${query}"`,
					{ batchId: "query-options-search" },
				),
			SEARCH_SETTLE_MS,
		);
		return () => clearTimeout(timer);
	}, [query, shownCount]);
	const noteId = useId();

	return (
		<div className={styles.container}>
			{/* Metadata that couldn't load, with Retry (#201) */}
			<MetadataLoadWarning entityName={node.entity.name} />
			<div className={own.tools}>
				<SearchBox
					ref={searchRef}
					className={own.search}
					placeholder="Find an option"
					aria-label="Find an option"
					value={search}
					onChange={(_, data) => setSearch(data.value)}
				/>
				<Switch
					label="Show advanced"
					checked={showAdvanced}
					onChange={(_, data) => onShowAdvancedChange(data.checked)}
				/>
			</div>
			{view.sections.length === 0 ? (
				<div className={own.empty}>
					<Text weight="semibold">No options match "{query}"</Text>
					<Text>Try another word. The search includes advanced options.</Text>
					<Button
						onClick={() => {
							setSearch("");
							searchRef.current?.focus();
						}}
					>
						Clear search
					</Button>
				</div>
			) : (
				view.sections.map((section) => (
					<section key={section} className={styles.section}>
						<SectionHeading>{section}</SectionHeading>
						{view.shown
							.filter((o) => o.section === section)
							.map((o) =>
								o.advanced && o.set && !showAdvanced ? (
									<div
										key={o.key}
										role="group"
										aria-label={o.label}
										aria-describedby={`${noteId}-${o.key}`}
										className={own.setGroup}
									>
										{o.render()}
										<Caption1
											id={`${noteId}-${o.key}`}
											className={styles.secondary}
										>
											Advanced option, shown because it's set.
										</Caption1>
									</div>
								) : (
									<Fragment key={o.key}>{o.render()}</Fragment>
								),
							)}
					</section>
				))
			)}
			{view.hiddenAdvanced > 0 && (
				<Caption1 className={styles.secondary}>
					{view.hiddenAdvanced === 1
						? "1 advanced option hidden. Turn on Show advanced to see it."
						: `${view.hiddenAdvanced} advanced options hidden. Turn on Show advanced to see them.`}
				</Caption1>
			)}

			<AggregateOffDialog
				plan={aggregateOffPlan}
				onConfirm={() => aggregateOffPlan && applyAggregateOff(aggregateOffPlan)}
				onTurnOffOnly={() => {
					onUpdate({ aggregate: undefined });
					setAggregateOffPlan(null);
				}}
				onCancel={() => setAggregateOffPlan(null)}
			/>
		</div>
	);
}
