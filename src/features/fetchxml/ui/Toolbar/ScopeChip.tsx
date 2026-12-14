/**
 * The scope chip (#227, variant A, shared with Dataverse Request Studio and Command Bar Studio):
 * one button in the builder pane's bar, above the tree (#281), that always shows the scope you're
 * working in. It opens a popover with the entity source, publishers, solutions and Advanced Find
 * only; changes apply right away. On first run without a scope, a teaching popover points at it.
 */
import { useEffect, useId, useMemo, useRef, useState, type FocusEvent } from "react";
import {
	Button,
	Caption1,
	Field,
	Popover,
	OverflowItem,
	PopoverSurface,
	Radio,
	RadioGroup,
	Switch,
	Tag,
	TagPicker,
	TagPickerControl,
	TagPickerGroup,
	TagPickerInput,
	TagPickerList,
	TagPickerOption,
	TagPickerOptionGroup,
	TeachingPopover,
	TeachingPopoverBody,
	TeachingPopoverFooter,
	TeachingPopoverHeader,
	TeachingPopoverSurface,
	TeachingPopoverTitle,
	Text,
	Tooltip,
	makeStyles,
	tokens,
	useOverflowVisibility,
} from "@fluentui/react-components";
import { ChevronDown16Regular, Filter20Regular, LockClosed16Regular } from "@fluentui/react-icons";
import type { EntityScopeMode } from "../../model/displaySettings";
import {
	scopeChipText,
	solutionDetail,
	solutionMatchesSearch,
	solutionTagLabel,
} from "../../model/scopeChip";
import type { Publisher, Solution } from "../../api/pptbClient";

const useStyles = makeStyles({
	// The full chip's OverflowItem: as wide as its label, up to 420 px; it truncates (with the
	// tooltip) down to 160 px, and below that Overflow swaps in the icon-only chip (#281)
	chipSlot: {
		display: "inline-flex",
		flex: "0 1 auto",
		minWidth: "160px",
		maxWidth: "420px",
	},
	chip: {
		minWidth: 0,
		maxWidth: "100%",
		justifyContent: "flex-start",
	},
	chipLabel: {
		flex: 1,
		minWidth: 0,
		overflow: "hidden",
		textOverflow: "ellipsis",
		whiteSpace: "nowrap",
		textAlign: "start",
	},
	chevron: {
		flexShrink: 0,
		marginLeft: tokens.spacingHorizontalXS,
	},
	tooltipDetail: {
		whiteSpace: "pre-line",
	},
	// The popover's title is its heading (#279)
	title: {
		margin: 0,
	},
	surface: {
		width: "380px",
		maxWidth: "calc(100vw - 32px)",
		display: "flex",
		flexDirection: "column",
		gap: tokens.spacingVerticalM,
	},
	muted: {
		color: tokens.colorNeutralForeground3,
	},
	locked: {
		display: "flex",
		alignItems: "center",
		gap: tokens.spacingHorizontalXS,
		color: tokens.colorNeutralForeground3,
	},
	empty: {
		padding: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM}`,
		color: tokens.colorNeutralForeground3,
	},
	footer: {
		display: "flex",
		alignItems: "center",
		justifyContent: "space-between",
		gap: tokens.spacingHorizontalM,
	},
});

/** The full chip's id in the builder pane bar's Overflow (#281) */
export const SCOPE_CHIP_OVERFLOW_ID = "scope";

export const SCOPE_TIP_TITLE = "Choose where entities come from";
export const SCOPE_TIP_BODY =
	"Pick a publisher and one or more solutions to list their entities, or switch to All entities to see everything.";

export interface ScopeChipProps {
	/** The effective entity source (the preference, clamped to the user's privileges) */
	mode: EntityScopeMode;
	onModeChange: (mode: EntityScopeMode) => void;
	/** Privileges: Publisher → solution needs prvReadPublisher + prvReadSolution; Solution only needs prvReadSolution */
	canUsePublisherSolution: boolean;
	canUseSolutionOnly: boolean;
	publishers: readonly Publisher[];
	selectedPublisherIds: readonly string[];
	publishersLoading: boolean;
	publishersError?: string | null;
	onPublishersChange: (ids: string[]) => void;
	/** The solutions to choose from in this mode (for the selected publishers in Publisher → solution) */
	solutions: readonly Solution[];
	selectedSolutionIds: readonly string[];
	solutionsLoading: boolean;
	solutionsError?: string | null;
	onSolutionsChange: (ids: string[]) => void;
	advancedFindOnly: boolean;
	onAdvancedFindOnlyChange: (value: boolean) => void;
	/** Show the first-run teaching popover (no scope yet, not dismissed in this environment) */
	showTip: boolean;
	onTipDismiss: () => void;
}

/**
 * The chip, inside the builder pane's bar (#281, BuilderPaneBar): the full chip is an OverflowItem;
 * when the bar is too narrow for it, an icon-only chip takes its place. Both open one popover,
 * anchored to whichever is shown, so its state (and the first-run tip) is the same for both.
 */
export function ScopeChip(props: ScopeChipProps) {
	const {
		mode,
		publishers,
		selectedPublisherIds,
		solutions,
		selectedSolutionIds,
		showTip,
		onTipDismiss,
	} = props;
	const styles = useStyles();
	const titleId = useId();
	const [open, setOpen] = useState(false);
	// Visible until Overflow has measured it: before the first measurement the item isn't in the
	// snapshot yet, and counting that as hidden showed both looks for a frame (#281 review)
	const { itemVisibility } = useOverflowVisibility();
	const fullVisible =
		!(SCOPE_CHIP_OVERFLOW_ID in itemVisibility) || itemVisibility[SCOPE_CHIP_OVERFLOW_ID];
	const [fullChip, setFullChip] = useState<HTMLElement | null>(null);
	const [iconChip, setIconChip] = useState<HTMLElement | null>(null);
	// The look that's shown: the popover, the tip and focus after closing go to it
	const anchor = fullVisible ? fullChip : iconChip;

	// When the bar narrows or widens under a focused chip, the look that had focus is hidden: focus
	// moves to the other look instead of the page (#281 review, as OverflowToolbar does for More)
	const chipHadFocus = useRef(false);
	useEffect(() => {
		if (!chipHadFocus.current || !anchor) return;
		const active = document.activeElement;
		if (active === anchor) return;
		if (!active || active === document.body || active === fullChip || active === iconChip)
			anchor.focus();
	}, [anchor, fullChip, iconChip]);
	const focusTracking = {
		onFocus: () => {
			chipHadFocus.current = true;
		},
		// Focus that moved somewhere else (not lost to a hidden look) stops the tracking
		onBlur: (e: FocusEvent) => {
			if (e.relatedTarget) chipHadFocus.current = false;
		},
	};

	const selectedPublishers = useMemo(
		() => publishers.filter((p) => selectedPublisherIds.includes(p.publisherid)),
		[publishers, selectedPublisherIds],
	);
	const selectedSolutions = useMemo(
		() => solutions.filter((s) => selectedSolutionIds.includes(s.solutionid)),
		[solutions, selectedSolutionIds],
	);
	const text = scopeChipText(mode, selectedPublishers, selectedSolutions);

	// The full scope as a tooltip, only when the label is cut off
	const labelRef = useRef<HTMLSpanElement>(null);
	const [truncated, setTruncated] = useState(false);
	const [tooltipVisible, setTooltipVisible] = useState(false);
	useEffect(() => {
		const label = labelRef.current;
		if (!label || typeof ResizeObserver === "undefined") return;
		const check = () => setTruncated(label.scrollWidth > label.clientWidth);
		check();
		const observer = new ResizeObserver(check);
		observer.observe(label);
		return () => observer.disconnect();
	}, [text.label]);

	// Back to the chip after Escape or Done (a popover without a trigger doesn't restore focus)
	const focusAnchor = () => requestAnimationFrame(() => anchor?.focus());
	// A popover attributes, as PopoverTrigger gave the chip before (#281)
	const popupProps = {
		"aria-haspopup": "dialog" as const,
		"aria-expanded": open,
		onClick: () => setOpen((o) => !o),
		...focusTracking,
	};

	return (
		<>
			<OverflowItem id={SCOPE_CHIP_OVERFLOW_ID} priority={100}>
				<span className={styles.chipSlot}>
					<Tooltip
						content={<span className={styles.tooltipDetail}>{text.detail}</span>}
						relationship="description"
						visible={truncated && tooltipVisible && !open}
						onVisibleChange={(_, d) => setTooltipVisible(d.visible)}
					>
						<Button
							ref={setFullChip}
							className={styles.chip}
							// Outline always: Run is the screen's one primary (owner decision 3 on #279)
							appearance="outline"
							size="small"
							icon={<Filter20Regular />}
							aria-label={text.ariaLabel}
							{...popupProps}
						>
							<span ref={labelRef} className={styles.chipLabel}>
								{text.label}
							</span>
							<ChevronDown16Regular className={styles.chevron} />
						</Button>
					</Tooltip>
				</span>
			</OverflowItem>
			{!fullVisible && (
				<Tooltip content={text.ariaLabel} relationship="label">
					<Button
						ref={setIconChip}
						appearance="outline"
						size="small"
						icon={<Filter20Regular />}
						{...popupProps}
					/>
				</Tooltip>
			)}

			<Popover
				open={open && !!anchor}
				onOpenChange={(event, d) => {
					// A click on the chip itself toggles it (its onClick), not this outside click
					if (
						!d.open &&
						anchor &&
						event?.target instanceof Node &&
						anchor.contains(event.target)
					)
						return;
					setOpen(d.open);
					if (!d.open && event?.type === "keydown") focusAnchor();
				}}
				positioning={{ target: anchor, position: "below", align: "start" }}
				trapFocus
				withArrow
			>
				<PopoverSurface className={styles.surface} aria-labelledby={titleId}>
					<Text
						as="h2"
						id={titleId}
						weight="semibold"
						size={400}
						className={styles.title}
					>
						Entity scope
					</Text>
					<ScopeEditor {...props} />
					<div className={styles.footer}>
						<Caption1 className={styles.muted}>Changes apply right away.</Caption1>
						<Button
							appearance="primary"
							onClick={() => {
								setOpen(false);
								focusAnchor();
							}}
						>
							Done
						</Button>
					</div>
				</PopoverSurface>
			</Popover>

			{anchor && (
				<TeachingPopover
					open={showTip && !open}
					onOpenChange={(_, d) => !d.open && onTipDismiss()}
					positioning={{ target: anchor, position: "below", align: "start" }}
				>
					<TeachingPopoverSurface style={{ maxWidth: 320 }}>
						<TeachingPopoverHeader>Tip</TeachingPopoverHeader>
						<TeachingPopoverBody>
							<TeachingPopoverTitle>{SCOPE_TIP_TITLE}</TeachingPopoverTitle>
							<div>{SCOPE_TIP_BODY}</div>
						</TeachingPopoverBody>
						<TeachingPopoverFooter
							primary={{
								children: "Choose scope",
								onClick: () => {
									onTipDismiss();
									setOpen(true);
								},
							}}
							secondary={{ children: "Got it", onClick: onTipDismiss }}
						/>
					</TeachingPopoverSurface>
				</TeachingPopover>
			)}
		</>
	);
}

/** The popover's body: entity source, publishers, solutions, Advanced Find only */
function ScopeEditor({
	mode,
	onModeChange,
	canUsePublisherSolution,
	canUseSolutionOnly,
	publishers,
	selectedPublisherIds,
	publishersLoading,
	publishersError,
	onPublishersChange,
	solutions,
	selectedSolutionIds,
	solutionsLoading,
	solutionsError,
	onSolutionsChange,
	advancedFindOnly,
	onAdvancedFindOnlyChange,
}: ScopeChipProps) {
	const styles = useStyles();
	const [publisherQuery, setPublisherQuery] = useState("");
	const [solutionQuery, setSolutionQuery] = useState("");

	const publisherOptions = useMemo(() => {
		const q = publisherQuery.trim().toLowerCase();
		return publishers.filter(
			(p) =>
				!selectedPublisherIds.includes(p.publisherid) &&
				(!q ||
					[p.friendlyname, p.uniquename, p.customizationprefix].some((v) =>
						(v ?? "").toLowerCase().includes(q),
					)),
		);
	}, [publishers, selectedPublisherIds, publisherQuery]);

	const { unmanaged, managed } = useMemo(() => {
		const open = solutions.filter(
			(s) =>
				!selectedSolutionIds.includes(s.solutionid) &&
				solutionMatchesSearch(s, solutionQuery),
		);
		return {
			unmanaged: open.filter((s) => !s.ismanaged),
			managed: open.filter((s) => s.ismanaged),
		};
	}, [solutions, selectedSolutionIds, solutionQuery]);

	const selectedPublishers = publishers.filter((p) =>
		selectedPublisherIds.includes(p.publisherid),
	);
	const selectedSolutions = solutions.filter((s) => selectedSolutionIds.includes(s.solutionid));
	const needsPublisher = mode === "publisher-solution" && selectedPublisherIds.length === 0;
	const modeHint =
		[
			!canUsePublisherSolution &&
				"Publisher → solution needs prvReadPublisher and prvReadSolution.",
			!canUseSolutionOnly && "Solution only needs prvReadSolution.",
		]
			.filter(Boolean)
			.join(" ") || undefined;
	const solutionOption = (s: Solution) => (
		<TagPickerOption
			key={s.solutionid}
			value={s.solutionid}
			text={s.friendlyname}
			secondaryContent={solutionDetail(s)}
		>
			{s.friendlyname}
		</TagPickerOption>
	);

	return (
		<>
			{/* A disabled radio can't be reached by keyboard: the Field's hint says why (#279) */}
			<Field label="Show entities from" hint={modeHint}>
				<RadioGroup
					value={mode}
					onChange={(_, d) => onModeChange(d.value as EntityScopeMode)}
				>
					<Radio
						value="publisher-solution"
						label="Publisher → solution (default)"
						disabled={!canUsePublisherSolution}
					/>
					<Radio
						value="solution-only"
						label="Solution only"
						disabled={!canUseSolutionOnly}
					/>
					<Radio value="all" label="All entities" />
				</RadioGroup>
			</Field>

			{mode !== "all" && (
				<Field
					label="Publishers"
					validationState={
						publishersError && mode === "publisher-solution" ? "error" : "none"
					}
					validationMessage={mode === "publisher-solution" ? publishersError : undefined}
				>
					<TagPicker
						selectedOptions={[...selectedPublisherIds]}
						onOptionSelect={(_, d) => {
							onPublishersChange(d.selectedOptions);
							setPublisherQuery("");
						}}
						disabled={mode !== "publisher-solution" || publishersLoading}
					>
						<TagPickerControl>
							<TagPickerGroup aria-label="Selected publishers">
								{mode === "publisher-solution" &&
									selectedPublishers.map((p) => (
										<Tag
											key={p.publisherid}
											value={p.publisherid}
											shape="rounded"
											size="small"
											dismissible
										>
											{p.friendlyname}
										</Tag>
									))}
							</TagPickerGroup>
							<TagPickerInput
								aria-label="Publishers"
								placeholder={
									!canUsePublisherSolution
										? "No access to publishers"
										: publishersLoading
											? "Loading…"
											: selectedPublisherIds.length
												? ""
												: "Search publishers…"
								}
								value={publisherQuery}
								onChange={(e) => setPublisherQuery(e.target.value)}
							/>
						</TagPickerControl>
						<TagPickerList>
							{publisherOptions.length === 0 ? (
								<div className={styles.empty}>
									{publisherQuery.trim()
										? `No publishers match "${publisherQuery.trim()}"`
										: "No publishers found"}
								</div>
							) : (
								publisherOptions.map((p) => (
									<TagPickerOption
										key={p.publisherid}
										value={p.publisherid}
										text={p.friendlyname}
										secondaryContent={
											p.customizationprefix
												? `Prefix ${p.customizationprefix}_`
												: p.uniquename
										}
									>
										{p.friendlyname}
									</TagPickerOption>
								))
							)}
						</TagPickerList>
					</TagPicker>
					{mode === "solution-only" && canUsePublisherSolution && (
						<Caption1 className={styles.locked}>
							<LockClosed16Regular /> Not used in Solution only mode
						</Caption1>
					)}
				</Field>
			)}

			{mode !== "all" && (
				<Field
					label="Solutions"
					validationState={solutionsError ? "error" : "none"}
					validationMessage={solutionsError}
				>
					<TagPicker
						selectedOptions={[...selectedSolutionIds]}
						onOptionSelect={(_, d) => {
							onSolutionsChange(d.selectedOptions);
							setSolutionQuery("");
						}}
						disabled={needsPublisher || solutionsLoading}
					>
						<TagPickerControl>
							<TagPickerGroup aria-label="Selected solutions">
								{selectedSolutions.map((s) => (
									<Tag
										key={s.solutionid}
										value={s.solutionid}
										shape="rounded"
										size="small"
										dismissible
										title={solutionDetail(s)}
									>
										{solutionTagLabel(s)}
									</Tag>
								))}
							</TagPickerGroup>
							<TagPickerInput
								aria-label="Solutions"
								placeholder={
									needsPublisher
										? "Select a publisher first"
										: solutionsLoading
											? "Loading…"
											: selectedSolutionIds.length
												? ""
												: "Search name, unique name or version…"
								}
								value={solutionQuery}
								onChange={(e) => setSolutionQuery(e.target.value)}
							/>
						</TagPickerControl>
						<TagPickerList>
							{unmanaged.length === 0 && managed.length === 0 ? (
								<div className={styles.empty}>
									{solutionQuery.trim()
										? `No solutions match "${solutionQuery.trim()}"`
										: "No solutions found"}
								</div>
							) : (
								<>
									{unmanaged.length > 0 && (
										<TagPickerOptionGroup label="Unmanaged">
											{unmanaged.map(solutionOption)}
										</TagPickerOptionGroup>
									)}
									{managed.length > 0 && (
										<TagPickerOptionGroup label="Managed">
											{managed.map(solutionOption)}
										</TagPickerOptionGroup>
									)}
								</>
							)}
						</TagPickerList>
					</TagPicker>
				</Field>
			)}

			<div>
				<Switch
					checked={advancedFindOnly}
					onChange={(_, d) => onAdvancedFindOnlyChange(d.checked)}
					label="Advanced Find only"
				/>
				<Caption1 className={styles.muted} block>
					{advancedFindOnly
						? "Entities, attributes and relationships are limited to the ones Advanced Find shows."
						: "All entities, attributes and relationships are shown. A few system entities can't be queried; Dataverse returns an error for those."}
				</Caption1>
			</div>
		</>
	);
}
