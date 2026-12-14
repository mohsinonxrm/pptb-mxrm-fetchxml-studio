/**
 * SaveViewDialog - Dialog for saving views to Dataverse
 * Handles validation, name/description input, and view type selection
 */

import { useState, useEffect, useCallback, useMemo } from "react";
import {
	publishedAfterClose,
	runViewSaveSteps,
	viewSaveSteps,
	type ViewSaveStep,
} from "../../model/viewSaveSteps";
import {
	Dialog,
	DialogSurface,
	DialogBody,
	DialogTitle,
	DialogContent,
	DialogActions,
	Button,
	Input,
	Textarea,
	Field,
	Radio,
	RadioGroup,
	MessageBar,
	MessageBarBody,
	Spinner,
	makeStyles,
	tokens,
	Divider,
	Text,
	Checkbox,
} from "@fluentui/react-components";
import { BarTitle } from "../../../../shared/components/BarTitle";
import {
	DismissRegular,
	InfoRegular,
	WarningRegular,
	ErrorCircleRegular,
	CheckmarkCircleRegular,
} from "@fluentui/react-icons";
import {
	validateFetchXmlExpression,
	validateSavedQuery,
	checkSavedQueryPrivileges,
	checkUserQueryPrivileges,
	clearOtherDefaultPublicViews,
	createSavedQuery,
	updateSavedQuery,
	type DefaultViewNotCleared,
	createUserQuery,
	updateUserQuery,
	publishEntityViews,
	addSolutionComponent,
	getUnmanagedSolutions,
	checkUserQueryWriteAccess,
	getSolutionLabel,
	getDefaultPublicView,
	isActiveDefaultView,
	whoAmI,
	COMPONENT_TYPE_SAVEDQUERY,
	type ValidatorIssue,
	type Solution,
} from "../../api/pptbClient";
import { formatDataverseError } from "../../api/dataverseErrors";
import { holdClose } from "../../api/host";
import { sameGuid } from "../../api/recordSearch";
import { SolutionPicker } from "./SolutionPicker";
import {
	canOverwriteView,
	canSetDefaultView,
	countQuickFindPlaceholders,
	getValidationStatus,
	isSharedView,
	defaultViewsNotClearedMessage,
} from "../../model/savedViews";
import { TargetScope } from "../../../../shared/components/TargetScope";
import { UndoNote } from "../../../../shared/components/UndoNote";
import { useNotify } from "../../../../shared/feedback/useNotify";
import { withReason } from "../../../../shared/components/WithReason";

const useStyles = makeStyles({
	surface: {
		maxWidth: "500px",
		width: "100%",
	},
	content: {
		display: "flex",
		flexDirection: "column",
		gap: "16px",
	},
	fieldGroup: {
		display: "flex",
		flexDirection: "column",
		gap: "12px",
	},
	validationSection: {
		display: "flex",
		flexDirection: "column",
		gap: "8px",
	},
	validationHeader: {
		display: "flex",
		alignItems: "center",
		gap: "8px",
	},
	validationList: {
		display: "flex",
		flexDirection: "column",
		gap: "6px",
		maxHeight: "150px",
		overflowY: "auto",
		paddingLeft: "4px",
	},
	validationItem: {
		display: "flex",
		alignItems: "flex-start",
		gap: "8px",
		fontSize: "13px",
	},
	severityIcon: {
		flexShrink: 0,
		marginTop: "2px",
	},
	severityLow: {
		color: tokens.colorPaletteBlueBackground2,
	},
	severityMedium: {
		color: tokens.colorPaletteYellowForeground1,
	},
	severityHigh: {
		color: tokens.colorPaletteRedForeground1,
	},
	severityCritical: {
		color: tokens.colorPaletteRedForeground1,
	},
	solutionInfo: {
		display: "flex",
		flexDirection: "column",
		gap: "4px",
		padding: "8px 12px",
		backgroundColor: tokens.colorNeutralBackground3,
		borderRadius: "4px",
		marginTop: "8px",
	},
	solutionLabel: {
		fontSize: "12px",
		color: tokens.colorNeutralForeground3,
	},
	solutionValue: {
		fontSize: "13px",
		fontWeight: 500,
	},
	overwriteWarning: {
		marginTop: "4px",
	},
	radioDescription: {
		fontSize: "12px",
		color: tokens.colorNeutralForeground3,
		marginLeft: "28px",
		marginTop: "-4px",
	},
	publishNote: {
		fontSize: "12px",
		color: tokens.colorNeutralForeground3,
		fontStyle: "italic",
	},
	accessCheck: {
		display: "flex",
		alignItems: "center",
		gap: "8px",
	},
	placeholderNote: {
		fontSize: "12px",
		color: tokens.colorNeutralForeground3,
	},
	code: {
		fontFamily: tokens.fontFamilyMonospace,
	},
});

export type SaveViewDialogMode = "save" | "saveAs";

/** The loaded view a Save overwrites */
export interface SaveViewDialogLoadedView {
	id: string;
	type: "system" | "personal";
	name: string;
	/** querytype of the view (0 = public view); ValidateSavedQuery checks the query for it (#93) */
	queryType?: number;
	/** System views: false when the view isn't customizable, so it can't be overwritten (#93) */
	isCustomizable?: boolean;
	/** The view's description, pre-filled on overwrite (#142) */
	description?: string;
	/** System views: the default view (isdefault, #142) */
	isDefault?: boolean;
	/** System views: managed (ismanaged) and its solution, for the managed view warning (#142) */
	isManaged?: boolean;
	solutionId?: string;
	/** Personal views: the owner, for views shared with the user (#142) */
	ownerId?: string;
	ownerName?: string;
}

/** What a save wrote besides the name, so the loaded view stays in step (#142) */
export interface SavedViewDetails {
	description?: string;
	isDefault?: boolean;
	/** System views: whether the view was published, so apps show it; undefined for personal views (#277) */
	published?: boolean;
	/** A new personal view: its owner, the user who saved it, so Save knows it's theirs (#278) */
	ownerId?: string;
}

/** A message ending with a full stop, so the next sentence reads on (#180) */
const asSentence = (text: string): string =>
	/[.!?]$/.test(text.trim()) ? text.trim() : `${text.trim()}.`;

interface SaveViewDialogProps {
	/** Whether the dialog is open */
	open: boolean;
	/** Close callback */
	onClose: () => void;
	/** Save complete callback */
	onSaveComplete: (
		viewId: string,
		viewType: "system" | "personal",
		viewName: string,
		details: SavedViewDetails,
	) => void;
	/** Dialog mode: save (overwrite) or saveAs (new) */
	mode: SaveViewDialogMode;
	/** Whether to publish after save (system views only) */
	shouldPublish: boolean;
	/** FetchXML to save */
	fetchXml: string;
	/** LayoutXML configuration */
	layoutXml: string;
	/** Entity logical name */
	entityLogicalName: string;
	/** Entity display name, for the default view hint (#142) */
	entityDisplayName?: string;
	/** Entity object type code */
	objectTypeCode: number;
	/** Primary ID attribute */
	primaryIdAttribute: string;
	/** Currently loaded view (for Save mode) */
	loadedView: SaveViewDialogLoadedView | null;
}

interface ValidationState {
	/** "unavailable": the ValidateFetchXmlExpression call itself failed (errorMessage says so) */
	status: "idle" | "validating" | "valid" | "warning" | "error" | "unavailable";
	messages: ValidatorIssue[];
	errorMessage?: string;
}

/** The fields the user edits, compared with how the dialog opened (#264) */
const formSnapshot = (form: {
	name: string;
	description: string;
	viewType: string;
	makeDefault: boolean;
}) => JSON.stringify([form.name, form.description, form.viewType, form.makeDefault]);

/** While saving, every button waits (#279) */
const SAVING_REASON = "Wait for the save to finish";
/** While the view privileges are checked: neither "allowed" nor "no permission" yet (#279 review) */
const CHECKING_PERMISSIONS = "Checking your permissions…";

export function SaveViewDialog({
	open,
	onClose,
	onSaveComplete,
	mode,
	shouldPublish,
	fetchXml,
	layoutXml,
	entityLogicalName,
	entityDisplayName,
	objectTypeCode: _objectTypeCode, // Reserved for future use
	primaryIdAttribute: _primaryIdAttribute, // Reserved for future use
	loadedView,
}: SaveViewDialogProps) {
	const styles = useStyles();
	const { notify } = useNotify();

	// Form state
	const [name, setName] = useState("");
	const [description, setDescription] = useState("");
	const [viewType, setViewType] = useState<"system" | "personal">("personal");

	// Solution state (for system views)
	const [selectedSolution, setSelectedSolution] = useState<Solution | null>(null);
	const [unmanagedSolutions, setUnmanagedSolutions] = useState<Solution[]>([]);
	const [solutionsLoading, setSolutionsLoading] = useState(false);

	// Privileges state - systemView privileges from checkSavedQueryPrivileges
	const [systemPrivileges, setSystemPrivileges] = useState<{
		canWrite: boolean;
		canPublish: boolean;
		failed?: boolean;
	} | null>(null);
	// Personal view privileges from checkUserQueryPrivileges
	const [personalPrivileges, setPersonalPrivileges] = useState<{
		canWrite: boolean;
		failed?: boolean;
	} | null>(null);
	// A check that couldn't be completed doesn't block: Dataverse decides when the view is saved
	// (#278, owner rule: block only known-invalid)
	const canWriteSystem =
		!!systemPrivileges && (systemPrivileges.canWrite || !!systemPrivileges.failed);
	const canWritePersonal =
		!!personalPrivileges && (personalPrivileges.canWrite || !!personalPrivileges.failed);

	// Validation state
	const [validation, setValidation] = useState<ValidationState>({
		status: "idle",
		messages: [],
	});

	// Save state
	const [isSaving, setIsSaving] = useState(false);
	const [saveError, setSaveError] = useState<string | null>(null);

	// The view was created or updated but a later step failed (#180): the view exists, so the form
	// locks and the primary button retries only the remaining steps; closing loads the view.
	const [partialSave, setPartialSave] = useState<{
		viewId: string;
		viewType: "system" | "personal";
		name: string;
		details: SavedViewDetails;
		solution: Solution | null;
		remaining: ViewSaveStep[];
		error: string;
	} | null>(null);
	const formLocked = isSaving || partialSave !== null;

	// "Save a copy…" from a view that can't be overwritten switches to Save as (#142)
	const [savingCopy, setSavingCopy] = useState(false);
	// The connected user, to tell a personal view shared with them from their own (#142)
	const [currentUserId, setCurrentUserId] = useState<string | undefined>(undefined);
	// RetrievePrincipalAccess on a personal view the user may not own (#142): "unknown" when it
	// couldn't be determined, which allows the save (Dataverse decides)
	const [writeAccess, setWriteAccess] = useState<"checking" | "allowed" | "denied" | "unknown">(
		"unknown",
	);
	// Managed system view: its solution, named in the warning (#142)
	const [managedSolution, setManagedSolution] = useState<{
		friendlyName: string;
		uniqueName: string;
	} | null>(null);
	// Set as default view (#142)
	const [makeDefault, setMakeDefault] = useState(false);
	// The fields as the dialog opened, to tell edits apart (#264)
	const [initialForm, setInitialForm] = useState<string | null>(null);
	// The entity's default public view as read when the dialog opened: null when there's none,
	// undefined until it's read or when it can't be (#409)
	const [currentDefaultView, setCurrentDefaultView] = useState<
		{ id: string; name: string } | null | undefined
	>(undefined);
	// Whether the view being overwritten is an active default, read from its own record when the
	// dialog opened (the same read Save makes); undefined until then or when it can't be read. The
	// entity-wide read above can name another default when two were left by older versions (#409 review).
	const [loadedIsDefaultNow, setLoadedIsDefaultNow] = useState<boolean | undefined>(undefined);

	// Check if this is a "Save" to existing view
	const isOverwriteRequest = mode === "save" && loadedView !== null;
	const isOverwriteMode = isOverwriteRequest && !savingCopy;
	// A system view whose iscustomizable managed property is false can't be updated (#93)
	const isNotCustomizable =
		isOverwriteMode && loadedView !== null && !canOverwriteView(loadedView);
	// A personal view shared with the user without write access (#142)
	const isReadOnlyShare = isOverwriteMode && writeAccess === "denied";
	const isOverwriteBlocked = isNotCustomizable || isReadOnlyShare;
	const isCheckingAccess = isOverwriteMode && writeAccess === "checking";
	const isShared =
		isOverwriteMode && loadedView !== null && isSharedView(loadedView, currentUserId);
	const isManagedOverwrite =
		isOverwriteMode && loadedView?.type === "system" && loadedView.isManaged === true;
	// Public system views only: the loaded one on overwrite, a new system view on Save as (#142)
	const showDefaultOption =
		!isOverwriteBlocked &&
		(isOverwriteMode && loadedView ? canSetDefaultView(loadedView) : viewType === "system");
	// Whether the view being overwritten is the default: from the reads made when the dialog opened,
	// since the loaded view's own value can be out of date (#409). Its own record first, then the
	// entity's default; until they return, or if they can't, the loaded value. Save checks again
	// just before it writes.
	const isAlreadyDefault =
		isOverwriteMode &&
		loadedView !== null &&
		(loadedIsDefaultNow ??
			(currentDefaultView === undefined
				? loadedView.isDefault === true
				: sameGuid(currentDefaultView?.id, loadedView.id)));
	// The view this save writes over: the loaded view only when overwriting it. Save as (or a copy)
	// makes a new view, so a default that is the loaded view is still replaced, and the hint says so
	// (#371).
	const overwrittenViewId = isOverwriteMode ? loadedView?.id : undefined;
	const hasQuickFindPlaceholders = useMemo(
		() => countQuickFindPlaceholders(fetchXml) > 0,
		[fetchXml],
	);

	// Initialize form when dialog opens
	useEffect(() => {
		if (open) {
			const initial =
				isOverwriteRequest && loadedView
					? // Overwrite keeps the view's description unless it's edited (#142)
						{
							name: loadedView.name,
							description: loadedView.description ?? "",
							viewType: loadedView.type,
							// The box shows a view that already is the default as ticked; this is only the
							// user's request to make it the default, so a stale value can't send it (#409)
							makeDefault: false,
						}
					: {
							name: "",
							description: "",
							viewType: "personal" as const,
							makeDefault: false,
						};
			setName(initial.name);
			setViewType(initial.viewType);
			setDescription(initial.description);
			setMakeDefault(initial.makeDefault);
			setInitialForm(formSnapshot(initial));
			setSavingCopy(false);
			setSaveError(null);
			setPartialSave(null);
			setValidation({ status: "idle", messages: [] });
		} else {
			setInitialForm(null);
		}
	}, [open, isOverwriteRequest, loadedView]);

	// With edits in the form, PPTB warns before the tool closes (#264); the host shows its own prompt
	const hasEdits =
		open &&
		initialForm !== null &&
		formSnapshot({ name, description, viewType, makeDefault }) !== initialForm;
	useEffect(() => (hasEdits ? holdClose() : undefined), [hasEdits]);

	// Who owns the view, and whether the user can write it (#142). Their own views skip the check.
	useEffect(() => {
		if (!open || !isOverwriteRequest || loadedView?.type !== "personal") {
			setWriteAccess("unknown");
			return;
		}
		let active = true;
		setWriteAccess("checking");
		void (async () => {
			const user = await whoAmI();
			if (!active) return;
			setCurrentUserId(user?.UserId);
			const ownView =
				!!user && !!loadedView.ownerId && !isSharedView(loadedView, user.UserId);
			const canWrite = ownView ? true : await checkUserQueryWriteAccess(loadedView.id);
			if (!active) return;
			setWriteAccess(canWrite === undefined ? "unknown" : canWrite ? "allowed" : "denied");
		})();
		return () => {
			active = false;
		};
	}, [open, isOverwriteRequest, loadedView]);

	// The managed view's solution (#142)
	useEffect(() => {
		setManagedSolution(null);
		if (!open || !isManagedOverwrite || !loadedView?.solutionId) return;
		let active = true;
		void getSolutionLabel(loadedView.solutionId).then((label) => {
			if (active) setManagedSolution(label);
		});
		return () => {
			active = false;
		};
	}, [open, isManagedOverwrite, loadedView]);

	// The current default public view, named in the hint (#142). Forgotten each time, so another
	// entity's default never shows while this one's is read (#409).
	useEffect(() => {
		setCurrentDefaultView(undefined);
		setLoadedIsDefaultNow(undefined);
		if (!open || !showDefaultOption || !entityLogicalName) return;
		let active = true;
		void getDefaultPublicView(entityLogicalName).then((view) => {
			if (active) setCurrentDefaultView(view);
		});
		if (overwrittenViewId) {
			void isActiveDefaultView(overwrittenViewId).then((isDefault) => {
				if (active) setLoadedIsDefaultNow(isDefault);
			});
		}
		return () => {
			active = false;
		};
	}, [open, showDefaultOption, entityLogicalName, overwrittenViewId]);

	// A tick made before the reads returned can't be taken back once the view turns out to be the
	// default (the box locks): drop it, so the dialog doesn't count it as an unsaved edit (#409 review)
	useEffect(() => {
		if (isAlreadyDefault) setMakeDefault(false);
	}, [isAlreadyDefault]);

	// Check privileges when dialog opens
	useEffect(() => {
		if (open) {
			// Check both system and personal view privileges
			checkSavedQueryPrivileges().then(setSystemPrivileges);
			checkUserQueryPrivileges().then(setPersonalPrivileges);
		}
	}, [open]);

	// Load unmanaged solutions when system view is selected
	useEffect(() => {
		if (!open || viewType !== "system") {
			return;
		}

		async function loadSolutionInfo() {
			setSolutionsLoading(true);
			try {
				// Always load unmanaged solutions for the picker
				const solutions = await getUnmanagedSolutions();
				setUnmanagedSolutions(solutions);
			} catch (error) {
				console.error("Failed to load solution info:", error);
				setUnmanagedSolutions([]);
			} finally {
				setSolutionsLoading(false);
			}
		}

		loadSolutionInfo();
	}, [open, viewType]);

	// Auto-validate when dialog opens
	useEffect(() => {
		if (!open || !fetchXml) {
			return;
		}

		async function runValidation() {
			setValidation({ status: "validating", messages: [] });

			try {
				const result = await validateFetchXmlExpression(fetchXml);
				const messages = result.ValidationResults?.Messages || [];
				// Performance advice: high / critical show as errors but never block saving (#93)
				setValidation({ status: getValidationStatus(messages), messages });
			} catch (error) {
				// Validation API call failed - this doesn't mean the FetchXML is invalid
				// Just skip validation and allow the user to proceed
				console.warn("FetchXML validation unavailable:", error);
				setValidation({
					status: "unavailable",
					messages: [],
					errorMessage: "Validation unavailable - FetchXML will be validated when saved",
				});
			}
		}

		runValidation();
	}, [open, fetchXml]);

	// Get severity icon
	const getSeverityIcon = useCallback(
		(severity: number) => {
			switch (severity) {
				case 0:
					return (
						<InfoRegular className={`${styles.severityIcon} ${styles.severityLow}`} />
					);
				case 1:
					return (
						<WarningRegular
							className={`${styles.severityIcon} ${styles.severityMedium}`}
						/>
					);
				case 2:
				case 3:
					return (
						<ErrorCircleRegular
							className={`${styles.severityIcon} ${styles.severityHigh}`}
						/>
					);
				default:
					return (
						<InfoRegular className={`${styles.severityIcon} ${styles.severityLow}`} />
					);
			}
		},
		[styles],
	);

	/** Why Save can't be pressed (#279), in the order the dialog shows what's missing */
	const saveReason = isSaving
		? SAVING_REASON
		: !name.trim()
			? "Enter a name"
			: isCheckingAccess
				? "Checking your access to the view…"
				: isOverwriteBlocked
					? "This view can't be overwritten. Save a copy instead"
					: (viewType === "system" ? systemPrivileges : personalPrivileges) === null
						? CHECKING_PERMISSIONS
						: viewType === "system" && !canWriteSystem
							? "You don't have permission to save system views"
							: viewType !== "system" && !canWritePersonal
								? "You don't have permission to save personal views"
								: undefined;

	const canSave = !saveReason;

	// One follow-up step for a saved system view (#180)
	const runViewSaveStep = useCallback(
		async (step: ViewSaveStep, viewId: string, solution: Solution | null) => {
			if (step === "solution") {
				if (solution)
					await addSolutionComponent(
						viewId,
						COMPONENT_TYPE_SAVEDQUERY,
						solution.uniquename,
						false,
					);
			} else {
				// Publishes the view's entity: the documented PublishXml form (#93 h)
				await publishEntityViews(entityLogicalName);
			}
		},
		[entityLogicalName],
	);

	// Retry only the steps left after a partial save (#180)
	const handleRetry = useCallback(async () => {
		if (!partialSave || isSaving) return;
		setIsSaving(true);
		const releaseClose = holdClose();
		try {
			const failed = await runViewSaveSteps(partialSave.remaining, (step) =>
				runViewSaveStep(step, partialSave.viewId, partialSave.solution),
			);
			if (failed) {
				setPartialSave({
					...partialSave,
					remaining: failed.remaining,
					error: formatDataverseError(failed.error, "The step failed"),
				});
				return;
			}
			setPartialSave(null);
			onSaveComplete(
				partialSave.viewId,
				partialSave.viewType,
				partialSave.name,
				partialSave.details,
			);
		} finally {
			releaseClose();
			setIsSaving(false);
		}
	}, [partialSave, isSaving, runViewSaveStep, onSaveComplete]);

	// Esc, the X and Cancel / Close: ignored while saving (#180). After a partial save the view
	// exists, so closing loads it and the next Save overwrites it instead of creating another.
	const handleClose = useCallback(() => {
		if (isSaving) return;
		if (partialSave) {
			setPartialSave(null);
			// Closed before the remaining steps ran: not published if publishing was one of them
			onSaveComplete(partialSave.viewId, partialSave.viewType, partialSave.name, {
				...partialSave.details,
				published: publishedAfterClose(
					partialSave.details.published,
					partialSave.remaining,
				),
			});
			return;
		}
		onClose();
	}, [isSaving, partialSave, onSaveComplete, onClose]);

	// Handle save
	const handleSave = useCallback(async () => {
		if (!canSave) return;

		setIsSaving(true);
		setSaveError(null);
		// The host warns before the tab closes while the view is saved and published (#70)
		const releaseClose = holdClose();

		try {
			let viewId: string;
			// Run after the view exists: add a new system view to the solution, then publish (#180)
			let steps: ViewSaveStep[] = [];
			// Overwrite writes the description as shown, so clearing it clears the view's (#142)
			const savedDescription = description.trim();
			// Set as default view: sent only to make a view the default. Only one active public view can
			// be the default, but Dataverse doesn't clear the previous one, so it's cleared below (#307).
			// https://learn.microsoft.com/power-apps/developer/model-driven-apps/customize-entity-views#set-a-public-view-as-the-default-view
			// Overwriting a public view: is it the default now? Read again just before writing, so a
			// default changed elsewhere since the dialog opened isn't cleared (#409, owner decision).
			// If it can't be read, what the dialog showed.
			let isDefaultNow = isAlreadyDefault;
			if (viewType === "system" && isOverwriteMode && loadedView && showDefaultOption) {
				isDefaultNow = (await isActiveDefaultView(loadedView.id)) ?? isAlreadyDefault;
			}
			const setAsDefault = showDefaultOption && makeDefault && !isDefaultNow;
			let defaultsNotCleared: DefaultViewNotCleared[] = [];

			if (viewType === "personal") {
				// Personal view
				if (isOverwriteMode && loadedView) {
					await updateUserQuery(loadedView.id, {
						name: name.trim(),
						fetchxml: fetchXml,
						layoutxml: layoutXml,
						description: savedDescription || null,
					});
					viewId = loadedView.id;
				} else {
					viewId = await createUserQuery({
						name: name.trim(),
						fetchxml: fetchXml,
						layoutxml: layoutXml,
						returnedtypecode: entityLogicalName,
						description: savedDescription || undefined,
						querytype: 0,
					});
				}
			} else {
				// System view: Dataverse validates the query for the view's query type first, and its
				// error is shown as the save error (#93). Overwrites keep the view's querytype.
				// https://learn.microsoft.com/power-apps/developer/data-platform/webapi/reference/validatesavedquery
				const queryType = isOverwriteMode && loadedView ? (loadedView.queryType ?? 0) : 0;
				await validateSavedQuery(fetchXml, queryType);

				const isNewView = !(isOverwriteMode && loadedView);
				// Right after the save, before any later step can fail: the entity's other default public
				// views are cleared (#307). Also when the view already was the default, which repairs two
				// defaults left by earlier versions. A view that stays a default is reported, not a failed save.
				const clearOtherDefaults = async (savedViewId: string) => {
					if (!setAsDefault && !(isDefaultNow && showDefaultOption)) return;
					try {
						defaultsNotCleared = await clearOtherDefaultPublicViews(
							entityLogicalName,
							savedViewId,
						);
					} catch (error) {
						defaultsNotCleared = [
							{
								id: "",
								name: "",
								error: formatDataverseError(
									error,
									"Couldn't check the other default views",
								),
							},
						];
					}
				};

				if (isOverwriteMode && loadedView) {
					await updateSavedQuery(loadedView.id, {
						name: name.trim(),
						fetchxml: fetchXml,
						layoutxml: layoutXml,
						description: savedDescription || null,
						...(setAsDefault ? { isdefault: true } : {}),
					});
					viewId = loadedView.id;
					await clearOtherDefaults(viewId);
				} else {
					viewId = await createSavedQuery({
						name: name.trim(),
						fetchxml: fetchXml,
						layoutxml: layoutXml,
						returnedtypecode: entityLogicalName,
						description: savedDescription || undefined,
						querytype: 0,
						isdefault: setAsDefault,
					});
					await clearOtherDefaults(viewId);
				}
				steps = viewSaveSteps({
					addToSolution: isNewView && selectedSolution !== null,
					publish: shouldPublish,
				});
			}

			const details: SavedViewDetails = {
				description: savedDescription || undefined,
				isDefault: viewType === "system" ? setAsDefault || isDefaultNow : undefined,
				published: viewType === "system" ? shouldPublish : undefined,
				ownerId:
					viewType === "personal" && !(isOverwriteMode && loadedView)
						? (await whoAmI().catch(() => null))?.UserId
						: undefined,
			};
			// Reported once the view is saved, whether or not the later steps finish (#307). A sticky
			// warning toast: the dialog closes on success, and the user needs to act on it (#277).
			if (defaultsNotCleared.length > 0) {
				notify.warning({
					title: "Another view is still a default view",
					body: defaultViewsNotClearedMessage(name.trim(), defaultsNotCleared),
					timeout: "sticky",
				});
			}
			const failed = await runViewSaveSteps(steps, (step) =>
				runViewSaveStep(step, viewId, selectedSolution),
			);
			if (failed) {
				setPartialSave({
					viewId,
					viewType,
					name: name.trim(),
					details,
					solution: selectedSolution,
					remaining: failed.remaining,
					error: formatDataverseError(failed.error, "The step failed"),
				});
				return;
			}
			onSaveComplete(viewId, viewType, name.trim(), details);
		} catch (error) {
			console.error("Failed to save view:", error);
			setSaveError(formatDataverseError(error, "Failed to save view")); // (#96)
		} finally {
			releaseClose();
			setIsSaving(false);
		}
	}, [
		canSave,
		viewType,
		isOverwriteMode,
		loadedView,
		name,
		fetchXml,
		layoutXml,
		description,
		entityLogicalName,
		selectedSolution,
		shouldPublish,
		onSaveComplete,
		runViewSaveStep,
		showDefaultOption,
		makeDefault,
		isAlreadyDefault,
		notify,
	]);

	// Save a copy of a view the user can't overwrite: Save as, named after it (#142)
	const handleSaveCopy = useCallback(() => {
		if (!loadedView) return;
		setSavingCopy(true);
		setName(`${loadedView.name} (copy)`);
		setViewType("personal");
		setMakeDefault(false);
		setSaveError(null);
	}, [loadedView]);

	// Dialog title
	const dialogTitle = useMemo(() => {
		if (isOverwriteMode) {
			return shouldPublish ? "Save and publish view" : "Save view";
		}
		return "Save as new view";
	}, [isOverwriteMode, shouldPublish]);

	// What the save writes, for the environment and scope block (#69)
	const scopeText = useMemo(() => {
		const publish = shouldPublish && viewType === "system" ? ", then published" : "";
		if (isOverwriteMode && loadedView)
			return `The ${loadedView.type} view "${loadedView.name}" (overwritten${publish})`;
		return `A new ${viewType} view${publish}`;
	}, [isOverwriteMode, loadedView, shouldPublish, viewType]);

	return (
		<Dialog open={open} onOpenChange={(_, data) => !data.open && handleClose()}>
			<DialogSurface className={styles.surface}>
				<DialogBody>
					<DialogTitle
						action={withReason(
							<Button
								appearance="subtle"
								aria-label="Close"
								icon={<DismissRegular />}
								onClick={handleClose}
								disabledFocusable={isSaving}
							/>,
							isSaving && SAVING_REASON,
						)}
					>
						{dialogTitle}
					</DialogTitle>
					<DialogContent className={styles.content}>
						{/* Environment and scope (#69) */}
						<TargetScope
							entityLogicalName={entityLogicalName}
							scope={{ kind: "text", text: scopeText }}
						/>
						{isOverwriteMode &&
							loadedView &&
							!isOverwriteBlocked &&
							!isCheckingAccess &&
							(isManagedOverwrite ? (
								// Removing the unmanaged layer brings the managed definition back:
								// https://learn.microsoft.com/power-apps/maker/data-platform/solution-layers#remove-an-unmanaged-layer
								<UndoNote undo="possible">
									To undo, remove the view's unmanaged layer in Power Apps
									(Solution layers): the managed definition comes back.
								</UndoNote>
							) : (
								<UndoNote undo="none">
									There's no undo: the view's current definition is replaced. To
									keep it, cancel and use Save as instead.
								</UndoNote>
							))}

						{/* Validation Section */}
						<div className={styles.validationSection}>
							<div className={styles.validationHeader}>
								{validation.status === "validating" && (
									<>
										<Spinner size="tiny" />
										<Text>Validating FetchXML…</Text>
									</>
								)}
								{validation.status === "valid" && (
									<>
										<CheckmarkCircleRegular
											style={{ color: tokens.colorPaletteGreenForeground1 }}
										/>
										{/* ValidateFetchXmlExpression only checks performance (#93) */}
										<Text>No performance issues found</Text>
									</>
								)}
								{(validation.status === "warning" ||
									validation.status === "error") && (
									<>
										{validation.status === "error" ? (
											<ErrorCircleRegular
												style={{ color: tokens.colorPaletteRedForeground1 }}
											/>
										) : (
											<WarningRegular
												style={{
													color: tokens.colorPaletteYellowForeground1,
												}}
											/>
										)}
										<Text>
											{validation.messages.length} validation{" "}
											{validation.messages.length === 1
												? "message"
												: "messages"}
										</Text>
									</>
								)}
								{validation.status === "unavailable" && (
									<>
										<InfoRegular
											style={{ color: tokens.colorNeutralForeground3 }}
										/>
										<Text>{validation.errorMessage}</Text>
									</>
								)}
							</div>

							{validation.messages.length > 0 && (
								<div className={styles.validationList}>
									{validation.messages.map((msg, idx) => (
										<div key={idx} className={styles.validationItem}>
											{getSeverityIcon(msg.Severity)}
											<span>{msg.LocalizedMessageText}</span>
										</div>
									))}
								</div>
							)}
						</div>

						<Divider />

						{/* RetrievePrincipalAccess on a personal view the user may not own (#142) */}
						{isCheckingAccess && loadedView && (
							<div className={styles.accessCheck}>
								<Spinner size="tiny" />
								<Text>Checking your access to "{loadedView.name}"…</Text>
							</div>
						)}

						{/* Form Fields */}
						{!isCheckingAccess && (
							<div className={styles.fieldGroup}>
								{/* Shared without write access: only a copy can be saved (#142) */}
								{isReadOnlyShare && loadedView && (
									<MessageBar intent="error" layout="multiline">
										<MessageBarBody>
											<BarTitle>Can't overwrite this view</BarTitle>
											{loadedView.ownerName
												? `${loadedView.ownerName} shared "${loadedView.name}" with you without write access. Save a copy instead.`
												: `"${loadedView.name}" was shared with you without write access. Save a copy instead.`}
										</MessageBarBody>
									</MessageBar>
								)}
								<Field label="Name" required>
									<Input
										value={name}
										onChange={(_, data) => setName(data.value)}
										placeholder="Enter view name"
										disabled={formLocked || isOverwriteBlocked}
									/>
								</Field>
								<Field
									label="Description"
									hint={
										isOverwriteMode && loadedView?.description
											? "Loaded from the view."
											: undefined
									}
								>
									<Textarea
										value={description}
										onChange={(_, data) => setDescription(data.value)}
										placeholder="Optional description"
										disabled={formLocked || isOverwriteBlocked}
										rows={2}
									/>
								</Field>
								{/* View Type Selection - only for Save As */}
								{!isOverwriteMode && (
									<Field label="View type">
										<RadioGroup
											value={viewType}
											onChange={(_, data) =>
												setViewType(data.value as "system" | "personal")
											}
											disabled={formLocked}
										>
											<Radio
												value="personal"
												label="Personal view"
												disabled={!canWritePersonal}
											/>
											<div className={styles.radioDescription}>
												{personalPrivileges?.failed
													? "Only visible to you. FetchXML Studio couldn't check your privileges: Dataverse decides when you save."
													: canWritePersonal
														? "Only visible to you"
														: personalPrivileges === null
															? CHECKING_PERMISSIONS
															: "You don't have permission to create personal views"}
											</div>
											<Radio
												value="system"
												label="System view"
												disabled={!canWriteSystem}
											/>
											<div className={styles.radioDescription}>
												{systemPrivileges?.failed
													? "Visible to all users with access to this entity. FetchXML Studio couldn't check your privileges: Dataverse decides when you save."
													: canWriteSystem
														? "Visible to all users with access to this entity"
														: systemPrivileges === null
															? CHECKING_PERMISSIONS
															: "You don't have permission to create system views"}
											</div>
										</RadioGroup>
									</Field>
								)}
								{/* Solution Picker for System Views */}
								{viewType === "system" && !isOverwriteMode && (
									<>
										{solutionsLoading ? (
											<div className={styles.solutionInfo}>
												<Spinner size="tiny" label="Loading solutions…" />
											</div>
										) : (
											<SolutionPicker
												solutions={unmanagedSolutions}
												selectedSolution={selectedSolution}
												onSolutionChange={setSelectedSolution}
												disabled={formLocked}
											/>
										)}
									</>
								)}{" "}
								{/* Set as default view: public system views only (#142) */}
								{showDefaultOption && (
									<Field
										hint={
											isAlreadyDefault
												? "This is the default view. To change the default, set another public view as default."
												: currentDefaultView &&
													  !sameGuid(
															currentDefaultView.id,
															overwrittenViewId,
													  )
													? `Replaces "${currentDefaultView.name}" as the default public view for ${entityDisplayName || entityLogicalName}.`
													: undefined
										}
									>
										<Checkbox
											label="Set as default view"
											// Ticked for the view that is the default now; only the user's own tick makes a
											// view the default (#409)
											checked={makeDefault || isAlreadyDefault}
											disabled={formLocked || isAlreadyDefault}
											onChange={(_, data) =>
												setMakeDefault(data.checked === true)
											}
										/>
									</Field>
								)}
								{/* Not customizable: the view can only be saved as a copy (#93) */}
								{isNotCustomizable && loadedView && (
									<MessageBar intent="error" className={styles.overwriteWarning}>
										<MessageBarBody>
											<BarTitle>Can't overwrite this view</BarTitle>"
											{loadedView.name}" isn't customizable. Save a copy
											instead.
										</MessageBarBody>
									</MessageBar>
								)}
								{/* Managed system view: a warning, not a block (#142). Saving adds an unmanaged
							    layer, which sits on top of the managed layers and defines the view's behavior.
							    https://learn.microsoft.com/power-apps/maker/data-platform/solution-layers#remove-an-unmanaged-layer
							    https://learn.microsoft.com/power-platform/alm/solution-layers-alm */}
								{isManagedOverwrite && !isOverwriteBlocked && loadedView && (
									<MessageBar
										intent="warning"
										layout="multiline"
										className={styles.overwriteWarning}
									>
										<MessageBarBody>
											<BarTitle>Managed view</BarTitle>
											{managedSolution
												? `"${loadedView.name}" comes from the managed solution ${managedSolution.friendlyName} (${managedSolution.uniqueName}).`
												: `"${loadedView.name}" comes from a managed solution.`}{" "}
											Saving adds an unmanaged customization on top of it,
											which stays in effect until it's removed, even after the
											solution is updated.
										</MessageBarBody>
									</MessageBar>
								)}
								{/* A view someone else owns and shared with write access (#142) */}
								{isShared && !isOverwriteBlocked && loadedView && (
									<MessageBar
										intent="warning"
										layout="multiline"
										className={styles.overwriteWarning}
									>
										<MessageBarBody>
											<BarTitle>Overwrite warning</BarTitle>"{loadedView.name}
											" belongs to {loadedView.ownerName || "another user"}.
											Saving changes it for everyone it's shared with.
										</MessageBarBody>
									</MessageBar>
								)}
								{/* Overwrite Warning */}
								{isOverwriteMode &&
									!isOverwriteBlocked &&
									!isManagedOverwrite &&
									!isShared &&
									loadedView && (
										<MessageBar
											intent="warning"
											className={styles.overwriteWarning}
										>
											<MessageBarBody>
												<BarTitle>Overwrite warning</BarTitle>
												This will overwrite the existing view "
												{loadedView.name}".
											</MessageBarBody>
										</MessageBar>
									)}
								{/* Quick find placeholders are saved as written; the test value only runs (#142) */}
								{hasQuickFindPlaceholders && !isOverwriteBlocked && (
									<Text className={styles.placeholderNote}>
										<span className={styles.code}>{"{0}"}</span> placeholders
										are saved as written. The quick find test value is only used
										to run the query.
									</Text>
								)}
								{/* Publish Note */}
								{shouldPublish && viewType === "system" && (
									<Text className={styles.publishNote}>
										The view will be published after saving, making it
										immediately available to users.
									</Text>
								)}
							</div>
						)}

						{/* Save Error */}
						{saveError && (
							<MessageBar intent="error">
								<MessageBarBody>
									<BarTitle>Save failed</BarTitle>
									{saveError}
								</MessageBarBody>
							</MessageBar>
						)}

						{/* Saved, but a follow-up step failed (#180) */}
						{partialSave && (
							<MessageBar intent="warning" layout="multiline">
								<MessageBarBody>
									{partialSave.remaining[0] === "solution" ? (
										<>
											<BarTitle>
												Saved, but not added to the solution
											</BarTitle>
											{`The view "${partialSave.name}" was created, but adding it to "${
												partialSave.solution?.friendlyname ??
												partialSave.solution?.uniquename ??
												""
											}" failed: ${asSentence(partialSave.error)} Retry, or close: the view stays, outside the solution.`}
										</>
									) : (
										<>
											<BarTitle>Saved, but not published</BarTitle>
											{`The view was saved, but publishing ${entityDisplayName || entityLogicalName} failed: ${asSentence(
												partialSave.error,
											)} Users see the change once it's published.`}
										</>
									)}
								</MessageBarBody>
							</MessageBar>
						)}
					</DialogContent>
					<DialogActions>
						{/* A view that can't be overwritten can be saved as a copy (#142) */}
						{isOverwriteBlocked &&
							withReason(
								<Button
									appearance="secondary"
									onClick={handleSaveCopy}
									disabledFocusable={isSaving}
								>
									Save a copy…
								</Button>,
								isSaving && SAVING_REASON,
							)}
						{/* While saving the buttons stay focusable, so focus doesn't drop to the page (#279) */}
						{withReason(
							<Button
								appearance="secondary"
								onClick={handleClose}
								disabledFocusable={isSaving}
							>
								{partialSave ? "Close" : "Cancel"}
							</Button>,
							isSaving && SAVING_REASON,
						)}
						{withReason(
							<Button
								appearance="primary"
								onClick={partialSave ? handleRetry : handleSave}
								disabledFocusable={partialSave ? isSaving : !canSave}
								icon={isSaving ? <Spinner size="tiny" /> : undefined}
							>
								{isSaving
									? "Saving…"
									: partialSave
										? partialSave.remaining[0] === "solution"
											? "Retry adding to solution"
											: "Retry publishing"
										: shouldPublish && viewType === "system"
											? "Save and publish"
											: "Save"}
							</Button>,
							partialSave ? isSaving && SAVING_REASON : !canSave && saveReason,
						)}
					</DialogActions>
				</DialogBody>
			</DialogSurface>
		</Dialog>
	);
}
