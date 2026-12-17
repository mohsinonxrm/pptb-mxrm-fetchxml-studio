/**
 * Settings Drawer
 * Contains display preferences for FetchXML Studio
 */

import { useCallback, useId } from "react";
import {
	DrawerBody,
	DrawerHeader,
	DrawerHeaderTitle,
	OverlayDrawer,
	Button,
	makeStyles,
	tokens,
	Text,
	Switch,
	Dropdown,
	Option,
	Radio,
	RadioGroup,
} from "@fluentui/react-components";
import { Dismiss24Regular, Settings20Regular } from "@fluentui/react-icons";
import type { DisplaySettings, ValueDisplayMode, TreeLabels } from "../../model/displaySettings";
import type { TreeIconStyle } from "../../model/treeIcons";

const useStyles = makeStyles({
	drawer: {
		width: "360px",
	},
	section: {
		marginBottom: tokens.spacingVerticalL,
	},
	sectionTitle: {
		margin: 0,
		fontSize: tokens.fontSizeBase400,
		fontWeight: tokens.fontWeightSemibold,
		marginBottom: tokens.spacingVerticalM,
		display: "flex",
		alignItems: "center",
		gap: tokens.spacingHorizontalS,
	},
	settingItem: {
		display: "flex",
		flexDirection: "column",
		gap: tokens.spacingVerticalXS,
		marginBottom: tokens.spacingVerticalM,
	},
	settingRow: {
		display: "flex",
		justifyContent: "space-between",
		alignItems: "center",
	},
	settingLabel: {
		fontWeight: tokens.fontWeightSemibold,
		display: "flex",
		alignItems: "center",
		gap: tokens.spacingHorizontalXS,
	},
	settingDescription: {
		fontSize: tokens.fontSizeBase200,
		color: tokens.colorNeutralForeground3,
	},
	dropdown: {
		minWidth: "160px",
	},
});

export interface SettingsDrawerProps {
	/** Whether the drawer is open */
	open: boolean;
	/** Current display settings */
	settings: DisplaySettings;
	/** Called when drawer should close */
	onClose: () => void;
	/** Called when settings change */
	onSettingsChange: (settings: DisplaySettings) => void;
}

export function SettingsDrawer({ open, settings, onClose, onSettingsChange }: SettingsDrawerProps) {
	const styles = useStyles();
	// The controls are named by their visible labels and described by the text under them (#390)
	const logicalNamesLabelId = useId();
	const logicalNamesHintId = useId();
	const valueModeLabelId = useId();
	const valueModeHintId = useId();
	const treeLabelsLabelId = useId();
	const treeLabelsHintId = useId();
	const treeIconsLabelId = useId();
	const treeIconsHintId = useId();

	const handleLogicalNamesChange = useCallback(
		(checked: boolean) => {
			onSettingsChange({ ...settings, useLogicalNames: checked });
		},
		[settings, onSettingsChange],
	);

	const handleValueDisplayModeChange = useCallback(
		(mode: ValueDisplayMode) => {
			onSettingsChange({ ...settings, valueDisplayMode: mode });
		},
		[settings, onSettingsChange],
	);

	const handleTreeLabelsChange = useCallback(
		(treeLabels: TreeLabels) => {
			onSettingsChange({ ...settings, treeLabels });
		},
		[settings, onSettingsChange],
	);

	const handleTreeIconStyleChange = useCallback(
		(treeIconStyle: TreeIconStyle) => {
			onSettingsChange({ ...settings, treeIconStyle });
		},
		[settings, onSettingsChange],
	);

	return (
		<OverlayDrawer
			open={open}
			onOpenChange={(_e, data) => !data.open && onClose()}
			position="end"
			size="small"
			className={styles.drawer}
		>
			<DrawerHeader>
				<DrawerHeaderTitle
					action={
						<Button
							appearance="subtle"
							aria-label="Close"
							icon={<Dismiss24Regular />}
							onClick={onClose}
						/>
					}
				>
					<Settings20Regular style={{ marginRight: tokens.spacingHorizontalS }} />
					Settings
				</DrawerHeaderTitle>
			</DrawerHeader>
			<DrawerBody>
				{/* Scope is set with the scope chip above the tree; Settings has no scope section (#281) */}
				{/* ── Display Section ──────────────────────────────────── */}
				<div className={styles.section}>
					<Text as="h3" className={styles.sectionTitle}>
						Display
					</Text>

					{/* Logical Names Toggle */}
					<div className={styles.settingItem}>
						<div className={styles.settingRow}>
							<div>
								<Text id={logicalNamesLabelId} className={styles.settingLabel}>
									Logical names in column headers
								</Text>
								<Text
									id={logicalNamesHintId}
									className={styles.settingDescription}
									block
								>
									Show attribute logical names in column headers instead of
									display names
								</Text>
							</div>
							<Switch
								aria-labelledby={logicalNamesLabelId}
								aria-describedby={logicalNamesHintId}
								checked={settings.useLogicalNames}
								onChange={(_e, data) => handleLogicalNamesChange(data.checked)}
							/>
						</div>
					</div>

					{/* Value Display Mode */}
					<div className={styles.settingItem}>
						<Text id={valueModeLabelId} className={styles.settingLabel}>
							Value display mode
						</Text>
						<Text id={valueModeHintId} className={styles.settingDescription} block>
							How to display cell values in the results grid
						</Text>
						<Dropdown
							aria-labelledby={valueModeLabelId}
							aria-describedby={valueModeHintId}
							className={styles.dropdown}
							value={
								settings.valueDisplayMode === "formatted"
									? "Formatted"
									: settings.valueDisplayMode === "raw"
										? "Raw"
										: "Both"
							}
							selectedOptions={[settings.valueDisplayMode]}
							onOptionSelect={(_e, data) =>
								handleValueDisplayModeChange(data.optionValue as ValueDisplayMode)
							}
						>
							<Option value="formatted">Formatted</Option>
							<Option value="raw">Raw</Option>
							<Option value="both">Both (2 columns per attribute)</Option>
						</Dropdown>
					</div>

					{/* Tree labels (#442) */}
					<div className={styles.settingItem}>
						<Text id={treeLabelsLabelId} className={styles.settingLabel}>
							Tree labels
						</Text>
						<Text id={treeLabelsHintId} className={styles.settingDescription} block>
							What each row in the query tree shows first
						</Text>
						<RadioGroup
							value={settings.treeLabels}
							onChange={(_e, data) =>
								handleTreeLabelsChange(data.value as TreeLabels)
							}
							aria-labelledby={treeLabelsLabelId}
							aria-describedby={treeLabelsHintId}
						>
							<Radio value="display" label="Display names: Status equals Active" />
							<Radio value="logical" label="Logical names: statecode eq = 0" />
						</RadioGroup>
					</div>

					{/* Tree icons (#230) */}
					<div className={styles.settingItem}>
						<Text id={treeIconsLabelId} className={styles.settingLabel}>
							Tree icons
						</Text>
						<Text id={treeIconsHintId} className={styles.settingDescription} block>
							Each node type has its own icon and color, by what it does: entities,
							attributes, criteria and sort
						</Text>
						<RadioGroup
							value={settings.treeIconStyle}
							onChange={(_e, data) =>
								handleTreeIconStyleChange(data.value as TreeIconStyle)
							}
							aria-labelledby={treeIconsLabelId}
							aria-describedby={treeIconsHintId}
						>
							<Radio value="tinted" label="Tinted icons" />
							<Radio value="color" label="Color icons (multicolor where available)" />
						</RadioGroup>
					</div>
				</div>
			</DrawerBody>
		</OverlayDrawer>
	);
}
