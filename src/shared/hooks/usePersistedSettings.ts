/**
 * Hook for persisting DisplaySettings via window.toolboxAPI.settings.
 *
 * When running inside the PPTB host, settings are loaded from and saved to
 * toolboxAPI.settings (key: "displaySettings") so they survive across sessions.
 *
 * When running standalone/dev (no toolboxAPI), settings live only in memory.
 */

import { useState, useEffect, useCallback, useRef } from "react";
import {
	defaultDisplaySettings,
	normalizeGridDensity,
	normalizeTreeLabels,
	type DisplaySettings,
} from "../../features/fetchxml/model/displaySettings";
import { normalizeTreeIconStyle } from "../../features/fetchxml/model/treeIcons";
import { debugLog } from "../utils/debug";

/**
 * Namespaced key to avoid collisions with other PPTB-hosted tools that may
 * also write to toolboxAPI.settings. Format: "<tool-id>:<setting-name>".
 */
const SETTINGS_KEY = "fetchxml-studio:displaySettings";

/**
 * Merge persisted value with defaults so any newly added fields always get
 * their default value for users who have an older saved settings object.
 */
export function mergeWithDefaults(persisted: unknown): DisplaySettings {
	if (!persisted || typeof persisted !== "object") {
		return { ...defaultDisplaySettings };
	}
	const merged = {
		...defaultDisplaySettings,
		...(persisted as Partial<DisplaySettings>),
	};
	// The grid and tree sizes come from this value: never pass an unknown one to Fluent (#228)
	return {
		...merged,
		gridDensity: normalizeGridDensity(merged.gridDensity),
		treeLabels: normalizeTreeLabels(merged.treeLabels),
		treeIconStyle: normalizeTreeIconStyle(merged.treeIconStyle),
	};
}

export function usePersistedSettings(): [DisplaySettings, (settings: DisplaySettings) => void] {
	const [settings, setSettingsState] = useState<DisplaySettings>(defaultDisplaySettings);

	// Track whether the initial load from toolboxAPI has completed.
	// Prevents the save effect from writing back before we've read the value.
	const loadedRef = useRef(false);

	// Load settings from toolboxAPI on mount
	useEffect(() => {
		let mounted = true;

		async function loadSettings() {
			try {
				if (typeof window !== "undefined" && window.toolboxAPI?.settings?.get) {
					const persisted = await window.toolboxAPI.settings.get(SETTINGS_KEY);
					if (mounted) {
						const merged = mergeWithDefaults(persisted);
						setSettingsState(merged);
						debugLog("settings", "⚙️ Settings loaded from toolboxAPI:", merged);
					}
				} else {
					debugLog(
						"settings",
						"⚙️ toolboxAPI.settings not available — using in-memory defaults",
					);
				}
			} catch (err) {
				console.warn("⚙️ Failed to load settings from toolboxAPI:", err);
			} finally {
				if (mounted) {
					loadedRef.current = true;
				}
			}
		}

		loadSettings();

		return () => {
			mounted = false;
		};
	}, []);

	// Persist settings to toolboxAPI whenever they change (after initial load)
	const updateSettings = useCallback((newSettings: DisplaySettings) => {
		setSettingsState(newSettings);

		// Fire-and-forget save; only after the initial load has completed
		if (loadedRef.current) {
			if (typeof window !== "undefined" && window.toolboxAPI?.settings?.set) {
				window.toolboxAPI.settings
					.set(SETTINGS_KEY, newSettings)
					.then(() => {
						debugLog("settings", "⚙️ Settings saved to toolboxAPI:", newSettings);
					})
					.catch((err: unknown) => {
						console.warn("⚙️ Failed to save settings to toolboxAPI:", err);
					});
			}
		}
	}, []);

	return [settings, updateSettings];
}
