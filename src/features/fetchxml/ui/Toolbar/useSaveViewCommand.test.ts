/**
 * A save that waits for the synced tree before its dialog opens (#102), and how it ends (#373): it
 * opens once the new tree and its entity metadata arrive; a newer save replaces it; and if the tree
 * moves on to other FetchXML first, it's dropped and reported as a cancel, so nothing waits for it.
 */
import { act, createElement } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { cleanup, flush, installHost, removeHost, render } from "../../../../shared/testing/ui";
import { EditorSyncContext, type EditorSyncResult } from "../RightPane/editorSync";
import { parseFetchXml } from "../../model/fetchxmlParser";
import {
	NO_DETAILS_REASON,
	NO_QUERY_REASON,
	useSaveViewCommand,
	type SaveViewCommandOptions,
} from "./useSaveViewCommand";

const SYNCED = "<fetch><entity name='nosuchentity'><attribute name='name'/></entity></fetch>";
const OTHER = "<fetch><entity name='account'><attribute name='name'/></entity></fetch>";

let latest: ReturnType<typeof useSaveViewCommand>;
function Probe(props: SaveViewCommandOptions) {
	latest = useSaveViewCommand(props);
	return latest.dialog;
}

const base = (extra: Partial<SaveViewCommandOptions> = {}): SaveViewCommandOptions => ({
	fetchXml: OTHER,
	layoutXml: "",
	entityLogicalName: "account",
	objectTypeCode: 1,
	primaryIdAttribute: "accountid",
	targetView: null,
	...extra,
});

let syncResult: EditorSyncResult;
const show = (
	props: SaveViewCommandOptions,
	editor: { editorHasContent?: boolean; editorMatchesTree?: boolean } = {},
) =>
	render(
		createElement(
			EditorSyncContext.Provider,
			{ value: { sync: async () => syncResult, editorHasContent: true, ...editor } },
			createElement(Probe, props),
		),
	);
const dialogOpen = () => !!document.querySelector('[role="dialog"]');
const press = async () => {
	await act(async () => {
		latest.command.onClick?.();
	});
	await flush(5);
};

beforeEach(() => {
	installHost();
	vi.spyOn(console, "warn").mockImplementation(() => {});
	syncResult = {
		status: "synced",
		fetchXml: SYNCED,
		fetchQuery: parseFetchXml(SYNCED).fetchNode!,
	};
});

afterEach(() => {
	cleanup();
	removeHost();
	vi.restoreAllMocks();
});

describe("a save waiting for the synced tree (#373)", () => {
	it("says when a save starts, before anything else", async () => {
		const onSaveStart = vi.fn();
		syncResult = { status: "unchanged" };
		await show(base({ onSaveStart }));
		await press();
		expect(onSaveStart).toHaveBeenCalledOnce();
		expect(dialogOpen()).toBe(true);
	});

	it("opens once the tree and its entity's metadata have arrived", async () => {
		const onCancel = vi.fn();
		await show(base({ onCancel }));
		await press();
		// The tree has the synced FetchXML, its metadata hasn't come yet
		await show(
			base({
				onCancel,
				fetchXml: SYNCED,
				entityLogicalName: "nosuchentity",
				objectTypeCode: 0,
				primaryIdAttribute: "",
			}),
		);
		expect(dialogOpen()).toBe(false);
		await show(
			base({
				onCancel,
				fetchXml: SYNCED,
				entityLogicalName: "nosuchentity",
				objectTypeCode: 5,
				primaryIdAttribute: "nosuchentityid",
			}),
		);
		expect(dialogOpen()).toBe(true);
		expect(onCancel).not.toHaveBeenCalled();
	});

	it("is dropped, as a cancel, when the tree moves on before the metadata comes", async () => {
		const onCancel = vi.fn();
		await show(base({ onCancel }));
		await press();
		await show(
			base({
				onCancel,
				fetchXml: SYNCED,
				entityLogicalName: "nosuchentity",
				objectTypeCode: 0,
				primaryIdAttribute: "",
			}),
		);
		// Parse to tree with other FetchXML: the tree moved on
		await show(base({ onCancel, fetchXml: OTHER }));
		expect(onCancel).toHaveBeenCalledOnce();
		// The synced FetchXML coming back later, with its metadata, doesn't open a dialog nobody asked for
		await show(
			base({
				onCancel,
				fetchXml: SYNCED,
				entityLogicalName: "nosuchentity",
				objectTypeCode: 5,
				primaryIdAttribute: "nosuchentityid",
			}),
		);
		expect(dialogOpen()).toBe(false);
	});

	it("isn't dropped while the tree hasn't reached the synced FetchXML yet", async () => {
		const onCancel = vi.fn();
		await show(base({ onCancel }));
		await press();
		// Still the old tree for a render or two
		await show(base({ onCancel, fetchXml: OTHER }));
		expect(onCancel).not.toHaveBeenCalled();
		await show(
			base({
				onCancel,
				fetchXml: SYNCED,
				entityLogicalName: "nosuchentity",
				objectTypeCode: 5,
				primaryIdAttribute: "nosuchentityid",
			}),
		);
		expect(dialogOpen()).toBe(true);
	});

	it("gives way to a newer save, which waits for the entity's details too (#407)", async () => {
		const onSaveStart = vi.fn();
		await show(base({ onSaveStart }));
		await press();
		const waiting = base({
			onSaveStart,
			fetchXml: SYNCED,
			entityLogicalName: "nosuchentity",
			objectTypeCode: 0,
			primaryIdAttribute: "",
		});
		await show(waiting);
		// A later Save of the tree as it is: it waits as well, as the details still haven't come
		syncResult = { status: "unchanged" };
		await press();
		expect(onSaveStart).toHaveBeenCalledTimes(2);
		expect(dialogOpen()).toBe(false);
		// They arrive: the dialog opens, once
		const loaded = { ...waiting, objectTypeCode: 5, primaryIdAttribute: "nosuchentityid" };
		await show(loaded);
		expect(dialogOpen()).toBe(true);
		await act(async () => {
			document
				.querySelector<HTMLElement>('[role="dialog"]')
				?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		});
		await flush(5);
		expect(dialogOpen()).toBe(false);
		// The replaced save doesn't open it again
		await show({ ...loaded, layoutXml: "<grid />" });
		expect(dialogOpen()).toBe(false);
	});

	it("drops a waiting save when a newer one opens at once (#373)", async () => {
		// The editor's FetchXML went to the tree; the tree hasn't reached it yet
		await show(base());
		await press();
		expect(dialogOpen()).toBe(false);
		// Save again with the tree as it is, its details loaded: it opens at once
		syncResult = { status: "unchanged" };
		await press();
		expect(dialogOpen()).toBe(true);
		await act(async () => {
			document
				.querySelector<HTMLElement>('[role="dialog"]')
				?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		});
		await flush(5);
		expect(dialogOpen()).toBe(false);
		// The first save's FetchXML and details arrive later: it was replaced, so nothing opens
		await show(
			base({
				fetchXml: SYNCED,
				entityLogicalName: "nosuchentity",
				objectTypeCode: 5,
				primaryIdAttribute: "nosuchentityid",
			}),
		);
		expect(dialogOpen()).toBe(false);
	});

	it("never opens without the entity's details when the editor matches the tree (#407)", async () => {
		const onCancel = vi.fn();
		syncResult = { status: "unchanged" };
		await show(base({ onCancel, objectTypeCode: 0, primaryIdAttribute: "" }));
		await press();
		expect(dialogOpen()).toBe(false);
		// The tree moves on before they come: dropped, as a cancel
		await show(
			base({
				onCancel,
				fetchXml: SYNCED,
				entityLogicalName: "nosuchentity",
				objectTypeCode: 0,
				primaryIdAttribute: "",
			}),
		);
		expect(onCancel).toHaveBeenCalledOnce();
		expect(dialogOpen()).toBe(false);
	});
});

describe("Save while the entity's details are missing (#407)", () => {
	const noDetails = { objectTypeCode: 0, primaryIdAttribute: "", disabled: true };

	it("is disabled with the reason when the editor matches the tree", async () => {
		await show(base(noDetails), { editorMatchesTree: true });
		expect(latest.command.disabledReason).toBe(NO_DETAILS_REASON);
		expect(NO_DETAILS_REASON).toBe("The entity's details haven't loaded");
	});

	it("is disabled with the reason in tree mode too", async () => {
		await show(base(noDetails), { editorHasContent: false });
		expect(latest.command.disabledReason).toBe(NO_DETAILS_REASON);
	});

	it("stays available when the editor's FetchXML is other than the tree's: it loads first (#102)", async () => {
		await show(base(noDetails), { editorMatchesTree: false });
		expect(latest.command.disabledReason).toBeUndefined();
		await show(base({ ...noDetails, fetchXml: "" }), { editorMatchesTree: false });
		expect(latest.command.disabledReason).toBeUndefined();
	});

	it("asks for an entity when there's no query, and is available once the details are in", async () => {
		await show(base({ fetchXml: "", entityLogicalName: "", disabled: true }), {
			editorHasContent: false,
		});
		expect(latest.command.disabledReason).toBe(NO_QUERY_REASON);
		await show(base(), { editorMatchesTree: true });
		expect(latest.command.disabledReason).toBeUndefined();
	});
});
