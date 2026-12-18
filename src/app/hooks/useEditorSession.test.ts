/**
 * Run's reason in the editor session (#278): no query, an empty editor in editor mode, the quick
 * find value (only outside editor mode, #142), and a query that's running or loading more rows.
 */
import { act, createElement } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { cleanup, render } from "../../shared/testing/ui";
import {
	EMPTY_EDITOR_REASON,
	RUNNING_REASON,
	useEditorSession,
	type EditorSession,
	type EditorSessionInputs,
} from "./useEditorSession";
import { NO_QUERY_REASON } from "../../features/fetchxml/ui/Toolbar/useSaveViewCommand";
import { parseFetchXml } from "../../features/fetchxml/model/fetchxmlParser";
import { generateFetchXml } from "../../features/fetchxml/model/fetchxml";

let session: EditorSession;
function Probe(props: EditorSessionInputs) {
	session = useEditorSession(props);
	return null;
}
const show = (props: Partial<EditorSessionInputs> = {}) =>
	render(createElement(Probe, { xml: "<fetch/>", ...props }));

afterEach(() => cleanup());

describe("Run's reason", () => {
	it("is none for a query, and 'Choose an entity first' without one", async () => {
		await show();
		expect(session.runDisabledReason).toBeUndefined();
		await show({ xml: "" });
		expect(session.runDisabledReason).toBe(NO_QUERY_REASON);
	});

	it("is the quick find reason outside editor mode only", async () => {
		await show({ runDisabledReason: "Enter a quick find value first" });
		expect(session.runDisabledReason).toBe("Enter a quick find value first");
		await act(async () => session.onEditorStateChange(true, "<fetch/>"));
		expect(session.runDisabledReason).toBeUndefined();
	});

	it("asks for FetchXML when the editor is empty in editor mode", async () => {
		await show();
		await act(async () => session.onEditorStateChange(true, "  "));
		expect(session.runDisabledReason).toBe(EMPTY_EDITOR_REASON);
		await act(async () => session.onEditorStateChange(true, "<fetch/>"));
		expect(session.runDisabledReason).toBeUndefined();
	});

	it("says it's running while a query runs or more rows load, and Run shows busy", async () => {
		await show({ isRunning: true });
		expect(session.runDisabledReason).toBe(RUNNING_REASON);
		expect(session.isRunning).toBe(true);
		await show({ isLoadingMore: true });
		expect(session.runDisabledReason).toBe(RUNNING_REASON);
		expect(session.isRunning).toBe(true);
		await show();
		expect(session.isRunning).toBe(false);
	});
});

describe("Ctrl+Enter's Run from the editor (#186)", () => {
	it("runs as Run does, and not while Run has a reason; the function stays the same", async () => {
		const onRun = vi.fn();
		await show({ onRun });
		const first = session.syncValue.runFromEditor;
		await act(async () => session.syncValue.runFromEditor?.());
		expect(onRun).toHaveBeenCalledOnce();
		await show({ onRun, isRunning: true });
		await act(async () => session.syncValue.runFromEditor?.());
		expect(onRun).toHaveBeenCalledOnce();
		expect(session.syncValue.runFromEditor).toBe(first);
	});

	it("says why it didn't run, for screen readers (#186 PR 3)", async () => {
		const onRun = vi.fn();
		const onRunBlocked = vi.fn();
		await show({ onRun, onRunBlocked, xml: "" });
		await act(async () => session.syncValue.runFromEditor?.());
		expect(onRun).not.toHaveBeenCalled();
		expect(onRunBlocked).toHaveBeenCalledExactlyOnceWith(NO_QUERY_REASON);
		await show({ onRun, onRunBlocked });
		await act(async () => session.syncValue.runFromEditor?.());
		expect(onRun).toHaveBeenCalledOnce();
		expect(onRunBlocked).toHaveBeenCalledOnce();
	});
});

describe("whether the editor's FetchXML is the tree's (#407)", () => {
	const TREE = generateFetchXml(
		parseFetchXml(`<fetch><entity name="account"><attribute name="name" /></entity></fetch>`)
			.fetchNode!,
	);
	/** The editor's text, a moment after typing stops (the session reads it debounced) */
	const type = async (text: string, active = true) => {
		await act(async () => session.onEditorStateChange(active, text));
		await act(async () => new Promise((resolve) => setTimeout(resolve, 350)));
	};

	it("is true outside editor mode, where the tree is what's saved", async () => {
		await show({ xml: TREE });
		expect(session.syncValue.editorMatchesTree).toBe(true);
	});

	it("follows the editor: the same query in other spacing matches; another query or bad XML doesn't", async () => {
		await show({ xml: TREE });
		await type(
			`<fetch>\n  <entity name='account'>\n    <attribute name='name'/>\n  </entity>\n</fetch>`,
		);
		expect(session.syncValue.editorMatchesTree).toBe(true);
		await type(`<fetch><entity name="contact"><attribute name="fullname" /></entity></fetch>`);
		expect(session.syncValue.editorMatchesTree).toBe(false);
		await type(`<fetch><entity name="account">`);
		expect(session.syncValue.editorMatchesTree).toBe(false);
		await type("  ");
		expect(session.syncValue.editorMatchesTree).toBe(false);
	});

	it("is false right after a change, until the editor's text settles", async () => {
		await show({ xml: TREE });
		await type(TREE);
		expect(session.syncValue.editorMatchesTree).toBe(true);
		await act(async () => session.onEditorStateChange(true, TREE + " "));
		expect(session.syncValue.editorMatchesTree).toBe(false);
		await act(async () => new Promise((resolve) => setTimeout(resolve, 350)));
		expect(session.syncValue.editorMatchesTree).toBe(true);
	});

	it("matches at once when the editor gets the tree's own text (Reset, following the tree)", async () => {
		await show({ xml: TREE });
		await type("<fetch/>");
		expect(session.syncValue.editorMatchesTree).toBe(false);
		await act(async () => session.onEditorStateChange(true, TREE));
		expect(session.syncValue.editorMatchesTree).toBe(true);
	});

	it("is false while the tree has no query, so Save loads the editor's first", async () => {
		await show({ xml: "" });
		await type(TREE);
		expect(session.syncValue.editorMatchesTree).toBe(false);
	});
});
