/**
 * Run doesn't send a query Dataverse is known to reject (#462, owner decisions of 2026-12-15 and
 * 2026-12-16): Results says what's wrong first, with a link to its row in the tree and one to
 * Advisories for the rest. Every way of running stops the same way; warnings don't stop any.
 */
import { act } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { renderApp, type AppHarness } from "../shared/testing/app";
import { button, cleanup, click, removeHost } from "../shared/testing/ui";

vi.mock("@monaco-editor/react", async () => {
	const React = await import("react");
	const Stub = (props: { value?: string; defaultValue?: string }) =>
		React.createElement("textarea", {
			"data-monaco": "",
			readOnly: true,
			value: props.value ?? props.defaultValue ?? "",
		});
	return {
		default: Stub,
		Editor: Stub,
		DiffEditor: Stub,
		loader: { config() {}, init: async () => ({}) },
		useMonaco: () => null,
	};
});

afterEach(() => {
	cleanup();
	removeHost();
});

const FLOW_TIMEOUT = 120000;
const query = (conditions: string) =>
	`<fetch count='50'><entity name='account'><attribute name='name'/><filter type='and'>${conditions}</filter></entity></fetch>`;
const OK = "<condition attribute='statecode' operator='eq' value='0'/>";
const NO_ATTRIBUTE = "<condition attribute='' operator='eq' value='1'/>";
const NO_OPERATOR = "<condition attribute='name' operator=''/>";

/** The queries sent to Dataverse so far */
const sent = (app: AppHarness) =>
	app.dataverse.calls.filter((c) => /\?(fetchXml|savedQuery|userQuery)=|^fetchXmlQuery/.test(c));
/** The "The query didn't run" bar, if it's there */
const bar = () =>
	[...document.querySelectorAll<HTMLElement>(".fui-MessageBar")].find((b) =>
		b.textContent?.includes("The query didn't run"),
	);
const link = (text: string) =>
	[...(bar()?.querySelectorAll<HTMLElement>("button") ?? [])].find(
		(b) => b.textContent?.trim() === text,
	);
const tab = (name: string) =>
	[...document.querySelectorAll<HTMLElement>('[role="tab"]')].find((t) =>
		t.textContent?.trim().startsWith(name),
	);
const isSelected = (name: string) => tab(name)?.getAttribute("aria-selected") === "true";
const selectedRow = () =>
	document.querySelector<HTMLElement>('[role="treeitem"][aria-selected="true"]')?.textContent;
const settle = (ms = 300) => act(() => new Promise<void>((resolve) => setTimeout(resolve, ms)));

async function launch(fetchXml: string): Promise<AppHarness> {
	const app = await renderApp({ launch: { fetchXml } });
	await app.waitFor(() => document.querySelectorAll('[role="treeitem"]').length > 1);
	const gotIt = button("Got it", document);
	if (gotIt) await click(gotIt);
	await settle();
	return app;
}

describe("Run and what Dataverse would reject (#462)", () => {
	it(
		"says what's wrong, shows it in the tree, and runs once it's fixed",
		async () => {
			const app = await launch(query(OK + NO_ATTRIBUTE));
			await click(button("Run", document));
			await app.waitFor(() => !!bar());
			expect(isSelected("Results")).toBe(true);
			expect(bar()?.textContent).toContain("Choose an attribute");
			expect(bar()?.textContent).not.toContain("more problem");
			// Nothing to try again before it's fixed
			expect(button("Try again", document)).toBeUndefined();
			expect(sent(app)).toEqual([]);

			await click(link("Show it in the tree"));
			await app.waitFor(() => !!selectedRow()?.startsWith("(no attribute)"));
			// Selecting the row isn't a change: the reason stays until something is
			expect(bar()).toBeTruthy();

			await click(document.querySelector('[role="toolbar"] button[aria-label^="Delete"]'));
			await app.waitFor(() => !bar());
			await click(button("Run", document));
			await app.waitFor(() => /Rows: \d/.test(app.status()));
			expect(sent(app)).toHaveLength(1);
			expect(bar()).toBeUndefined();
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"with more than one, counts the rest and opens Advisories for them",
		async () => {
			const app = await launch(query(NO_ATTRIBUTE + NO_OPERATOR));
			await click(button("Run", document));
			await app.waitFor(() => !!bar());
			expect(bar()?.textContent).toContain("Show it in the tree. There is 1 more problem.");
			await click(link("1 more problem"));
			await app.waitFor(() => isSelected("Advisories"));
			expect(sent(app)).toEqual([]);
		},
		FLOW_TIMEOUT,
	);

	it(
		"Ctrl+Enter stops too, also after a run that worked, whose rows go",
		async () => {
			const app = await launch(query(OK));
			const ctrlEnter = () =>
				act(async () => {
					document.body.dispatchEvent(
						new KeyboardEvent("keydown", {
							key: "Enter",
							ctrlKey: true,
							bubbles: true,
							cancelable: true,
						}),
					);
				});
			await ctrlEnter();
			await app.waitFor(() => /Rows: \d/.test(app.status()));
			const before = sent(app).length;
			const condition = [...document.querySelectorAll<HTMLElement>('[role="treeitem"]')].find(
				(r) => r.textContent?.startsWith("All of these (and)"),
			);
			await act(async () => condition?.focus());
			await act(async () => {
				condition?.dispatchEvent(
					new KeyboardEvent("keydown", { key: "ContextMenu", bubbles: true }),
				);
			});
			await app.waitFor(() => !!document.querySelector('[role="menuitem"]'));
			await click(document.querySelector('[role="menuitem"]'));
			await app.waitFor(() => !!selectedRow()?.startsWith("(no attribute)"));
			await settle();
			await ctrlEnter();
			await app.waitFor(() => !!bar());
			expect(sent(app)).toHaveLength(before);
			expect(app.status()).not.toMatch(/Rows: \d/);
			await click(document.querySelector('button[aria-label="Dismiss"]'));
			await app.waitFor(() => !bar());
		},
		FLOW_TIMEOUT,
	);

	it(
		"each stopped run is announced, also the same reason again and from another tab",
		async () => {
			const app = await launch(query(OK + NO_ATTRIBUTE));
			const said = vi.fn();
			const region = document.querySelector('[data-fxs-announcer="assertive"]')!;
			new MutationObserver(() => {
				if (region.textContent?.includes("Choose an attribute")) said();
			}).observe(region, { childList: true, subtree: true, characterData: true });
			for (const [n, from] of [
				[1, "Results"],
				[2, "Results"],
				[3, "FetchXML"],
			] as const) {
				await click(tab(from));
				await click(button("Run", document));
				await app.waitFor(() => said.mock.calls.length === n);
				expect(bar()).toBeTruthy();
				await settle(400);
			}
			expect(said).toHaveBeenCalledTimes(3);
		},
		FLOW_TIMEOUT,
	);

	it(
		"its links work from the keyboard, with the builder pane collapsed",
		async () => {
			const app = await launch(query(NO_ATTRIBUTE + NO_OPERATOR));
			await click(document.querySelector('button[aria-label="Collapse the builder pane"]'));
			await click(button("Run", document));
			await app.waitFor(() => !!bar());
			await act(async () => link("Show it in the tree")?.focus());
			await click(link("Show it in the tree"));
			// The tree opens over the output, with the row selected
			await app.waitFor(() => !!document.querySelector('aside[aria-label="Query tree"]'));
			await app.waitFor(() => !!selectedRow()?.startsWith("(no attribute)"));
			await act(async () => link("1 more problem")?.focus());
			await click(link("1 more problem"));
			await app.waitFor(() => document.activeElement === tab("Advisories"));
		},
		FLOW_TIMEOUT,
	);

	it(
		"a warning doesn't stop it: Dataverse might accept the query",
		async () => {
			// A link-entity without from and to works for system many-to-many relationships
			const app = await launch(
				"<fetch count='50'><entity name='account'><attribute name='name'/><link-entity name='contact'/></entity></fetch>",
			);
			await click(button("Run", document));
			await app.waitFor(() => sent(app).length === 1);
			expect(bar()).toBeUndefined();
		},
		FLOW_TIMEOUT,
	);
});
