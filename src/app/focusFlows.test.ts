/**
 * Focus, tree and grid keys in the whole tool (#186 PR 2):
 *  - Delete on a focused tree row deletes it (a node with items inside asks first), and focus goes
 *    to the next row at the same level, else the parent; not with a modifier, not while typing.
 *  - Closing a dialog puts focus back on what opened it (the row whose menu opened it).
 *  - Shift+F10 or the menu key on a focused results cell opens the cell menu.
 *  - The sorted column header says so (aria-sort), and the grid is named "Results: {entity}".
 */
import { act } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { renderApp } from "../shared/testing/app";
import {
	button,
	cleanup,
	click,
	expectDisabledWithReason,
	openDialog,
	removeHost,
} from "../shared/testing/ui";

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
const QUERY =
	"<fetch count='50'><entity name='account'><attribute name='name'/><attribute name='accountid'/><order attribute='name'/><filter><condition attribute='name' operator='not-null'/></filter></entity></fetch>";

const rowLabel = (el: Element | null) =>
	el?.querySelector(".fui-TreeItemLayout__main")?.textContent?.trim();
/** A tree row by its exact label ("Account Name", not the sort row "Sort: Account Name ascending"), or its start with a "*" suffix */
const treeItem = (text: string) =>
	[...document.querySelectorAll<HTMLElement>('[role="treeitem"]')].find((r) => {
		const label = rowLabel(r) ?? "";
		return text.endsWith("*") ? label.startsWith(text.slice(0, -1)) : label === text;
	});
const press = (target: Element | null | undefined, init: KeyboardEventInit) =>
	act(async () => {
		target?.dispatchEvent(
			new KeyboardEvent("keydown", { bubbles: true, cancelable: true, ...init }),
		);
	});
const active = () => document.activeElement as HTMLElement | null;
/** The first-run scope tip traps focus: dismiss it as a user would */
const ready = async (app: Awaited<ReturnType<typeof renderApp>>) => {
	await app.waitFor(() => !!treeItem("Account Name"));
	const gotIt = [...document.querySelectorAll<HTMLElement>("button")].find(
		(b) => b.textContent?.trim() === "Got it",
	);
	if (gotIt) await click(gotIt);
	await app.waitFor(() => !document.querySelector('[role="dialog"][aria-modal="true"]'));
	// Let the tip's close settle, as it would before a person's next key press (a popup right
	// after another counts as the same run: useFocusReturn)
	await act(() => new Promise<void>((resolve) => setTimeout(resolve, 400)));
};

describe("app: Delete on a tree row", () => {
	it(
		"deletes the focused row, and focus goes to the next row at the same level",
		async () => {
			const app = await renderApp({ launch: { fetchXml: QUERY } });
			await ready(app);
			await act(async () => treeItem("Account Name")?.focus());
			await press(active(), { key: "Delete" });
			await app.waitFor(() => !treeItem("Account Name"));
			await app.waitFor(() => rowLabel(active()) === "Account");
			// That delete's focus move is done: a later change (an undo, from another row) leaves focus
			// where it is
			const fetchRow = treeItem("Fetch query");
			await act(async () => fetchRow?.focus());
			await press(fetchRow, { key: "z", ctrlKey: true });
			await app.waitFor(() => !!treeItem("Account Name"));
			await act(() => new Promise<void>((resolve) => setTimeout(resolve, 150)));
			expect(active()).toBe(fetchRow);
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"with a modifier, or while typing in a field, Delete deletes nothing",
		async () => {
			const app = await renderApp({ launch: { fetchXml: QUERY } });
			await ready(app);
			await act(async () => treeItem("Account Name")?.focus());
			await press(active(), { key: "Delete", ctrlKey: true });
			await press(active(), { key: "Delete", shiftKey: true });
			expect(treeItem("Account Name")).toBeTruthy();
			const field = document.querySelector<HTMLInputElement>(
				'aside input[type="text"], aside input:not([type])',
			);
			expect(field).toBeTruthy();
			await press(field, { key: "Delete" });
			// Held down, it deletes once, not row after row
			await act(async () => treeItem("Account Name")?.focus());
			await press(active(), { key: "Delete", repeat: true });
			expect(treeItem("Account Name")).toBeTruthy();
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"a node with items inside asks first; Cancel puts focus back on the row, Delete moves it on",
		async () => {
			const app = await renderApp({ launch: { fetchXml: QUERY } });
			await ready(app);
			const filter = () => treeItem("All of these*");
			await act(async () => filter()?.focus());
			await press(active(), { key: "Delete" });
			await app.waitFor(() => !!openDialog());
			await click(button("Cancel"));
			await app.waitFor(() => !openDialog());
			// Back on the row that asked
			await app.waitFor(() => active() === filter());

			await press(active(), { key: "Delete" });
			await app.waitFor(() => !!openDialog());
			await click(button("Delete"));
			await app.waitFor(() => !filter());
			// The filter was the last row of the entity: focus goes to the entity
			// The root shows the display name, with the logical name as caption (#280)
			await app.waitFor(() => rowLabel(active())?.startsWith("Account") === true);
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);
});

describe("app: the results grid", () => {
	const runQuery = async (app: Awaited<ReturnType<typeof renderApp>>) => {
		await click(button("Run", document));
		await app.waitFor(() => /Rows: \d/.test(app.status()));
	};
	const cells = () => [...document.querySelectorAll<HTMLElement>('[role="gridcell"]')];

	it(
		"Shift+F10 or the menu key on a focused cell opens the cell menu",
		async () => {
			const app = await renderApp({ launch: { fetchXml: QUERY } });
			await ready(app);
			await runQuery(app);
			const cell = cells().find((c) => c.textContent?.trim());
			await act(async () => cell?.focus());
			await press(cell, { key: "F10", shiftKey: true });
			const menu = () => document.querySelector<HTMLElement>('[role="menu"]');
			await app.waitFor(() => !!menu());
			expect(menu()?.textContent).toContain("Copy");
			await press(menu(), { key: "Escape" });
			await app.waitFor(() => !menu());
			await press(cell, { key: "ContextMenu" });
			await app.waitFor(() => !!menu());
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"with two orders, only the first one's header is announced as sorted",
		async () => {
			const twoOrders = QUERY.replace(
				"<order attribute='name'/>",
				"<order attribute='name'/><order attribute='accountid' descending='true'/>",
			);
			const app = await renderApp({ launch: { fetchXml: twoOrders } });
			await ready(app);
			await runQuery(app);
			const sorted = [...document.querySelectorAll<HTMLElement>('[role="columnheader"]')]
				.map((h) => h.getAttribute("aria-sort"))
				.filter((sort) => sort === "ascending" || sort === "descending");
			expect(sorted).toEqual(["ascending"]);
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"names the grid for its entity, and the sorted column header says so",
		async () => {
			const app = await renderApp({ launch: { fetchXml: QUERY } });
			await ready(app);
			await runQuery(app);
			const grid = document.querySelector('[role="grid"]');
			expect(grid?.getAttribute("aria-label")).toBe("Results: account");
			const headers = [...document.querySelectorAll<HTMLElement>('[role="columnheader"]')];
			const sorts = headers
				.filter((h) => h.hasAttribute("aria-sort"))
				.map((h) => [h.textContent?.trim(), h.getAttribute("aria-sort")]);
			expect(sorts.find(([, sort]) => sort === "ascending")?.[0]).toMatch(
				/Account Name|name/,
			);
			expect(sorts.filter(([, sort]) => sort === "ascending")).toHaveLength(1);
			expect(sorts.some(([, sort]) => sort === "none")).toBe(true);
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	// #401: in a self-join (an unaliased link-entity with the root entity's name), entityname with the
	// root's name means the root entity (verified live). Owner decision (2026-12-14): the header sort
	// on the link-entity's columns asks for an alias; the arrow follows Dataverse.
	const selfJoin = (alias = "") =>
		"<fetch count='50'><entity name='account'><attribute name='name'/>" +
		`<link-entity name='account' from='accountid' to='parentaccountid' link-type='outer'${alias}>` +
		"<attribute name='name'/></link-entity>" +
		"<order attribute='name' entityname='account' descending='true'/></entity></fetch>";
	const headers = () => [...document.querySelectorAll<HTMLElement>('[role="columnheader"]')];
	/** The root's name column, and the self-join's ("Account Name (…)") */
	const rootHeader = () => headers().find((h) => h.textContent?.trim() === "Account Name");
	const linkHeader = () => headers().find((h) => h.textContent?.startsWith("Account Name ("));
	const sortItems = () =>
		[...document.querySelectorAll<HTMLElement>('[role="menuitem"]')].filter((i) =>
			["A to Z", "Z to A"].includes(i.textContent?.trim() ?? ""),
		);

	const filterItem = () =>
		[...document.querySelectorAll<HTMLElement>('[role="menuitem"]')].find(
			(i) => i.textContent?.trim() === "Filter by…",
		);

	it(
		"a self-join's column: the arrow is on the root's column, and its header menu asks for an alias",
		async () => {
			const app = await renderApp({ launch: { fetchXml: selfJoin() } });
			await ready(app);
			await runQuery(app);
			await app.waitFor(() => !!linkHeader());
			expect(rootHeader()?.getAttribute("aria-sort")).toBe("descending");
			expect(linkHeader()?.getAttribute("aria-sort")).toBe("none");
			await click(linkHeader()?.querySelector("button") ?? linkHeader());
			await app.waitFor(() => sortItems().length === 2);
			for (const item of sortItems())
				expectDisabledWithReason(
					item,
					"Give this link-entity an alias to sort by its columns",
				);
			// Filter by… too (#440): Dataverse rejects a condition with that entityname
			expectDisabledWithReason(
				filterItem(),
				"Give this link-entity an alias to filter by its columns",
			);
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"an aliased self-join's column sorts and filters from its header",
		async () => {
			const app = await renderApp({ launch: { fetchXml: selfJoin(" alias='p'") } });
			await ready(app);
			await runQuery(app);
			await app.waitFor(() => !!linkHeader());
			await click(linkHeader()?.querySelector("button") ?? linkHeader());
			await app.waitFor(() => sortItems().length === 2);
			for (const item of sortItems()) {
				expect(item.getAttribute("aria-disabled")).not.toBe("true");
				expect(item.getAttribute("aria-describedby")).toBeNull();
			}
			expect(filterItem()).toBeTruthy();
			expect(filterItem()?.getAttribute("aria-disabled")).not.toBe("true");
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);
});
