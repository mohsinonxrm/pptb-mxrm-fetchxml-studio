/**
 * The tree toolbar in the tool (#283, owner decisions of 2026-12-14): Add lists what the selected
 * row's "+" lists, Delete deletes as the row's Delete does and can't delete the root, More's Expand
 * all and Collapse all open and close every branch, and its Change entity… starts the root row's
 * flow (#280), asking first when the root has content.
 */
import { act } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { renderApp, type AppHarness } from "../shared/testing/app";
import { button, cleanup, click, flush, removeHost, toasts } from "../shared/testing/ui";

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
	"<fetch count='50'><entity name='account'><attribute name='name'/>" +
	"<filter type='and'><condition attribute='statecode' operator='eq' value='0'/>" +
	"<filter type='or'><condition attribute='name' operator='like' value='a%'/></filter></filter>" +
	"<link-entity name='contact' from='parentcustomerid' to='accountid' alias='c' link-type='outer'><attribute name='fullname'/></link-entity>" +
	"</entity></fetch>";

/** The conditions' logical forms */
const STATE_EQ = "statecode eq = 0";
const NAME_LIKE = "name like = a%";

const rows = () => [...document.querySelectorAll<HTMLElement>('[role="treeitem"]')];
/** A tree row by its logical form (the row's description, #283) */
const rowOf = (logical: string) =>
	rows().find((r) => r.getAttribute("aria-description") === logical);
const rootRow = () => rows()[1];
/** Selects a row with a click (on a branch row, a click also opens or closes it) */
const select = (row: HTMLElement | undefined) =>
	click(
		row?.querySelector<HTMLElement>(":scope > .fui-TreeItemLayout .fui-TreeItemLayout__main"),
	);
const treeToolbar = () =>
	document.querySelector<HTMLElement>('[role="toolbar"][aria-label="Query tree commands"]');
const toolbarButton = (name: string) =>
	[...(treeToolbar()?.querySelectorAll<HTMLButtonElement>("button") ?? [])].find(
		(b) =>
			b.textContent?.trim() === name ||
			b.getAttribute("aria-label") === name ||
			b.getAttribute("aria-label")?.startsWith(`${name}:`),
	);
const more = () =>
	treeToolbar()?.querySelector<HTMLButtonElement>('button[aria-label="More tree commands"]');
const menus = () => [...document.querySelectorAll<HTMLElement>('[role="menu"]')];
const menuItems = () => [
	...(menus()[0]?.querySelectorAll<HTMLElement>('[role^="menuitem"]') ?? []),
];
/** Each item's text, and whether it's off: what a user can tell apart */
const menuShape = () =>
	menuItems().map(
		(i) =>
			`${i.textContent?.trim()}${i.getAttribute("aria-disabled") === "true" ? " (off)" : ""}`,
	);
const menuItem = (text: string) => menuItems().find((i) => i.textContent?.trim() === text);
const describedBy = (element: Element | undefined) =>
	element
		?.getAttribute("aria-describedby")
		?.split(/\s+/)
		.map((id) => document.getElementById(id)?.textContent?.trim())
		.join(" ");
/** Escape in the open menu closes it, as a user would */
const closeMenus = async () => {
	const menu = menus()[0];
	await act(async () => {
		(menu?.querySelector<HTMLElement>('[role^="menuitem"]') ?? menu)?.dispatchEvent(
			new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }),
		);
	});
	await flush(3);
};
/** Shows the row's commands, as hovering it does (Fluent TreeItemLayout actions) */
const hover = async (row: HTMLElement | undefined) => {
	row?.querySelector(":scope > .fui-TreeItemLayout")?.dispatchEvent(
		new MouseEvent("mouseover", { bubbles: true }),
	);
	await flush(3);
};
/** The row's "+" menu */
const openRowAdd = async (row: HTMLElement | undefined) => {
	await hover(row);
	await click(row?.querySelector('button[aria-label="Add…"]'));
};
/** The row's own Delete */
const rowDelete = async (row: HTMLElement | undefined) => {
	await hover(row);
	await click(row?.querySelector('button[aria-label="Delete"]'));
};
const branches = () => rows().filter((r) => r.hasAttribute("aria-expanded"));

/** More → Expand all */
async function expandAll(app: AppHarness) {
	await click(more());
	await app.waitFor(() => !!menuItem("Expand all"));
	await click(menuItem("Expand all"));
	await app.waitFor(() => !!rowOf(NAME_LIKE));
}

/** The scope chip's popover → All entities, so the picker lists every table (as changeEntity.test.ts) */
async function chooseAllEntities(app: AppHarness) {
	const chip = () =>
		document.querySelector<HTMLElement>(
			'[aria-label="Builder pane bar"] button[aria-haspopup="dialog"]',
		);
	await app.waitFor(() => !!chip());
	if (!/All entities/.test(chip()?.textContent ?? "")) {
		await click(chip());
		const all = [...document.querySelectorAll<HTMLInputElement>('input[type="radio"]')].find(
			(r) => r.closest(".fui-Radio")?.textContent?.includes("All entities"),
		);
		await click(all);
		await click(button("Done", document));
	}
	await flush(5);
}

async function launch(): Promise<AppHarness> {
	const app = await renderApp({ launch: { fetchXml: QUERY } });
	await app.waitFor(() => !!rowOf("filter") && !!treeToolbar());
	return app;
}

describe("the tree toolbar (#283)", () => {
	it(
		"Add lists what the selected row's + lists, and adds to it",
		async () => {
			const app = await launch();
			// The root is selected after the launch; a click on a branch row also opens or closes it
			expect(rootRow()?.getAttribute("aria-selected")).toBe("true");
			for (const row of [rootRow, () => rowOf("filter")]) {
				if (row() !== rootRow()) await select(row());
				expect(row()?.getAttribute("aria-selected")).toBe("true");
				await click(toolbarButton("Add"));
				await app.waitFor(() => menuItems().length > 0);
				const fromToolbar = menuShape();
				await closeMenus();
				await app.waitFor(() => menus().length === 0);
				await openRowAdd(row());
				await app.waitFor(() => menuItems().length > 0);
				expect(fromToolbar.length).toBeGreaterThan(0);
				expect(menuShape()).toEqual(fromToolbar);
				await closeMenus();
				await app.waitFor(() => menus().length === 0);
			}

			// The filter's Add → Condition adds one to it
			const before = rows().length;
			await select(rowOf("filter"));
			await click(toolbarButton("Add"));
			await app.waitFor(() => !!menuItem("Condition"));
			await click(menuItem("Condition"));
			await app.waitFor(() => rows().length === before + 1);

			// A condition has nothing to add
			await select(rowOf(STATE_EQ));
			const add = toolbarButton("Add");
			expect(add?.getAttribute("aria-disabled")).toBe("true");
			expect(describedBy(add)).toBe(
				"Select an entity, a link-entity or a filter to add to it",
			);
		},
		FLOW_TIMEOUT,
	);

	it(
		"Delete can't delete the root, and deletes a condition as the row's Delete does",
		async () => {
			const app = await launch();
			await expandAll(app);
			expect(rootRow()?.getAttribute("aria-selected")).toBe("true");
			const del = toolbarButton("Delete");
			expect(del?.getAttribute("aria-label")).toBe(
				"Delete: The root entity can't be deleted. Use Change entity… instead",
			);
			expect(del?.getAttribute("aria-disabled")).toBe("true");

			// The row's Delete on one condition, the toolbar's on the other: the same step, the same
			// notifications (none today; Undo is on the toolbar), and focus moves on the same way
			await rowDelete(rowOf(NAME_LIKE));
			await app.waitFor(() => !rowOf(NAME_LIKE));
			const afterRow = toasts();
			expect(toolbarButton("Undo")?.getAttribute("aria-label")).toBe(
				"Undo: Delete condition (Ctrl+Z)",
			);
			await click(toolbarButton("Undo"));
			await app.waitFor(() => !!rowOf(NAME_LIKE));

			const condition = rowOf(STATE_EQ);
			await select(condition);
			expect(toolbarButton("Delete")?.getAttribute("aria-label")).toBe("Delete");
			await click(toolbarButton("Delete"));
			await app.waitFor(() => !rowOf(STATE_EQ));
			expect(toasts()).toEqual(afterRow);
			expect(toolbarButton("Undo")?.getAttribute("aria-label")).toBe(
				"Undo: Delete condition (Ctrl+Z)",
			);
			// Focus goes to the next row at its level, as after the row's Delete (#186)
			await app.waitFor(() => document.activeElement?.getAttribute("role") === "treeitem");

			// A filter with items inside asks first, as from its row
			await select(rowOf("filter"));
			await click(toolbarButton("Delete"));
			await app.waitFor(() => !!document.querySelector('[role="dialog"]'));
			expect(document.querySelector('[role="dialog"]')?.textContent).toContain(
				"Delete filter (and)?",
			);
			await click(button("Cancel"));
			expect(rowOf("filter")).toBeTruthy();
		},
		FLOW_TIMEOUT,
	);

	it(
		"More: Expand all and Collapse all open and close every branch",
		async () => {
			const app = await launch();
			// At launch only the query and its root are open
			expect(
				branches().filter((r) => r.getAttribute("aria-expanded") === "false").length,
			).toBeGreaterThan(0);

			await click(more());
			await app.waitFor(() => !!menuItem("Expand all"));
			await click(menuItem("Expand all"));
			// The or filter and the link-entity were closed: every branch is open now
			await app.waitFor(() => !!rowOf("fullname"));
			expect(rowOf(NAME_LIKE)).toBeTruthy();
			expect(branches().length).toBe(5);
			expect(branches().every((r) => r.getAttribute("aria-expanded") === "true")).toBe(true);

			await click(more());
			await app.waitFor(() => !!menuItem("Collapse all"));
			await click(menuItem("Collapse all"));
			await app.waitFor(() => rows().length === 1);
			expect(rows()[0].getAttribute("aria-expanded")).toBe("false");
		},
		FLOW_TIMEOUT,
	);

	it(
		"More: Change entity… opens the root row's picker, which asks first when the root has content",
		async () => {
			const app = await launch();
			await chooseAllEntities(app);
			// Even with the tree collapsed, the root row comes back with its picker
			await click(more());
			await app.waitFor(() => !!menuItem("Collapse all"));
			await click(menuItem("Collapse all"));
			await app.waitFor(() => rows().length === 1);

			await click(more());
			await app.waitFor(() => !!menuItem("Change entity…"));
			await click(menuItem("Change entity…"));
			const field = () =>
				document.querySelector<HTMLInputElement>(".fui-PopoverSurface [role=combobox]");
			await app.waitFor(() => !!field());
			// The root row's own popover
			expect(
				rootRow()?.contains(document.querySelector('button[aria-label="Change entity…"]')),
			).toBe(true);

			// A real click opens the list; jsdom's click() doesn't focus
			await click(field());
			field()?.focus();
			const option = (name: string) =>
				[...document.querySelectorAll<HTMLElement>('[role="option"]')].find((o) =>
					o.textContent?.startsWith(name),
				);
			await app.waitFor(() => !!option("Contact"));
			await click(option("Contact"));
			await app.waitFor(() => !!document.querySelector('[role="alertdialog"]'));
			expect(document.querySelector('[role="alertdialog"]')?.textContent).toContain(
				"Change entity to Contact?",
			);
		},
		FLOW_TIMEOUT,
	);
});
