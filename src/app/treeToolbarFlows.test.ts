/**
 * The tree toolbar in the tool (#283, owner decisions of 2026-12-14): Add lists the add part of the
 * selected row's menu (#282), Delete deletes as the row's Delete does and can't delete the root, More's Expand
 * all and Collapse all open and close every branch, and its Change entity… starts the root row's
 * flow (#280), asking first when the root has content.
 */
import { act } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { renderApp, type AppHarness } from "../shared/testing/app";
import {
	button,
	cleanup,
	click,
	flush,
	menuItemLabel,
	removeHost,
	toasts,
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
		(i) => `${menuItemLabel(i)}${i.getAttribute("aria-disabled") === "true" ? " (off)" : ""}`,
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
/** The row's More actions menu */
const openRowMenu = async (row: HTMLElement | undefined) => {
	await hover(row);
	await click(
		row?.querySelector(':scope > .fui-TreeItemLayout button[aria-label="More actions"]'),
	);
};
/** A row's label */
const rowText = (row: Element | undefined) =>
	row
		?.querySelector(":scope > .fui-TreeItemLayout .fui-TreeItemLayout__main")
		?.textContent?.trim();
/** Opens or closes a row, as a click on its chevron does */
const toggle = (row: HTMLElement | undefined) =>
	click(row?.querySelector(":scope > .fui-TreeItemLayout .fui-TreeItemLayout__expandIcon"));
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
		"Add lists what can be added from the selected row's menu, and adds to it",
		async () => {
			const app = await launch();
			// The root is selected after the launch
			expect(rootRow()?.getAttribute("aria-selected")).toBe("true");
			for (const row of [rootRow, () => rowOf("filter")]) {
				if (row() !== rootRow()) await select(row());
				expect(row()?.getAttribute("aria-selected")).toBe("true");
				await click(toolbarButton("Add"));
				await app.waitFor(() => menuItems().length > 0);
				const fromToolbar = menuShape();
				await closeMenus();
				await app.waitFor(() => menus().length === 0);
				await openRowMenu(row());
				await app.waitFor(() => menuItems().length > 0);
				expect(fromToolbar.length).toBeGreaterThan(0);
				// The row's menu starts with the same items; after them come only its own commands
				expect(menuShape().slice(0, fromToolbar.length)).toEqual(fromToolbar);
				expect(
					menuShape()
						.slice(fromToolbar.length)
						.filter(
							(i) =>
								!/^(Change entity…|Duplicate|Copy FetchXML for this node|Delete)/.test(
									i,
								),
						),
				).toEqual([]);
				await closeMenus();
				await app.waitFor(() => menus().length === 0);
			}

			// The filter's Add → Condition adds one to it. Selecting the filter left it closed (#463)
			expect(rowOf("filter")?.getAttribute("aria-expanded")).toBe("false");
			await click(rowOf("filter")?.querySelector(".fui-TreeItemLayout__expandIcon"));
			const before = rows().length;
			await select(rowOf("filter"));
			await click(toolbarButton("Add"));
			await app.waitFor(() => !!menuItem("Condition"));
			await click(menuItem("Condition"));
			await app.waitFor(() => rows().length === before + 1);

			// From a condition, into the filter that holds it (#282)
			await select(rowOf(STATE_EQ));
			await click(toolbarButton("Add"));
			await app.waitFor(() => !!menuItem("Add condition"));
			await click(menuItem("Add condition"));
			await app.waitFor(() => rows().length === before + 2);

			// The query has nothing to add
			await select(rows()[0]);
			const add = toolbarButton("Add");
			expect(add?.getAttribute("aria-disabled")).toBe("true");
			expect(describedBy(add)).toBe(
				"Nothing can be added to the query or to All attributes. Select another item",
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

			// The toolbar's Delete is the row's: the same undo step ("Delete condition"), and focus goes
			// to the next row at the same level (#186), here the "or" sub-filter
			const condition = rowOf(STATE_EQ);
			await select(condition);
			expect(toolbarButton("Delete")?.getAttribute("aria-label")).toBe("Delete");
			await click(toolbarButton("Delete"));
			await app.waitFor(() => !rowOf(STATE_EQ));
			expect(toolbarButton("Undo")?.getAttribute("aria-label")).toBe(
				"Undo: Delete condition (Ctrl+Z)",
			);
			const orFilter = () => rows().find((r) => rowText(r) === "Any of these (or)");
			expect(orFilter()).toBeTruthy();
			await app.waitFor(() => document.activeElement === orFilter());

			// Undo from the toolbar brings it back, selected
			await click(toolbarButton("Undo"));
			await app.waitFor(() => !!rowOf(STATE_EQ));
			expect(rowOf(STATE_EQ)?.getAttribute("aria-selected")).toBe("true");
			expect(toolbarButton("Undo")?.getAttribute("aria-label")).toBe("Undo: Nothing to undo");
			expect(toolbarButton("Redo")?.getAttribute("aria-label")).toBe(
				"Redo: Delete condition (Ctrl+Y)",
			);

			// A filter with items inside goes at once, as from its row (#282)
			await select(rowOf("filter"));
			await click(toolbarButton("Delete"));
			await app.waitFor(() => !rowOf("filter"));
			expect(document.querySelector('[role="dialog"]')).toBeNull();
			expect(toasts().join()).toContain('Deleted "All of these (and)" and 3 items inside it');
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

			// Collapse all keeps the query open and its root showing, closed (owner decision)
			await click(more());
			await app.waitFor(() => !!menuItem("Collapse all"));
			await click(menuItem("Collapse all"));
			await app.waitFor(() => rows().length === 2);
			expect(rows().map(rowText)).toEqual(["Fetch query", "Account"]);
			expect(rows()[0].getAttribute("aria-expanded")).toBe("true");
			expect(rows()[1].getAttribute("aria-expanded")).toBe("false");

			// Everything inside the root is closed too: opening the root shows its branches closed
			await toggle(rootRow());
			await app.waitFor(() => !!rowOf("filter"));
			expect(
				branches()
					.slice(2)
					.map((r) => r.getAttribute("aria-expanded")),
			).toEqual(["false", "false"]);
		},
		FLOW_TIMEOUT,
	);

	it(
		"More: Change entity… opens the root row's picker, which asks first when the root has content",
		async () => {
			const app = await launch();
			await chooseAllEntities(app);
			// Even with the query row closed by hand, the root row comes back with its picker
			await toggle(rows()[0]);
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

describe("the tree toolbar acts on the node as it is now (#283 review)", () => {
	const dialog = () =>
		document.querySelector<HTMLElement>('[role="dialog"], [role="alertdialog"]');
	/** A row's checkbox in Select attributes ("Select Status") */
	const pick = (label: string) =>
		dialog()?.querySelector<HTMLInputElement>(`input[aria-label="Select ${label}"]`);
	/** Toolbar Add › Select attributes…, waiting for the dialog's list */
	const openSelectAttributes = async (app: AppHarness, label: string) => {
		await click(toolbarButton("Add"));
		await app.waitFor(() => !!menuItem("Select attributes…"));
		await click(menuItem("Select attributes…"));
		await app.waitFor(() => !!pick(label));
	};
	const apply = async (app: AppHarness) => {
		await click(button("Apply"));
		await app.waitFor(() => !dialog());
	};
	/** A row by the start of its text (a link-entity without attributes adds "(no attributes)") */
	const rowByText = (text: string) => rows().find((r) => rowText(r)?.startsWith(text));

	it(
		"Select attributes… a second time shows what the first one added, and keeps it",
		async () => {
			const app = await launch();
			expect(rootRow()?.getAttribute("aria-selected")).toBe("true");
			await openSelectAttributes(app, "Status");
			expect(pick("Status")?.checked).toBe(false);
			await click(pick("Status"));
			await apply(app);
			await app.waitFor(() => !!rowOf("statecode"));

			await openSelectAttributes(app, "Status");
			expect(pick("Status")?.checked).toBe(true);
			expect(pick("Account Name")?.checked).toBe(true);
			await apply(app);
			expect(rowOf("statecode")).toBeTruthy();
			expect(rowOf("name")).toBeTruthy();
		},
		FLOW_TIMEOUT,
	);

	it(
		"Delete on a link-entity that Select attributes… just filled counts what's in it now",
		async () => {
			const app = await renderApp({
				launch: {
					fetchXml:
						"<fetch><entity name='account'><attribute name='name'/>" +
						"<link-entity name='contact' from='parentcustomerid' to='accountid' alias='e' link-type='outer'/>" +
						"</entity></fetch>",
				},
			});
			await app.waitFor(() => !!rowByText("Contact (e) · outer join") && !!treeToolbar());
			await select(rowByText("Contact (e) · outer join"));
			expect(rowByText("Contact (e) · outer join")?.getAttribute("aria-selected")).toBe(
				"true",
			);
			await openSelectAttributes(app, "Full Name");
			await click(pick("Full Name"));
			await apply(app);
			await app.waitFor(
				() => !!rowByText("Contact (e) · outer join")?.hasAttribute("aria-expanded"),
			);

			await click(toolbarButton("Delete"));
			await app.waitFor(() => !rowByText("Contact (e) · outer join"));
			expect(toasts().join()).toContain(
				'Deleted "Contact (e) · outer join" and 1 item inside it',
			);
		},
		FLOW_TIMEOUT,
	);

	it(
		"after a sort from a column header clears a link-entity's sorts, Delete counts what's left",
		async () => {
			const app = await renderApp({
				launch: {
					fetchXml:
						"<fetch count='50'><entity name='account'><attribute name='name'/>" +
						"<link-entity name='contact' from='parentcustomerid' to='accountid' alias='c' link-type='outer'>" +
						"<attribute name='fullname'/><order attribute='fullname'/></link-entity>" +
						"</entity></fetch>",
				},
			});
			const link = () => rowByText("Contact (c) · outer join");
			await app.waitFor(() => !!link() && !!treeToolbar());
			await select(link());
			expect(link()?.getAttribute("aria-selected")).toBe("true");

			await click(button("Run", document));
			await app.waitFor(() => /Rows: \d/.test(app.status()));
			const header = () =>
				[...document.querySelectorAll<HTMLElement>('[role="columnheader"]')].find(
					(h) => h.textContent?.trim() === "Account Name",
				);
			await app.waitFor(() => !!header());
			await click(header()?.querySelector("button") ?? header());
			const aToZ = () =>
				[...document.querySelectorAll<HTMLElement>('[role="menuitem"]')].find(
					(i) => i.textContent?.trim() === "A to Z",
				);
			await app.waitFor(() => !!aToZ());
			await click(aToZ());
			// One sort now, on the root: the link-entity's sort is gone
			await app.waitFor(
				() =>
					!!rowOf("name asc") ||
					!!rows().find((r) => /^Sort: Account Name/.test(rowText(r) ?? "")),
			);
			expect(link()?.getAttribute("aria-selected")).toBe("true");

			await click(toolbarButton("Delete"));
			await app.waitFor(() => !link());
			expect(toasts().join()).toContain(
				'Deleted "Contact (c) · outer join" and 1 item inside it',
			);
		},
		FLOW_TIMEOUT,
	);
});
