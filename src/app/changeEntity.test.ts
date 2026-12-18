/**
 * The tree's root is the entity picker (#280, owner decisions on #280): the first-run picker, the root
 * row (display name, logical name caption, Change entity…), the root's properties, and changing the
 * entity: a query with content asks first, starts over, and a toast offers Undo.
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
	vi.restoreAllMocks();
});

const FLOW_TIMEOUT = 120000;
const accountQuery = `<fetch count='50'><entity name='account'><attribute name='name'/><attribute name='accountid'/><order attribute='name'/></entity></fetch>`;

const rootRow = () => document.querySelectorAll<HTMLElement>('[role="treeitem"]')[1];
const rowText = (row: Element | undefined) =>
	row?.querySelector(".fui-TreeItemLayout__main")?.textContent?.trim() ?? "";
const alert = () => document.querySelector('[role="alertdialog"]');
const alertButton = (label: string) =>
	[...(alert()?.querySelectorAll<HTMLButtonElement>("button") ?? [])].find(
		(b) => b.textContent?.trim() === label,
	);
const option = (name: string) =>
	[...document.querySelectorAll<HTMLElement>('[role="option"]')].find((o) =>
		o.textContent?.startsWith(name),
	);
const toastButton = (label: string) =>
	[...document.querySelectorAll<HTMLElement>(".fui-Toast button")].find(
		(b) => b.textContent?.trim() === label,
	);
const appBar = () =>
	document.querySelector<HTMLElement>('[role="toolbar"][aria-label="Query commands"]');
const identity = () =>
	appBar()?.parentElement?.querySelector("strong, .fui-Body1Strong")?.textContent;

/** The scope chip's popover → All entities, so the pickers list every table */
async function chooseAllEntities(app: AppHarness) {
	await app.waitFor(
		() =>
			!!document.querySelector(
				'[aria-label="Builder pane bar"] button[aria-haspopup="dialog"]',
			),
	);
	const chip = document.querySelector<HTMLElement>(
		'[aria-label="Builder pane bar"] button[aria-haspopup="dialog"]',
	);
	if (!/All entities/.test(chip?.textContent ?? "")) {
		await click(chip);
		const all = [...document.querySelectorAll<HTMLInputElement>('input[type="radio"]')].find(
			(r) => r.closest(".fui-Radio")?.textContent?.includes("All entities"),
		);
		await click(all);
		await click(button("Done", document));
	}
	await flush(5);
}

/** Opens the root row's Change entity… and picks an entity */
async function changeFromRow(app: AppHarness, name: string) {
	// The row's commands show while it's hovered (Fluent TreeItemLayout actions)
	rootRow()
		?.querySelector(".fui-TreeItemLayout")
		?.dispatchEvent(new MouseEvent("mouseover", { bubbles: true }));
	await flush(3);
	const change = rootRow()?.querySelector<HTMLElement>('button[aria-label="Change entity…"]');
	expect(change).toBeTruthy();
	await click(change);
	// The popover focuses its picker but doesn't open the list (#280 PPTB check): open it, as
	// clicking the field does, rather than relying on the focus timing (flaky in CI)
	const field = () =>
		document.querySelector<HTMLInputElement>(".fui-PopoverSurface [role=combobox]");
	await app.waitFor(() => !!field());
	await click(field());
	field()?.focus();
	await app.waitFor(() => !!option(name));
	await click(option(name));
	await flush(5);
}

describe("the root entity is the picker (#280)", () => {
	it(
		"first run: the top of the tree is the picker; picking starts the query without asking",
		async () => {
			const app = await renderApp();
			await chooseAllEntities(app);
			const picker = document.querySelector<HTMLElement>('[aria-label="Choose an entity"]');
			expect(picker).toBeTruthy();
			expect(document.body.textContent).toContain(
				"Choose an entity at the top of the tree to start a query.",
			);
			// A real click focuses the field; jsdom's click() doesn't
			await click(picker);
			picker?.focus();
			await app.waitFor(() => !!option("Contact"));
			// Each option names the entity, then its logical name and entity set
			expect(option("Contact")?.textContent).toContain("contact · contacts");
			await click(option("Contact"));
			await app.waitFor(() => rowText(rootRow()).startsWith("Contact"));
			expect(alert()).toBeNull();
			// The picker is gone: focus goes to the new root row (review)
			await app.waitFor(() => document.activeElement === rootRow());
			// The root: display name, with the logical name as caption (from 340 px; jsdom has no
			// width) and as the row's description, so it's read once (#283)
			expect(rowText(rootRow())).toBe("Contact");
			expect(rootRow()?.getAttribute("aria-description")).toBe("contact");
		},
		FLOW_TIMEOUT,
	);

	it(
		"a query with content asks first; Cancel keeps it, Change entity starts over, Undo brings it back",
		async () => {
			const app = await renderApp({ launch: { fetchXml: accountQuery } });
			await chooseAllEntities(app);
			await app.waitFor(() => rowText(rootRow()).startsWith("Account"));
			const before = document.querySelectorAll('[role="treeitem"]').length;

			await changeFromRow(app, "Contact");
			await app.waitFor(() => !!alert());
			expect(alert()?.textContent).toContain("Change entity to Contact?");
			expect(alert()?.textContent).toContain(
				"The query starts over for Contact: its attributes, filters, sorts and link-entities are removed. You can undo this.",
			);
			await click(alertButton("Cancel"));
			await flush(5);
			expect(rowText(rootRow()).startsWith("Account")).toBe(true);
			expect(document.querySelectorAll('[role="treeitem"]').length).toBe(before);

			await changeFromRow(app, "Contact");
			await app.waitFor(() => !!alert());
			await click(alertButton("Change entity"));
			await app.waitFor(() => rowText(rootRow()).startsWith("Contact"));
			// Started over: nothing under the root
			expect(document.querySelectorAll('[role="treeitem"]').length).toBe(2);
			await app.waitFor(() =>
				toasts().some((t) => t.includes("Changed the entity to Contact")),
			);

			await click(toastButton("Undo"));
			await app.waitFor(() => rowText(rootRow()).startsWith("Account"));
			expect(document.querySelectorAll('[role="treeitem"]').length).toBe(before);
			// Said as the Undo button says it, and focus isn't left on the toast (#282)
			await app.waitFor(
				() =>
					document.querySelector('[data-fxs-announcer="polite"]')?.textContent ===
					"Undone: Change entity",
			);
			await app.waitFor(() => document.activeElement === rootRow());
		},
		FLOW_TIMEOUT,
	);

	it(
		"the toast goes once the change isn't the last one any more (#282)",
		async () => {
			const app = await renderApp({ launch: { fetchXml: accountQuery } });
			await chooseAllEntities(app);
			await app.waitFor(() => rowText(rootRow()).startsWith("Account"));
			await changeFromRow(app, "Contact");
			await app.waitFor(() => !!alert());
			await click(alertButton("Change entity"));
			await app.waitFor(() => toasts().length === 1);
			await app.waitFor(() => document.activeElement === rootRow());
			await act(async () => {
				rootRow()?.dispatchEvent(
					new KeyboardEvent("keydown", {
						key: "z",
						ctrlKey: true,
						bubbles: true,
						cancelable: true,
					}),
				);
			});
			await app.waitFor(() => rowText(rootRow()).startsWith("Account"));
			await app.waitFor(() => toasts().length === 0);
		},
		FLOW_TIMEOUT,
	);

	it(
		"the root's properties: the picker, its names, and a change from there asks the same way",
		async () => {
			const app = await renderApp({ launch: { fetchXml: accountQuery } });
			await chooseAllEntities(app);
			await app.waitFor(() => rowText(rootRow()).startsWith("Account"));
			await click(rootRow()?.querySelector<HTMLElement>(".fui-TreeItemLayout__main"));
			await app.waitFor(() => document.body.textContent?.includes("Entity set") === true);
			const facts = document.querySelector("dl")?.textContent ?? "";
			expect(facts).toContain("Display nameAccount");
			expect(facts).toContain("Logical nameaccount");
			expect(facts).toContain("Entity setaccounts");
			expect(document.body.textContent).toContain(
				"Changing it starts the query over for that entity. You can undo it.",
			);
			const picker = [
				...document.querySelectorAll<HTMLInputElement>('[role="combobox"]'),
			].find((c) => c.value === "Account");
			expect(picker).toBeTruthy();
			// A real click focuses the field; jsdom's click() doesn't
			await click(picker);
			picker?.focus();
			await app.waitFor(() => !!option("Contact"));
			await click(option("Contact"));
			await app.waitFor(() => !!alert());
			await click(alertButton("Cancel"));
			await flush(5);
			// Cancelled: the picker shows the query's entity again, and has focus back (review)
			expect(picker?.value).toBe("Account");
			await app.waitFor(() => document.activeElement === picker);
		},
		FLOW_TIMEOUT,
	);

	it(
		"an empty root changes at once, with no question and no toast",
		async () => {
			const app = await renderApp({
				launch: { fetchXml: "<fetch><entity name='account'/></fetch>" },
			});
			await chooseAllEntities(app);
			await app.waitFor(() => rowText(rootRow()).startsWith("Account"));
			await changeFromRow(app, "Contact");
			await app.waitFor(() => rowText(rootRow()).startsWith("Contact"));
			expect(alert()).toBeNull();
			expect(toasts().some((t) => t.includes("Changed the entity"))).toBe(false);
		},
		FLOW_TIMEOUT,
	);

	it(
		"a view goes back to New query after a change (decision 4)",
		async () => {
			const VIEW_ID = "11111111-2222-3333-4444-555555555555";
			const app = await renderApp({
				views: [
					{
						id: VIEW_ID,
						name: "Active accounts",
						entity: "account",
						type: "system" as const,
						fetchxml: accountQuery,
						layoutxml:
							"<grid name='resultset' object='1' jump='name' select='1' icon='1' preview='1'><row name='result' id='accountid'><cell name='name' width='300'/></row></grid>",
					},
				],
				launch: { viewRef: { id: VIEW_ID, entityLogicalName: "savedquery" } },
			});
			await chooseAllEntities(app);
			await app.waitFor(() => identity() === "Active accounts");
			await changeFromRow(app, "Contact");
			await app.waitFor(() => !!alert());
			await click(alertButton("Change entity"));
			await app.waitFor(() => identity() === "New query");
		},
		FLOW_TIMEOUT,
	);

	it(
		"the row's popover stays while the mouse moves across the tree (review)",
		async () => {
			const app = await renderApp({ launch: { fetchXml: accountQuery } });
			await chooseAllEntities(app);
			await app.waitFor(() => rowText(rootRow()).startsWith("Account"));
			rootRow()
				?.querySelector(".fui-TreeItemLayout")
				?.dispatchEvent(new MouseEvent("mouseover", { bubbles: true }));
			await flush(3);
			await click(
				rootRow()?.querySelector<HTMLElement>('button[aria-label="Change entity…"]'),
			);
			await app.waitFor(
				() => !!document.querySelector(".fui-PopoverSurface [role=combobox]"),
			);
			// From one child row to another, as a mouse crossing the tree does
			const rows = [...document.querySelectorAll<HTMLElement>('[role="treeitem"]')];
			rows[2].dispatchEvent(
				new MouseEvent("mouseout", { bubbles: true, relatedTarget: rows[3] }),
			);
			rootRow()?.dispatchEvent(
				new MouseEvent("mouseout", { bubbles: true, relatedTarget: rows[3] }),
			);
			await flush(5);
			expect(document.querySelector(".fui-PopoverSurface [role=combobox]")).toBeTruthy();
		},
		FLOW_TIMEOUT,
	);

	it(
		"focus goes to the new root after a change, and after a first pick (review)",
		async () => {
			const app = await renderApp({ launch: { fetchXml: accountQuery } });
			await chooseAllEntities(app);
			await app.waitFor(() => rowText(rootRow()).startsWith("Account"));
			await changeFromRow(app, "Contact");
			await app.waitFor(() => !!alert());
			await click(alertButton("Change entity"));
			await app.waitFor(() => rowText(rootRow()).startsWith("Contact"));
			await app.waitFor(() => document.activeElement === rootRow());
		},
		FLOW_TIMEOUT,
	);

	it(
		"a change confirmed from the Properties picker moves focus to the new root (review)",
		async () => {
			const app = await renderApp({ launch: { fetchXml: accountQuery } });
			await chooseAllEntities(app);
			await app.waitFor(() => rowText(rootRow()).startsWith("Account"));
			await click(rootRow()?.querySelector<HTMLElement>(".fui-TreeItemLayout__main"));
			await app.waitFor(() => document.body.textContent?.includes("Entity set") === true);
			const picker = [
				...document.querySelectorAll<HTMLInputElement>('[role="combobox"]'),
			].find((c) => c.value === "Account");
			expect(picker?.value).toBe("Account");
			await click(picker);
			picker?.focus();
			await app.waitFor(() => !!option("Contact"));
			await click(option("Contact"));
			await app.waitFor(() => !!alert());
			await click(alertButton("Change entity"));
			await app.waitFor(() => rowText(rootRow()).startsWith("Contact"));
			// Properties show the new root, so the picker the change started from is gone: focus goes to
			// the new root row rather than the page
			expect(picker?.isConnected).toBe(false);
			await app.waitFor(() => document.activeElement === rootRow());
		},
		FLOW_TIMEOUT,
	);
});
