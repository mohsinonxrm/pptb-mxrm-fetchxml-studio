/**
 * The Properties header in the whole tool (#284, design D): the node's name as the pane's heading,
 * its errors, the path to it, whose parts select those nodes, and its menu, which does what the
 * node's row menu does. In the narrow layout's drawer, whose title names the node, only the path.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { renderApp, type AppHarness } from "../shared/testing/app";
import { button, cleanup, click, menuItemLabel, removeHost, toasts } from "../shared/testing/ui";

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

const originalWidth = window.innerWidth;
afterEach(() => {
	cleanup();
	removeHost();
	Object.defineProperty(window, "innerWidth", { configurable: true, value: originalWidth });
});

const FLOW_TIMEOUT = 120000;
const QUERY =
	"<fetch count='50'><entity name='account'><attribute name='name'/>" +
	"<filter type='and'><condition attribute='statecode' operator='eq' value='0'/>" +
	"<condition attribute='' operator='eq'/></filter></entity></fetch>";

const rows = () => [...document.querySelectorAll<HTMLElement>('[role="treeitem"]')];
const rowOf = (text: string) =>
	rows().find(
		(r) =>
			r
				.querySelector(":scope > .fui-TreeItemLayout .fui-TreeItemLayout__main")
				?.textContent?.trim() === text,
	);
const select = (text: string) =>
	click(rowOf(text)?.querySelector<HTMLElement>(":scope > .fui-TreeItemLayout"));
const headings = () => [...document.querySelectorAll("h2")].map((h) => h.textContent?.trim());
const path = () =>
	[...document.querySelectorAll('nav[aria-label="Path to this node"] button')].map((b) =>
		b.textContent?.trim(),
	);
const crumb = (text: string) =>
	[...document.querySelectorAll<HTMLElement>('nav[aria-label="Path to this node"] button')].find(
		(b) => b.textContent?.trim() === text,
	);

async function launch(): Promise<AppHarness> {
	const app = await renderApp({ launch: { fetchXml: QUERY } });
	await app.waitFor(() => !!rowOf("Account Name"));
	const gotIt = button("Got it", document);
	if (gotIt) await click(gotIt);
	await app.waitFor(() => !document.querySelector('[role="dialog"][aria-modal="true"]'));
	if (rowOf("All of these (and)")?.getAttribute("aria-expanded") === "false")
		await click(
			rowOf("All of these (and)")?.querySelector<HTMLElement>(
				".fui-TreeItemLayout__expandIcon",
			),
		);
	await app.waitFor(() => !!rowOf("Status equals Active"));
	return app;
}

describe("the Properties header (#284)", () => {
	it(
		"names the node, shows its path and errors, and the path selects",
		async () => {
			const app = await launch();
			await select("Status equals Active");
			await app.waitFor(() => headings().includes("Condition · Status"));
			expect(headings()).not.toContain("Properties");
			expect(path()).toEqual(["Query", "Account", "Filter (and)", "Status"]);
			const badges = () =>
				[...document.querySelectorAll("h2")]
					.flatMap((h) => [...(h.parentElement?.querySelectorAll(".fui-Badge") ?? [])])
					.map((b) => b.textContent);
			expect(badges()).toEqual([]);

			await select("(no attribute) eq");
			await app.waitFor(() => headings().includes("Condition · (no attribute)"));
			// No attribute, and so no value either: both are said in Properties too
			expect(badges()).toEqual(["2 errors"]);
			const messages = [
				...document.querySelectorAll("[data-properties-of] .fui-Field__validationMessage"),
			].map((m) => m.textContent);
			expect(messages).toHaveLength(2);
			expect(messages.join(" ")).toContain("needs a value");

			await click(crumb("Filter (and)"));
			await app.waitFor(() => headings().includes("Filter (and)"));
			expect(rowOf("All of these (and)")?.getAttribute("aria-selected")).toBe("true");
			// The current one isn't a way to go anywhere
			await click(crumb("Filter (and)"));
			expect(headings()).toContain("Filter (and)");
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"its menu has the row's own commands, and Delete with Undo",
		async () => {
			const app = await launch();
			await select("Status equals Active");
			await app.waitFor(() => headings().includes("Condition · Status"));
			const more = document.querySelector<HTMLElement>(
				'button[aria-label="More actions for this condition"]',
			);
			expect(more).not.toBeNull();
			await click(more);
			const items = () =>
				[...document.querySelectorAll<HTMLElement>('[role="menuitem"]')].map(menuItemLabel);
			await app.waitFor(() => items().length > 0);
			expect(items()).toEqual(["Duplicate", "Copy FetchXML for this node", "Delete"]);
			await click(
				[...document.querySelectorAll<HTMLElement>('[role="menuitem"]')].find(
					(i) => menuItemLabel(i) === "Delete",
				),
			);
			await app.waitFor(() => !rowOf("Status equals Active"));
			await app.waitFor(() =>
				toasts().some((t) => t.includes('Deleted "Status equals Active"')),
			);
			// Undo brings it back
			const undo = [...document.querySelectorAll<HTMLElement>(".fui-Toast button")].find(
				(b) => b.textContent?.trim() === "Undo",
			);
			await click(undo);
			await app.waitFor(() => !!rowOf("Status equals Active"));
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"in the drawer: the drawer's title names the node, and the path is under it",
		async () => {
			Object.defineProperty(window, "innerWidth", { configurable: true, value: 900 });
			const app = await launch();
			await select("Status equals Active");
			const bar = () =>
				document.querySelector<HTMLElement>('[role="region"][aria-label="Selected node"]');
			await app.waitFor(() => !!bar()?.textContent?.includes("Condition · Status"));
			await click(button("Edit properties", bar() ?? undefined));
			const drawer = () =>
				document.querySelector<HTMLElement>(
					'[aria-label="Properties: Condition · Status"]',
				);
			await app.waitFor(() => !!drawer());
			expect(path()).toEqual(["Query", "Account", "Filter (and)", "Status"]);
			// The drawer's title is the heading: no second one inside
			expect(drawer()!.querySelectorAll("h2")).toHaveLength(1);
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"each picker is named by its field's label",
		async () => {
			const app = await launch();
			await select("Status equals Active");
			await app.waitFor(() => headings().includes("Condition · Status"));
			/** A combobox's name, as a screen reader gets it: aria-labelledby, else its <label for> */
			const nameOf = (c: Element) => {
				const ids = (c.getAttribute("aria-labelledby") ?? "").split(/\s+/).filter(Boolean);
				const text = (el: Element | null) => el?.textContent?.split("*").join("").trim();
				return ids.length
					? ids.map((id) => text(document.getElementById(id))).join(" ")
					: text(document.querySelector(`label[for="${c.id}"]`));
			};
			const names = [
				...document.querySelectorAll("[data-properties-of] [role='combobox']"),
			].map(nameOf);
			expect(names).toEqual(expect.arrayContaining(["Attribute", "Operator", "Value"]));
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);
});
