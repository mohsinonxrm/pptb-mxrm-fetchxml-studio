/**
 * The results grid's column filter tags read a condition as the tree does (#284): "Account Name
 * contains b" for a Contains filter, not the pattern %b%.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { renderApp } from "../shared/testing/app";
import { button, cleanup, click, removeHost, typeInto } from "../shared/testing/ui";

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

const QUERY = "<fetch count='50'><entity name='account'><attribute name='name'/></entity></fetch>";

describe("column filter tags (#284)", () => {
	it("a Contains filter reads its text, without the wildcards", async () => {
		const app = await renderApp({ launch: { fetchXml: QUERY } });
		await app.waitFor(() => !!document.querySelector('[role="treeitem"]'));
		const gotIt = button("Got it", document);
		if (gotIt) await click(gotIt);
		await app.waitFor(() => !document.querySelector('[role="dialog"][aria-modal="true"]'));
		await click(button("Run", document));
		await app.waitFor(() => /Rows: \d/.test(app.status()));
		const header = [...document.querySelectorAll<HTMLElement>('[role="columnheader"]')].find(
			(h) => h.textContent?.trim() === "Account Name",
		);
		await click(header?.querySelector("button") ?? header);
		const item = (label: string) =>
			[...document.querySelectorAll<HTMLElement>('[role="menuitem"]')].find(
				(i) => i.textContent?.trim() === label,
			);
		await app.waitFor(() => !!item("Filter by…"));
		await click(item("Filter by…"));
		const surface = () =>
			[...document.querySelectorAll<HTMLElement>('[role="dialog"]')].find((d) =>
				d.textContent?.includes("Filter by Account Name"),
			);
		const operator = () => surface()?.querySelector<HTMLElement>('[role="combobox"]');
		await app.waitFor(() => !!operator());
		await click(operator());
		const option = () =>
			[...document.querySelectorAll<HTMLElement>('[role="option"]')].find(
				(o) => o.textContent === "Contains",
			);
		await app.waitFor(() => !!option());
		await click(option());
		const text = () =>
			[...(surface()?.querySelectorAll<HTMLInputElement>("input") ?? [])].find(
				(i) => i.type === "text" && i.getAttribute("role") !== "combobox",
			);
		await app.waitFor(() => !!text());
		await typeInto(text(), "b");
		await click(button("Apply", surface()!));
		const tag = () =>
			document.querySelector('[aria-label^="Remove filter:"]')?.getAttribute("aria-label");
		await app.waitFor(() => !!tag());
		expect(tag()).toBe("Remove filter: Account Name contains b");
		app.expectClean();
	}, 120000);
});
