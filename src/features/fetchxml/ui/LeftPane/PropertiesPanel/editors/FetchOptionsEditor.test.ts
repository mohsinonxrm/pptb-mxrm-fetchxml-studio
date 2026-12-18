/**
 * Query options (#285): a search, "Show advanced", advanced options that show because they're set,
 * and Retrieve all records disabled while Maximum rows (top) is set.
 */
import { act, createElement, useState } from "react";
import { afterEach, describe, expect, it } from "vitest";
import { PropertiesPanel } from "../../PropertiesPanel";
import { BuilderProvider } from "../../../../state/builderStore";
import { useBuilder, type BuilderContextValue } from "../../../../state/builderContext";
import { AnnouncerContext, type Announce } from "../../../../../../shared/feedback/useAnnouncer";
import { SEARCH_SETTLE_MS } from "./FetchOptionsEditor";
import {
	button,
	cleanup,
	click,
	flush,
	installHost,
	removeHost,
	render,
	typeInto,
} from "../../../../../../shared/testing/ui";

afterEach(() => {
	cleanup();
	removeHost();
});

let builder: BuilderContextValue;
let announced: string[] = [];
const announce: Announce = (message) => void announced.push(message);
/** Unmounts the panel and mounts it again, as another layout or the drawer closing does */
let remountPanel: () => void;
function Harness() {
	const b = useBuilder();
	builder = b;
	// Kept above the panel, as the app keeps it (AppShell)
	const [showAdvanced, setShowAdvanced] = useState(false);
	const [generation, setGeneration] = useState(0);
	remountPanel = () => setGeneration((g) => g + 1);
	return createElement(PropertiesPanel, {
		key: generation,
		selectedNode: b.selectedNode,
		fetchQuery: b.fetchQuery,
		onNodeUpdate: b.updateNode,
		showAdvancedOptions: showAdvanced,
		onShowAdvancedOptionsChange: setShowAdvanced,
	});
}

async function showQueryOptions(xml: string) {
	installHost();
	announced = [];
	await render(
		createElement(
			AnnouncerContext.Provider,
			{ value: announce },
			createElement(BuilderProvider, null, createElement(Harness)),
		),
	);
	await act(async () => builder.loadFetchXml(xml, { baseline: true }));
	await act(async () => builder.selectNode(builder.fetchQuery!.id));
	await flush(3);
}

const text = () => (document.body.textContent ?? "").replace(/\s+/g, " ");
const headings = () => [...document.querySelectorAll("h3")].map((h) => h.textContent?.trim());
const labelled = (label: string) => {
	const element = [...document.querySelectorAll("label")].find((l) =>
		l.textContent?.trim().startsWith(label),
	);
	const id = element?.getAttribute("for");
	return id ? (document.getElementById(id) as HTMLInputElement | null) : null;
};
const has = (label: string) => labelled(label) !== null;
const search = () => document.querySelector<HTMLInputElement>('input[aria-label="Find an option"]');
const SET_NOTE = "Advanced option, shown because it's set.";

describe("Query options (#285)", () => {
	it("hides advanced options until Show advanced is on", async () => {
		await showQueryOptions(`<fetch><entity name="account" /></fetch>`);
		expect(headings()).toEqual(["Results", "Paging", "Data source"]);
		for (const label of ["Maximum rows (top)", "Distinct rows", "Aggregate query"])
			expect(has(label), label).toBe(true);
		for (const label of ["Retrieve all records", "Page size (count)", "Read from"])
			expect(has(label), label).toBe(true);
		for (const label of ["Page number", "Paging cookie", "Late materialize", "No lock"])
			expect(has(label), label).toBe(false);
		expect(text()).toContain("8 advanced options hidden. Turn on Show advanced to see them.");

		await click(labelled("Show advanced"));
		expect(headings()).toEqual([
			"Results",
			"Paging",
			"Data source",
			"Performance",
			"Time zone",
		]);
		for (const label of [
			"Sort option sets by value",
			"Page number",
			"Paging cookie",
			"Late materialize",
			"Query hints (options)",
			"Aggregate row limit",
			"No lock (legacy)",
			"UTC offset (undocumented)",
		])
			expect(has(label), label).toBe(true);
		expect(text()).not.toContain("advanced options hidden");
	});

	it("shows an advanced option that is set, and says why", async () => {
		await showQueryOptions(
			`<fetch latematerialize="true" no-lock="true" utc-offset="60"><entity name="account" /></fetch>`,
		);
		expect(has("Late materialize")).toBe(true);
		expect(has("No lock (legacy)")).toBe(true);
		expect(has("UTC offset (undocumented)")).toBe(true);
		expect(has("Paging cookie")).toBe(false);
		expect(text().split(SET_NOTE).length - 1).toBe(3);
		expect(text()).toContain("5 advanced options hidden.");
		// With Show advanced on, the note isn't needed
		await click(labelled("Show advanced"));
		expect(text()).not.toContain(SET_NOTE);
	});

	it("keeps a cleared advanced option until another node is selected", async () => {
		await showQueryOptions(`<fetch latematerialize="true"><entity name="account" /></fetch>`);
		await click(labelled("Late materialize"));
		expect(builder.fetchQuery!.options.latematerialize).toBeUndefined();
		// Still there, so it can be turned back on; no longer set, so no note
		expect(has("Late materialize")).toBe(true);
		expect(text()).not.toContain(SET_NOTE);

		await act(async () => builder.selectNode(builder.fetchQuery!.entity.id));
		await flush(3);
		await act(async () => builder.selectNode(builder.fetchQuery!.id));
		await flush(3);
		expect(has("Late materialize")).toBe(false);
	});

	it("keeps Show advanced when the panel is mounted again", async () => {
		await showQueryOptions(`<fetch><entity name="account" /></fetch>`);
		await click(labelled("Show advanced"));
		await act(async () => remountPanel());
		await flush(3);
		expect(labelled("Show advanced")?.checked).toBe(true);
		expect(has("Paging cookie")).toBe(true);
	});

	it("ties the note to the option it's about", async () => {
		await showQueryOptions(`<fetch latematerialize="true"><entity name="account" /></fetch>`);
		const group = document.querySelector('[role="group"][aria-label="Late materialize"]');
		expect(group?.contains(labelled("Late materialize"))).toBe(true);
		const note = document.getElementById(group?.getAttribute("aria-describedby") ?? "");
		expect(note?.textContent).toBe(SET_NOTE);
	});

	it("keeps Show advanced while another node is selected", async () => {
		await showQueryOptions(`<fetch><entity name="account" /></fetch>`);
		await click(labelled("Show advanced"));
		await act(async () => builder.selectNode(builder.fetchQuery!.entity.id));
		await flush(3);
		expect(has("Show advanced")).toBe(false);
		await act(async () => builder.selectNode(builder.fetchQuery!.id));
		await flush(3);
		expect(labelled("Show advanced")?.checked).toBe(true);
		expect(has("Paging cookie")).toBe(true);
	});

	it("search finds advanced options, by label or FetchXML name", async () => {
		await showQueryOptions(`<fetch><entity name="account" /></fetch>`);
		await typeInto(search(), "cookie");
		expect(headings()).toEqual(["Paging"]);
		expect(has("Paging cookie")).toBe(true);
		expect(has("Page size (count)")).toBe(false);
		expect(text()).not.toContain("advanced options hidden");

		await typeInto(search(), "useraworderby");
		expect(has("Sort option sets by value")).toBe(true);
		await typeInto(search(), "ForceOrder");
		expect(has("Query hints (options)")).toBe(true);
	});

	it("says how many options a search shows, once typing pauses", async () => {
		await showQueryOptions(`<fetch><entity name="account" /></fetch>`);
		const wait = (ms: number) => act(async () => new Promise((r) => setTimeout(r, ms)));
		await typeInto(search(), "pag");
		await wait(SEARCH_SETTLE_MS / 2);
		await typeInto(search(), "paging");
		await wait(SEARCH_SETTLE_MS / 2);
		// Still typing: nothing yet
		expect(announced).toEqual([]);
		await wait(SEARCH_SETTLE_MS);
		expect(announced).toEqual(["4 options shown"]);
		await typeInto(search(), "zzz");
		await wait(SEARCH_SETTLE_MS + 100);
		expect(announced).toEqual(["4 options shown", 'No options match "zzz"']);
		// Clearing the search says nothing
		await typeInto(search(), "");
		await wait(SEARCH_SETTLE_MS + 100);
		expect(announced).toHaveLength(2);
	});

	it("finds an undocumented query hint the query sets", async () => {
		await showQueryOptions(`<fetch options="SomeOtherHint"><entity name="account" /></fetch>`);
		await typeInto(search(), "someother");
		expect(has("Query hints (options)")).toBe(true);
	});

	it("says when nothing matches, and Clear search brings them back", async () => {
		await showQueryOptions(`<fetch><entity name="account" /></fetch>`);
		await typeInto(search(), "zzz");
		expect(headings()).toEqual([]);
		expect(text()).toContain('No options match "zzz"');
		expect(text()).toContain("Try another word. The search includes advanced options.");
		await click(button("Clear search", document));
		expect(search()?.value).toBe("");
		expect(document.activeElement).toBe(search());
		expect(headings()).toEqual(["Results", "Paging", "Data source"]);
	});

	it("aggregate row limit is only for aggregate queries", async () => {
		await showQueryOptions(`<fetch><entity name="account" /></fetch>`);
		await click(labelled("Show advanced"));
		expect(labelled("Aggregate row limit")?.disabled).toBe(true);
		expect(text()).toContain("Only for aggregate queries.");
		await click(labelled("Aggregate query"));
		expect(labelled("Aggregate row limit")?.disabled).toBe(false);
		expect(text()).toContain("Leave empty for the 50,000-row default.");
	});
});

describe("Retrieve all records (#285)", () => {
	it("turns on, with its caution", async () => {
		await showQueryOptions(`<fetch><entity name="account" /></fetch>`);
		expect(builder.retrieveAllRecords).toBe(false);
		await click(labelled("Retrieve all records"));
		expect(builder.retrieveAllRecords).toBe(true);
		expect(text()).toContain(
			"Run loads every page, which can take a while on large entities. The Results tab shows progress and Stop.",
		);
	});

	it("is off and disabled with the reason while top is set, and comes back when it's cleared", async () => {
		await showQueryOptions(`<fetch><entity name="account" /></fetch>`);
		await click(labelled("Retrieve all records"));
		expect(builder.retrieveAllRecords).toBe(true);

		await act(async () => builder.updateNode(builder.fetchQuery!.id, { top: 100 }));
		await flush(3);
		const sw = labelled("Retrieve all records")!;
		expect(sw.disabled).toBe(true);
		expect(sw.checked).toBe(false);
		const field = sw.closest(".fui-Field");
		expect(field?.textContent).toContain("Not available with Maximum rows (top).");
		// The stored value is kept
		expect(builder.retrieveAllRecords).toBe(true);

		await act(async () => builder.updateNode(builder.fetchQuery!.id, { top: undefined }));
		await flush(3);
		expect(labelled("Retrieve all records")?.disabled).toBe(false);
		expect(labelled("Retrieve all records")?.checked).toBe(true);
	});
});
