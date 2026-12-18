/**
 * Focus after an add, when something else changes the tree before the new node's field is ready (#282):
 * the move is cancelled, even with no key, pointer or menu involved. The rest of useTreeActions is in
 * treeMenuFlows.test.ts.
 */
import { act, createElement } from "react";
import { afterEach, describe, expect, it } from "vitest";
import { cleanup, render } from "../../shared/testing/ui";
import { BuilderProvider } from "../../features/fetchxml/state/builderStore";
import { useBuilder, type BuilderContextValue } from "../../features/fetchxml/state/builderContext";
import type { TreeLabels } from "../../features/fetchxml/model/displaySettings";
import { useTreeActions, type TreeActions } from "./useTreeActions";

afterEach(() => cleanup());

let builder: BuilderContextValue;
let actions: TreeActions;
let loading = true;
let labels: TreeLabels = "display";
const titles: string[] = [];
let redraw = () => {};
/** The selected node's editor, with its field loading until the test says so */
function Probe() {
	builder = useBuilder();
	actions = useTreeActions({
		builder,
		changeWithUndo: (title, change) => {
			titles.push(title);
			change();
		},
		revealProperties: () => {},
		labels,
	});
	redraw = () => builder.selectNode(builder.selectedNodeId!);
	return createElement(
		"div",
		{ "data-properties-of": builder.selectedNodeId },
		createElement(
			"div",
			{ "data-first-field": "" },
			createElement("input", { disabled: loading, "aria-busy": loading || undefined }),
		),
	);
}
const run = (fn: () => void) => act(async () => fn());
const wait = (ms: number) => act(() => new Promise<void>((resolve) => setTimeout(resolve, ms)));
const field = () => document.querySelector("[data-first-field] input");

async function addWhileLoading() {
	loading = true;
	await render(createElement(BuilderProvider, null, createElement(Probe)));
	await run(() =>
		builder.loadFetchXml("<fetch><entity name='account'><filter/></entity></fetch>"),
	);
	await run(() => actions.add.onAddCondition(builder.fetchQuery!.entity.filters[0].id));
	await wait(300);
	expect(document.activeElement).toBe(document.body);
}
const loaded = async () => {
	loading = false;
	await run(redraw);
	await wait(400);
};

describe("focus after an add", () => {
	it("goes to the field once it has loaded", async () => {
		await addWhileLoading();
		await loaded();
		expect(document.activeElement).toBe(field());
	});

	it("is cancelled by any other change to the tree meanwhile", async () => {
		await addWhileLoading();
		await run(() =>
			builder.updateNode(builder.fetchQuery!.entity.filters[0].id, { conjunction: "or" }),
		);
		await loaded();
		expect(document.activeElement).toBe(document.body);
	});
});

describe("what the toasts call a node (#442)", () => {
	it.each([
		["display", "All of these (and)"],
		["logical", "filter (and)"],
	] as const)("with %s names, a filter is %s as in its row", async (mode, name) => {
		labels = mode;
		titles.length = 0;
		await render(createElement(BuilderProvider, null, createElement(Probe)));
		await run(() =>
			builder.loadFetchXml(
				"<fetch><entity name='account'><attribute name='name'/><filter/></entity></fetch>",
			),
		);
		await run(() => actions.add.onAddCondition(builder.fetchQuery!.entity.filters[0].id));
		await run(() =>
			actions.add.onFilterOnAttribute(builder.fetchQuery!.entity.attributes[0].id),
		);
		expect(titles).toEqual([`Added condition to "${name}"`, `Added condition to "${name}"`]);
		labels = "display";
	});
});
