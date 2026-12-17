/**
 * The tree says whether it's on screen (#283 review), so the tree toolbar's tree commands can say
 * they're unavailable while the tree's error boundary shows its fallback instead.
 */
import { createElement } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { cleanup, render } from "../../../../shared/testing/ui";
import { PaneErrorBoundary } from "../../../../shared/components/ErrorBoundary";
import { TreeView } from "./TreeView";
import { parseFetchXml } from "../../model/fetchxmlParser";
import type { FetchNode } from "../../model/nodes";

afterEach(() => {
	cleanup();
	vi.restoreAllMocks();
});

const QUERY = parseFetchXml(
	`<fetch><entity name="account"><attribute name="name" /></entity></fetch>`,
).fetchNode!;

const show = (fetchQuery: FetchNode, onShownChange: (shown: boolean) => void) =>
	render(
		createElement(PaneErrorBoundary, {
			where: "Query tree",
			title: "The query tree couldn't be shown",
			resetKey: 1,
			children: createElement(TreeView, {
				fetchQuery,
				selectedNodeId: null,
				onNodeSelect: () => {},
				onAddAttribute: () => {},
				onAddAllAttributes: () => {},
				onAddOrder: () => {},
				onAddFilter: () => {},
				onAddSubfilter: () => {},
				onAddCondition: () => {},
				onAddLinkEntity: () => {},
				onRemoveNode: () => {},
				onFilterOnAttribute: () => {},
				onOrderByAttribute: () => {},
				onDuplicateNode: () => {},
				onCopyNode: () => {},
				onUpdateAttributes: () => {},
				onShownChange,
			}),
		}),
	);

describe("TreeView: on screen or not (#283)", () => {
	it("says it's shown, and that it's gone once its error boundary takes over", async () => {
		const onShownChange = vi.fn();
		await show(QUERY, onShownChange);
		expect(onShownChange).toHaveBeenLastCalledWith(true);

		// A tree that can't render: the boundary's fallback replaces it
		vi.spyOn(console, "error").mockImplementation(() => {});
		const broken = {
			...QUERY,
			entity: { ...QUERY.entity, attributes: null },
		} as unknown as FetchNode;
		await show(broken, onShownChange);
		expect(document.body.textContent).toContain("The query tree couldn't be shown");
		expect(onShownChange).toHaveBeenLastCalledWith(false);
	});
});
