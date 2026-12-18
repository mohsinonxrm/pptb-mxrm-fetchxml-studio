/**
 * The row's commands slot (#439): Fluent reads `visible` and `onVisibilityChange` for its state, and
 * they don't reach the page. React warns about such a prop once per module, so this file has
 * nothing else in it: its one test is the first to render a row and to show its commands.
 */
import { act, createElement } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { TreeView } from "./TreeView";
import { parseFetchXml } from "../../model/fetchxmlParser";
import type { AttributeMetadata, EntityMetadata } from "../../api/pptbClient";
import { metadataCache } from "../../state/cache";
import { cleanup, flush, render } from "../../../../shared/testing/ui";

const text = (label: string) => ({ UserLocalizedLabel: { Label: label } });
const METADATA = new Map<string, Map<string, AttributeMetadata>>([
	[
		"account",
		new Map([
			[
				"name",
				{
					LogicalName: "name",
					SchemaName: "Name",
					DisplayName: text("Account Name"),
					AttributeType: "String",
					MetadataId: "name",
				} as AttributeMetadata,
			],
		]),
	],
]);

beforeEach(() => {
	(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
	Element.prototype.scrollIntoView = () => {};
	metadataCache.clear();
	metadataCache.setAllEntityMetadata([
		{
			LogicalName: "account",
			SchemaName: "Account",
			DisplayName: text("Account"),
			EntitySetName: "accounts",
			PrimaryIdAttribute: "accountid",
			PrimaryNameAttribute: "name",
			MetadataId: "account",
			ObjectTypeCode: 1,
		} as EntityMetadata,
	]);
});

afterEach(() => {
	cleanup();
	metadataCache.clear();
	vi.restoreAllMocks();
});

describe("the tree row's commands (#439)", () => {
	it("keep their state props off the page, with no React warning about them", async () => {
		const errors = vi.spyOn(console, "error");
		const noop = () => {};
		await render(
			createElement(TreeView, {
				fetchQuery: parseFetchXml(
					`<fetch><entity name="account"><attribute name="name" /></entity></fetch>`,
				).fetchNode!,
				attributeMetadata: METADATA,
				labels: "display",
				selectedNodeId: null,
				onNodeSelect: noop,
				onAddAttribute: noop,
				onAddAllAttributes: noop,
				onAddOrder: noop,
				onAddFilter: noop,
				onAddSubfilter: noop,
				onAddCondition: noop,
				onAddLinkEntity: noop,
				onRemoveNode: noop,
				onFilterOnAttribute: noop,
				onOrderByAttribute: noop,
				onDuplicateNode: noop,
				onCopyNode: noop,
				onUpdateAttributes: noop,
			}),
		);
		await flush();
		// Each row has its commands; show them on one, as the pointer and focus do
		const item = [...document.querySelectorAll<HTMLElement>('[role="treeitem"]')].at(-1)!;
		await act(async () => {
			item.dispatchEvent(new MouseEvent("mouseover", { bubbles: true }));
			item.focus();
		});
		await flush();
		const slots = document.querySelectorAll(".fui-TreeItemLayout__actions");
		expect(slots.length).toBeGreaterThan(0);
		expect(item.querySelector(":scope > .fui-TreeItemLayout .actions")).not.toBeNull();
		for (const slot of slots) {
			expect(slot.hasAttribute("visible")).toBe(false);
			expect(slot.getAttribute("role")).toBe("toolbar");
		}
		const warnings = errors.mock.calls.map((call) => call.map(String).join(" "));
		expect(warnings.filter((w) => /visible|onVisibilityChange/i.test(w))).toEqual([]);
	});
});
