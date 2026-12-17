/**
 * The tree toolbar (#192, #283): Add, Delete, Undo, Redo and More, in that order. Undo and Redo are
 * icon-only, named by the step and the key ("Undo: Delete filter (Ctrl+Z)"), focusable with a reason
 * when there's nothing to undo or redo. Add lists the selected node's add items, Delete says why it
 * can't delete the query or the root entity, More holds Expand all, Collapse all and Change entity…,
 * and in a narrow pane Redo then Undo move into More.
 */
import { act, createElement } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { cleanup, click, flush, render, stubOverflowWidths } from "../../../../shared/testing/ui";
import { TreeToolbar, type TreeToolbarProps, type TreeToolbarTree } from "./TreeToolbar";
import { parseFetchXml } from "../../model/fetchxmlParser";
import type { TreeRowNode } from "../../model/treeLabels";

afterEach(() => cleanup());

const QUERY = parseFetchXml(
	`<fetch><entity name="account"><attribute name="name" /><filter><condition attribute="statecode" operator="eq" value="0" /></filter><link-entity name="contact" from="parentcustomerid" to="accountid" link-type="exists" /><link-entity name="task" from="regardingobjectid" to="accountid"><all-attributes /></link-entity></entity></fetch>`,
).fetchNode!;
const ROOT = QUERY.entity;
const ATTRIBUTE = ROOT.attributes[0];
const FILTER = ROOT.filters[0];
const CONDITION = FILTER.conditions[0];
const EXISTS_LINK = ROOT.links[0];
const ALL_ATTRIBUTES = ROOT.links[1].allAttributes!;
const NOTHING_TO_ADD =
	"Nothing can be added to the query or to All attributes. Select another item";

const treeWith = (selectedNode: TreeRowNode | null, treeShown = true): TreeToolbarTree => ({
	fetchQuery: QUERY,
	selectedNode,
	treeShown,
	actions: {
		onAddAttribute: vi.fn(),
		onAddAllAttributes: vi.fn(),
		onAddOrder: vi.fn(),
		onAddFilter: vi.fn(),
		onAddSubfilter: vi.fn(),
		onAddCondition: vi.fn(),
		onAddLinkEntity: vi.fn(),
		onSelectAttributes: vi.fn(),
		onChangeEntity: vi.fn(),
		onFilterOnAttribute: vi.fn(),
		onOrderByAttribute: vi.fn(),
		onDuplicate: vi.fn(),
		onCopyFetchXml: vi.fn(),
		onDelete: vi.fn(),
	},
	onExpandAll: vi.fn(),
	onCollapseAll: vi.fn(),
});

const show = (props: Partial<TreeToolbarProps> = {}) => {
	const all: TreeToolbarProps = {
		hasQuery: true,
		canUndo: false,
		canRedo: false,
		undoLabel: null,
		redoLabel: null,
		onUndo: vi.fn(),
		onRedo: vi.fn(),
		tree: treeWith(ROOT),
		...props,
	};
	return render(createElement(TreeToolbar, all)).then(() => all);
};
const toolbar = () => document.querySelector<HTMLElement>('[role="toolbar"]');
/** The commands, not the menu buttons (Add, and the More button the toolbar keeps for overflow) */
const buttons = () => [
	...(toolbar()?.querySelectorAll<HTMLButtonElement>("button:not([aria-haspopup])") ?? []),
];
const named = (start: string) =>
	buttons().find((b) => b.getAttribute("aria-label")?.startsWith(start));
const addButton = () =>
	[...(toolbar()?.querySelectorAll<HTMLButtonElement>("button") ?? [])].find(
		(b) => b.textContent?.trim() === "Add",
	);
const more = () =>
	toolbar()?.querySelector<HTMLButtonElement>('button[aria-label="More tree commands"]');
/** The open menus, outermost first */
const menus = () => [...document.querySelectorAll<HTMLElement>('[role="menu"]')];
const itemsOf = (menu: HTMLElement | undefined) => [
	...(menu?.querySelectorAll<HTMLElement>('[role^="menuitem"]') ?? []),
];
const textsOf = (menu: HTMLElement | undefined) => itemsOf(menu).map((i) => i.textContent?.trim());
const describedBy = (element: Element | undefined) =>
	element
		?.getAttribute("aria-describedby")
		?.split(/\s+/)
		.map((id) => document.getElementById(id)?.textContent?.trim())
		.join(" ");
const overflowed = (element: Element | undefined | null) =>
	!!element?.closest("[data-overflowing]");

describe("TreeToolbar", () => {
	it("is a toolbar named for the tree: Add, Delete, Undo, Redo, then More", async () => {
		await show();
		expect(toolbar()?.getAttribute("aria-label")).toBe("Query tree commands");
		expect(buttons().map((b) => b.getAttribute("aria-label"))).toEqual([
			"Delete: The root entity can't be deleted. Use Change entity… instead",
			"Undo: Nothing to undo",
			"Redo: Nothing to redo",
		]);
		const all = [...(toolbar()?.querySelectorAll<HTMLButtonElement>("button") ?? [])];
		expect(
			all.map((b) => b.getAttribute("aria-label")?.split(":")[0] ?? b.textContent?.trim()),
		).toEqual(["Add", "Delete", "Undo", "Redo", "More tree commands"]);
	});

	it("with nothing to undo or redo, the buttons stay focusable and do nothing", async () => {
		const props = await show();
		const undo = named("Undo")!;
		expect(undo.getAttribute("aria-disabled")).toBe("true");
		expect(undo.disabled).toBe(false);
		// No key to advertise while it does nothing
		expect(undo.hasAttribute("aria-keyshortcuts")).toBe(false);
		await click(undo);
		await click(named("Redo"));
		expect(props.onUndo).not.toHaveBeenCalled();
		expect(props.onRedo).not.toHaveBeenCalled();
	});

	it("names the step and the key, and runs it", async () => {
		const props = await show({
			canUndo: true,
			canRedo: true,
			undoLabel: "Delete filter",
			redoLabel: "Add condition",
		});
		const undo = named("Undo")!;
		const redo = named("Redo")!;
		expect(undo.getAttribute("aria-label")).toBe("Undo: Delete filter (Ctrl+Z)");
		expect(redo.getAttribute("aria-label")).toBe("Redo: Add condition (Ctrl+Y)");
		expect(undo.getAttribute("aria-keyshortcuts")).toBe("Control+Z");
		expect(redo.getAttribute("aria-keyshortcuts")).toBe("Control+Y Control+Shift+Z");
		expect(undo.getAttribute("aria-disabled")).not.toBe("true");
		await click(undo);
		await click(redo);
		expect(props.onUndo).toHaveBeenCalledOnce();
		expect(props.onRedo).toHaveBeenCalledOnce();
	});

	it("is hidden before there's a query, unless there's a step to undo or redo", async () => {
		await show({ hasQuery: false, tree: undefined });
		expect(toolbar()).toBeNull();
		cleanup();
		// Room for every command, so More shows only for what it always holds
		stubOverflowWidths({ container: 1000 });
		await show({ hasQuery: false, tree: undefined, canRedo: true, redoLabel: "Change entity" });
		expect(named("Redo")?.getAttribute("aria-label")).toBe("Redo: Change entity (Ctrl+Y)");
		// Add and Delete wait for an entity; More has no tree to act on
		expect(named("Delete")?.getAttribute("aria-label")).toBe("Delete: Choose an entity first");
		expect(addButton()?.getAttribute("aria-disabled")).toBe("true");
		expect(describedBy(addButton())).toBe("Choose an entity first");
		expect(more()).toBeNull();
		cleanup();
		await show({ hasQuery: false, tree: undefined, canUndo: true, undoLabel: "Parse to tree" });
		expect(named("Undo")?.getAttribute("aria-label")).toBe("Undo: Parse to tree (Ctrl+Z)");
	});
});

describe("TreeToolbar: Add (#283)", () => {
	it("lists the selected entity's add items, and runs them on it", async () => {
		const props = await show();
		const add = addButton();
		expect(add?.getAttribute("aria-disabled")).not.toBe("true");
		await click(add);
		expect(textsOf(menus()[0])).toEqual([
			"All attributes",
			"Select attributes…",
			"Blank attribute",
			"Order by",
			"Condition (in the existing filter)",
			"Link-entity",
		]);
		// The root already has a filter: a condition goes into it (#282)
		const condition = itemsOf(menus()[0]).find((i) => i.textContent?.startsWith("Condition"));
		expect(condition?.getAttribute("aria-disabled")).not.toBe("true");
		await click(condition);
		expect(props.tree!.actions.onAddCondition).toHaveBeenCalledWith(FILTER.id);
		await click(addButton());
		await click(itemsOf(menus()[0]).find((i) => i.textContent?.trim() === "Order by"));
		expect(props.tree!.actions.onAddOrder).toHaveBeenCalledWith(ROOT.id);
	});

	it("lists a filter's add items", async () => {
		const props = await show({ tree: treeWith(FILTER) });
		await click(addButton());
		expect(textsOf(menus()[0])).toEqual([
			"Condition",
			"Sub-filter",
			"Link-entity (any/not any/all)",
		]);
		await click(itemsOf(menus()[0])[0]);
		expect(props.tree!.actions.onAddCondition).toHaveBeenCalledWith(FILTER.id);
	});

	it("a link-entity that returns nothing keeps its items, each saying why it can't", async () => {
		await show({ tree: treeWith(EXISTS_LINK) });
		await click(addButton());
		const items = itemsOf(menus()[0]);
		expect(items.map((i) => i.getAttribute("aria-disabled") === "true")).toEqual([
			true,
			true,
			true,
			true,
			false,
			false,
		]);
	});

	it("on a condition or an attribute, adds beside it, into what holds it (#282)", async () => {
		const props = await show({ tree: treeWith(CONDITION) });
		await click(addButton());
		expect(menus()[0].textContent).toContain("Add to this filter");
		expect(textsOf(menus()[0])).toEqual(["Add condition", "Sub-filter"]);
		await click(itemsOf(menus()[0])[0]);
		expect(props.tree!.actions.onAddCondition).toHaveBeenCalledWith(FILTER.id);
		cleanup();

		const onAttribute = await show({ tree: treeWith(ATTRIBUTE) });
		await click(addButton());
		// Not Duplicate or Copy: they add nothing new to it, and are in the row's menu
		expect(textsOf(menus()[0])).toEqual([
			"Add attribute",
			"Filter on this attribute",
			"Order by this attribute",
		]);
		await click(itemsOf(menus()[0])[0]);
		expect(onAttribute.tree!.actions.onAddAttribute).toHaveBeenCalledWith(ROOT.id);
	});

	it.each([
		["all attributes", ALL_ATTRIBUTES, NOTHING_TO_ADD],
		["the query", QUERY, NOTHING_TO_ADD],
		["nothing", null, "Select an item in the tree to add to it"],
	] as const)("is disabled with its reason on %s", async (_, node, reason) => {
		await show({ tree: treeWith(node) });
		const add = addButton();
		expect(add?.getAttribute("aria-disabled")).toBe("true");
		expect(add?.hasAttribute("disabled")).toBe(false);
		expect(describedBy(add)).toBe(reason);
		await click(add);
		expect(menus()).toEqual([]);
	});
});

describe("TreeToolbar: Delete (#283)", () => {
	it("is icon-only and danger, and deletes the selected node as its row does", async () => {
		const props = await show({ tree: treeWith(CONDITION) });
		const del = named("Delete")!;
		expect(del.getAttribute("aria-label")).toBe("Delete");
		expect(del.textContent?.trim()).toBe("");
		expect(getComputedStyle(del).color).toMatch(/colorStatusDangerForeground1/);
		expect(del.getAttribute("aria-disabled")).not.toBe("true");
		await click(del);
		expect(props.tree!.actions.onDelete).toHaveBeenCalledWith({
			id: CONDITION.id,
			descendants: 0,
		});
	});

	it("passes a filter's items on, for the toast to count (#282)", async () => {
		const props = await show({ tree: treeWith(FILTER) });
		await click(named("Delete"));
		expect(props.tree!.actions.onDelete).toHaveBeenCalledWith({
			id: FILTER.id,
			descendants: 1,
		});
	});

	it.each([
		["the root entity", ROOT, "The root entity can't be deleted. Use Change entity… instead"],
		["the query", QUERY, "The query can't be deleted. Use New instead"],
		["nothing", null, "Select an item in the tree to delete it"],
	] as const)("is disabled with its reason on %s", async (_, node, reason) => {
		const props = await show({ tree: treeWith(node) });
		const del = named("Delete")!;
		expect(del.getAttribute("aria-label")).toBe(`Delete: ${reason}`);
		expect(del.getAttribute("aria-disabled")).toBe("true");
		expect(del.disabled).toBe(false);
		await click(del);
		expect(props.tree!.actions.onDelete).not.toHaveBeenCalled();
	});
});

describe("TreeToolbar: More (#283)", () => {
	it("holds Expand all, Collapse all and Change entity…", async () => {
		// Room for every command: More holds only these
		stubOverflowWidths({ container: 1000 });
		const props = await show();
		await click(more());
		expect(textsOf(menus()[0])).toEqual(["Expand all", "Collapse all", "Change entity…"]);
		await click(itemsOf(menus()[0])[0]);
		expect(props.tree!.onExpandAll).toHaveBeenCalledOnce();
		await click(more());
		await click(itemsOf(menus()[0])[1]);
		expect(props.tree!.onCollapseAll).toHaveBeenCalledOnce();
		await click(more());
		const change = itemsOf(menus()[0])[2];
		expect(change.getAttribute("aria-haspopup")).toBe("dialog");
		vi.useFakeTimers();
		try {
			await click(change);
			// After More's menu has handed focus back, so the popover keeps its own
			expect(props.tree!.actions.onChangeEntity).not.toHaveBeenCalled();
			await act(async () => vi.runAllTimers());
		} finally {
			vi.useRealTimers();
		}
		expect(props.tree!.actions.onChangeEntity).toHaveBeenCalledOnce();
	});
});

describe("TreeToolbar: a narrow pane (#283)", () => {
	// Every command 80 px, More 40 px, a divider 24 px; the small toolbar keeps 16 px free
	const BAR = 16 + 4 * 80 + 24 + 40;

	it("moves Redo, then Undo, into More, where they still work", async () => {
		const widths = stubOverflowWidths({ container: BAR });
		const props = await show({
			canUndo: true,
			canRedo: true,
			undoLabel: "Delete filter",
			redoLabel: "Add condition",
		});
		expect(overflowed(named("Undo"))).toBe(false);
		expect(overflowed(named("Redo"))).toBe(false);

		await widths.resize({ container: BAR - 40 });
		expect(overflowed(named("Redo"))).toBe(true);
		expect(overflowed(named("Undo"))).toBe(false);
		expect(overflowed(named("Delete"))).toBe(false);

		await widths.resize({ container: BAR - 120 });
		expect(overflowed(named("Redo"))).toBe(true);
		expect(overflowed(named("Undo"))).toBe(true);
		expect(overflowed(addButton())).toBe(false);
		expect(overflowed(named("Delete"))).toBe(false);

		await click(more());
		expect(textsOf(menus()[0])).toEqual([
			"Undo: Delete filter (Ctrl+Z)",
			"Redo: Add condition (Ctrl+Y)",
			"Expand all",
			"Collapse all",
			"Change entity…",
		]);
		await click(itemsOf(menus()[0])[0]);
		expect(props.onUndo).toHaveBeenCalledOnce();
		await click(more());
		await click(itemsOf(menus()[0])[1]);
		expect(props.onRedo).toHaveBeenCalledOnce();
		await flush();
	});

	it("moves Delete, then Add, into More: Delete in the danger colour, Add with its items", async () => {
		const widths = stubOverflowWidths({ container: BAR });
		const props = await show({ tree: treeWith(FILTER) });
		// Room for More only: every command is in it
		await widths.resize({ container: 16 + 40 });
		expect(overflowed(named("Delete"))).toBe(true);
		expect(overflowed(addButton())).toBe(true);
		await click(more());
		const items = itemsOf(menus()[0]);
		expect(textsOf(menus()[0]).slice(0, 4)).toEqual(["Add", "Delete", "Undo", "Redo"]);
		// Delete keeps the danger colour (the bar's danger class) and runs the row's delete
		const del = items[1];
		expect(del.getAttribute("aria-disabled")).not.toBe("true");
		const danger = /colorStatusDangerForeground1/;
		expect(getComputedStyle(del).color).toMatch(danger);
		expect(getComputedStyle(items[0]).color).not.toMatch(danger);
		// Add is a submenu with the filter's items
		expect(items[0].getAttribute("aria-haspopup")).toBe("menu");
		await click(items[0]);
		expect(textsOf(menus()[1])).toEqual([
			"Condition",
			"Sub-filter",
			"Link-entity (any/not any/all)",
		]);
		await click(itemsOf(menus()[1])[0]);
		expect(props.tree!.actions.onAddCondition).toHaveBeenCalledWith(FILTER.id);
		await click(more());
		await click(itemsOf(menus()[0])[1]);
		expect(props.tree!.actions.onDelete).toHaveBeenCalledWith(
			expect.objectContaining({ id: FILTER.id, descendants: 1 }),
		);
	});

	it("keeps Delete's reason in More", async () => {
		const widths = stubOverflowWidths({ container: BAR });
		await show();
		await widths.resize({ container: 16 + 40 });
		await click(more());
		const del = itemsOf(menus()[0])[1];
		expect(del.textContent?.trim()).toBe("Delete");
		expect(del.getAttribute("aria-disabled")).toBe("true");
		expect(describedBy(del)).toBe(
			"The root entity can't be deleted. Use Change entity… instead",
		);
	});

	it("keeps the reasons in More", async () => {
		const widths = stubOverflowWidths({ container: BAR });
		await show();
		await widths.resize({ container: BAR - 120 });
		await click(more());
		const undo = itemsOf(menus()[0]).find((i) => i.textContent?.trim() === "Undo");
		expect(undo?.getAttribute("aria-disabled")).toBe("true");
		expect(describedBy(undo)).toBe("Nothing to undo");
		const redo = itemsOf(menus()[0]).find((i) => i.textContent?.trim() === "Redo");
		expect(describedBy(redo)).toBe("Nothing to redo");
	});
});

describe("TreeToolbar: while the tree couldn't be shown (#283)", () => {
	const REASON = "The query tree couldn't be shown";

	it("Delete, Select attributes…, Expand all, Collapse all and Change entity… say why", async () => {
		stubOverflowWidths({ container: 1000 });
		const props = await show({ tree: treeWith(CONDITION, false) });
		const del = named("Delete")!;
		expect(del.getAttribute("aria-label")).toBe(`Delete: ${REASON}`);
		expect(del.getAttribute("aria-disabled")).toBe("true");
		await click(del);
		expect(props.tree!.actions.onDelete).not.toHaveBeenCalled();

		await click(more());
		for (const label of ["Expand all", "Collapse all", "Change entity…"]) {
			const item = itemsOf(menus()[0]).find((i) => i.textContent?.trim() === label);
			expect(item?.getAttribute("aria-disabled"), label).toBe("true");
			expect(describedBy(item), label).toBe(REASON);
		}
		await click(itemsOf(menus()[0])[0]);
		expect(props.tree!.onExpandAll).not.toHaveBeenCalled();
	});

	it("Add's other items still work; Select attributes… says why", async () => {
		const props = await show({ tree: treeWith(ROOT, false) });
		await click(addButton());
		const select = itemsOf(menus()[0]).find(
			(i) => i.textContent?.trim() === "Select attributes…",
		);
		expect(select?.getAttribute("aria-disabled")).toBe("true");
		expect(describedBy(select)).toBe(REASON);
		await click(select);
		expect(props.tree!.actions.onSelectAttributes).not.toHaveBeenCalled();
		const all = itemsOf(menus()[0]).find((i) => i.textContent?.trim() === "All attributes");
		expect(all?.getAttribute("aria-disabled")).not.toBe("true");
	});
});

describe("TreeToolbar: no Fluent warnings (#283 PPTB check)", () => {
	it("opening Add, More and Add inside More doesn't warn about MenuList and Menu props", async () => {
		const warn = vi.spyOn(console, "warn");
		try {
			const widths = stubOverflowWidths({ container: 1000 });
			await show({ tree: treeWith(FILTER), canUndo: true, undoLabel: "Delete filter" });
			// Add, then More (a click on the trigger again closes each)
			await click(addButton());
			expect(menus()).toHaveLength(1);
			await click(addButton());
			await click(more());
			expect(textsOf(menus()[0])).toContain("Expand all");
			await click(more());
			expect(menus()).toEqual([]);
			// Add inside More
			await widths.resize({ container: 16 + 40 });
			await click(more());
			await click(itemsOf(menus()[0])[0]);
			expect(textsOf(menus()[1])).toContain("Condition");
			const menuWarnings = warn.mock.calls.filter((args) =>
				String(args[0]).includes("both MenuList and Menu props"),
			);
			expect(menuWarnings).toEqual([]);
		} finally {
			warn.mockRestore();
		}
	});
});
