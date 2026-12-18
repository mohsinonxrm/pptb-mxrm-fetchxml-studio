/**
 * Moving query tree nodes in the whole tool (#213): the gripper and its menu, dragging, picking a row
 * up with Space, and Alt+Up / Alt+Down, with what's said, the toast, Undo and where focus goes. Where
 * a node can go is in model/treeMove.test.ts.
 */
import { act } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { renderApp, type AppHarness } from "../shared/testing/app";
import {
	button,
	cleanup,
	click,
	expectDisabledWithReason,
	menuItemLabel,
	removeHost,
	toasts,
	typeInto,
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

const FLOW_TIMEOUT = 120000;
const QUERY =
	"<fetch count='50'><entity name='account'><attribute name='name'/><attribute name='accountnumber'/>" +
	"<filter type='and'><condition attribute='statecode' operator='eq' value='0'/>" +
	"<condition attribute='name' operator='not-null'/>" +
	"<filter type='or'><condition attribute='name' operator='eq' value='a'/></filter></filter>" +
	"</entity></fetch>";
const AND = "All of these (and)";
const OR = "Any of these (or)";
const STATUS = "Status equals Active";
const HAS_NAME = "Account Name contains data";

const rows = () => [...document.querySelectorAll<HTMLElement>('[role="treeitem"]')];
const layoutOf = (row: Element | undefined) =>
	row?.querySelector<HTMLElement>(":scope > .fui-TreeItemLayout");
const rowText = (row: Element | undefined) =>
	layoutOf(row)?.querySelector(".fui-TreeItemLayout__main")?.textContent?.trim() ?? "";
const rowOf = (text: string) => rows().find((r) => rowText(r) === text);
const order = () => rows().map(rowText).slice(2);
const active = () => document.activeElement as HTMLElement | null;
const settle = (ms = 400) => act(() => new Promise<void>((resolve) => setTimeout(resolve, ms)));
const press = (target: Element | null | undefined, init: KeyboardEventInit) =>
	act(async () => {
		target?.dispatchEvent(
			new KeyboardEvent("keydown", { bubbles: true, cancelable: true, ...init }),
		);
	});
const focus = (row: HTMLElement | undefined) => act(async () => row?.focus());
const said = () => document.querySelector('[data-fxs-announcer="polite"]')?.textContent ?? "";
const toastTitles = () => toasts().map((t) => t.replace(/\.\s*Undo\s*\.?$/, "").trim());
const gripper = (text: string) =>
	layoutOf(rowOf(text))?.querySelector<HTMLElement>('button[aria-label="Move"]') ?? null;
const point = (text: string) =>
	act(async () => {
		layoutOf(rowOf(text))?.dispatchEvent(new MouseEvent("mouseover", { bubbles: true }));
	});
const menuItems = () => [...document.querySelectorAll<HTMLElement>('[role="menuitem"]')];
const item = (label: string) => menuItems().find((i) => menuItemLabel(i) === label);
const bar = () => document.querySelector("[data-move-bar]")?.textContent ?? "";
const dragLabel = () => document.querySelector("[data-move-label]")?.textContent ?? "";
const undo = () =>
	click(
		[...document.querySelectorAll<HTMLElement>('[role="toolbar"] button')].find((b) =>
			b.getAttribute("aria-label")?.startsWith("Undo:"),
		),
	);

// ---- rows 28 px high, 30 px apart, from y = 100, in a 300 px wide tree (no captions)

const ROW = 30;
const TOP = 100;
const layouts = () => [
	...document.querySelectorAll<HTMLElement>('[role="treeitem"] > .fui-TreeItemLayout'),
];
beforeEach(() => {
	const own = HTMLElement.prototype.getBoundingClientRect;
	vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (
		this: HTMLElement,
	) {
		const all = layouts();
		const inside = this.matches(".fui-TreeItemLayout")
			? [this]
			: this.matches('[role="treeitem"]') || this.querySelector(':scope > [role="tree"]')
				? [...this.querySelectorAll<HTMLElement>(".fui-TreeItemLayout")]
				: [];
		if (!inside.length) return own.call(this);
		const first = all.indexOf(inside[0]);
		const last = all.indexOf(inside[inside.length - 1]);
		// Room below the last row, clear of the edge where a drag scrolls
		const below = this.matches(".fui-TreeItemLayout, [role='treeitem']") ? 0 : 100;
		return new DOMRect(0, TOP + first * ROW, 300, (last - first + 1) * ROW - 2 + below);
	});
});
afterEach(() => {
	cleanup();
	removeHost();
	vi.restoreAllMocks();
});

const pointerEvent = (type: string, y: number, init: MouseEventInit = {}) =>
	Object.assign(
		new MouseEvent(type, {
			bubbles: true,
			cancelable: true,
			clientX: 200,
			clientY: y,
			buttons: 1,
			...init,
		}),
		{ pointerId: 1, isPrimary: true },
	);
/** The y of a point in a row, `part` of the way down it */
const yOf = (text: string, part = 0.5) =>
	TOP + (layouts().indexOf(layoutOf(rowOf(text))!) + part) * ROW;
const pickWithMouse = async (text: string) => {
	await point(text);
	await act(async () => {
		gripper(text)!.dispatchEvent(pointerEvent("pointerdown", yOf(text)));
	});
};
const dragTo = (y: number, init?: MouseEventInit) =>
	act(async () => {
		window.dispatchEvent(pointerEvent("pointermove", y, init));
	});
const release = (y = 0) =>
	act(async () => {
		window.dispatchEvent(pointerEvent("pointerup", y));
	});

/** The query with its filters open, and the first-run tip gone */
async function launch(fetchXml = QUERY, shown = 7): Promise<AppHarness> {
	const app = await renderApp({ launch: { fetchXml } });
	await app.waitFor(() => !!rowOf("Account Name") && !!rowOf(AND));
	const gotIt = button("Got it", document);
	if (gotIt) await click(gotIt);
	await app.waitFor(() => !document.querySelector('[role="dialog"][aria-modal="true"]'));
	for (const filter of [AND, OR]) {
		if (rowOf(filter)?.getAttribute("aria-expanded") === "false")
			await press(rowOf(filter), { key: "ArrowRight" });
	}
	await app.waitFor(() => !!rowOf(STATUS) && !!rowOf(HAS_NAME) && order().length === shown);
	await settle();
	return app;
}
const ATTRIBUTES = ["Account Name", "accountnumber"];
const LIKE = "Account Name equals a";

describe("the gripper (#213)", () => {
	it(
		"is on the rows that can move, and its menu moves them, one undo step each",
		async () => {
			const app = await launch();
			for (const text of ["Account Name", STATUS, OR]) {
				await point(text);
				expect(gripper(text), text).not.toBeNull();
			}
			// The only filter of its entity, the root entity and the query never move
			for (const text of [AND, "Account", "Fetch query"]) {
				await point(text);
				expect(gripper(text), text).toBeNull();
			}

			await point(STATUS);
			await click(gripper(STATUS));
			await app.waitFor(() => menuItems().length > 0);
			expect(menuItems().map(menuItemLabel)).toEqual([
				"Move up",
				"Move down",
				"Move to top",
				"Move to bottom",
				"Move to filter",
			]);
			await expectDisabledWithReason(item("Move up"), `Already first in ${AND}`);
			await expectDisabledWithReason(item("Move to top"), `Already first in ${AND}`);
			await click(item("Move down"));
			await app.waitFor(() => order()[4] === STATUS);
			expect(order().slice(2, 5)).toEqual([AND, HAS_NAME, STATUS]);
			await app.waitFor(() => toastTitles()[0] === `Moved "${STATUS}" to the bottom`);
			// Focus is on the row, once the menu has closed
			await app.waitFor(() => !menuItems().length && active() === rowOf(STATUS));
			await undo();
			await app.waitFor(() => order()[3] === STATUS);

			// Into the other filter, which says what's in it
			await point(STATUS);
			await click(gripper(STATUS));
			await app.waitFor(() => !!item("Move to filter"));
			await click(item("Move to filter"));
			await app.waitFor(() => menuItems().length === 6);
			const target = menuItems().at(-1)!;
			expect(target.textContent).toContain(OR);
			expect(target.textContent).toContain(`With ${LIKE}`);
			await click(target);
			await app.waitFor(() => toastTitles()[0] === `Moved "${STATUS}" to "${OR}"`);
			expect(order()).toEqual([...ATTRIBUTES, AND, HAS_NAME, OR, LIKE, STATUS]);
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"dragging shows where it lands or why it can't, and drops it there",
		async () => {
			const app = await launch();
			const before = order();
			await pickWithMouse(STATUS);
			// A few pixels are still a click
			await dragTo(yOf(STATUS) + 2);
			expect(dragLabel()).toBe("");
			await dragTo(yOf(LIKE, 0.2));
			expect(dragLabel()).toBe(`${STATUS}Before ${LIKE}, in ${OR}`);
			expect(document.querySelector<HTMLElement>("[data-move-line]")?.style.top).toBe(
				`${yOf(LIKE, 0) - TOP - 1}px`,
			);
			await dragTo(yOf(OR));
			expect(dragLabel()).toBe(`${STATUS}Into ${OR}, at the end`);
			expect(document.querySelector("[data-move-line]")).toBeNull();
			expect(document.querySelector<HTMLElement>("[data-move-into]")?.style.top).toBe(
				`${yOf(OR, 0) - TOP}px`,
			);
			await dragTo(yOf("Account Name"));
			expect(dragLabel()).toBe(`${STATUS}Conditions move only into a filter`);
			expect(document.querySelector("[data-move-line], [data-move-into]")).toBeNull();
			// In the gap between two rows, where the line is, it's the place beside it
			for (const y of [-0.5, 0.2]) {
				await dragTo(yOf(LIKE, 0) + y);
				expect(dragLabel()).toBe(`${STATUS}Before ${LIKE}, in ${OR}`);
			}
			await dragTo(yOf("Account Name"));
			// Let go there: nothing moves. Nor outside the tree, nor after Escape.
			await release();
			expect(dragLabel()).toBe("");
			expect(order()).toEqual(before);
			// The gripper's menu opens from the keyboard after a drag (Enter is a click)
			await settle(50);
			await focus(rowOf(STATUS));
			await click(gripper(STATUS));
			await app.waitFor(() => !!item("Move down"));
			await press(item("Move down"), { key: "Escape" });
			await app.waitFor(() => !item("Move down"));
			await pickWithMouse(STATUS);
			await dragTo(yOf(LIKE));
			await dragTo(yOf(LIKE), { clientX: 900 });
			expect(dragLabel()).toBe(STATUS);
			await release();
			await pickWithMouse(STATUS);
			await dragTo(yOf(LIKE));
			await press(document.body, { key: "Escape" });
			expect(dragLabel()).toBe("");
			await release();
			expect(order()).toEqual(before);
			await app.waitFor(() => said().includes("Move cancelled"));
			expect(toastTitles()).toEqual([]);
			// Let go where the page didn't hear it: the drag is off, and the next click isn't a drop
			await pickWithMouse(STATUS);
			await dragTo(yOf(LIKE));
			await dragTo(yOf(OR), { buttons: 0 });
			expect(dragLabel()).toBe("");
			await release(yOf(OR));
			expect(order()).toEqual(before);

			// Near the edge the tree scrolls, as long as the pointer is there
			const tree = document.querySelector('[role="tree"]')!.parentElement!;
			await pickWithMouse(STATUS);
			await dragTo(TOP + order().length * ROW + 2 * ROW + 90);
			await app.waitFor(() => tree.scrollTop > 30);
			await dragTo(yOf(OR));
			const scrolled = tree.scrollTop;
			await settle(100);
			expect(tree.scrollTop).toBe(scrolled);
			// Let go at the edge: it stops there
			await dragTo(TOP + order().length * ROW + 2 * ROW + 90);
			await app.waitFor(() => tree.scrollTop > scrolled);
			await release();
			const stopped = tree.scrollTop;
			await settle(150);
			expect(tree.scrollTop).toBe(stopped);
			tree.scrollTop = 0;
			await pickWithMouse(STATUS);
			await dragTo(yOf(OR));
			await release();
			await app.waitFor(() => toastTitles()[0] === `Moved "${STATUS}" to "${OR}"`);
			expect(order()).toEqual([...ATTRIBUTES, AND, HAS_NAME, OR, LIKE, STATUS]);
			expect(active()).toBe(rowOf(STATUS));
			expect(rowOf(STATUS)?.getAttribute("aria-selected")).toBe("true");
			await undo();
			await app.waitFor(() => order().join() === before.join());
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"waiting over a closed filter opens it; a change to the query cancels the drag",
		async () => {
			const app = await launch();
			await press(rowOf(OR), { key: "ArrowLeft" });
			await app.waitFor(() => !rowOf(LIKE));
			// Not for what can't go inside
			await pickWithMouse("Account Name");
			await dragTo(yOf(OR));
			await settle(800);
			expect(rowOf(LIKE)).toBeUndefined();
			await release();
			await pickWithMouse(STATUS);
			await dragTo(yOf(OR));
			await settle(300);
			expect(rowOf(LIKE)).toBeUndefined();
			await app.waitFor(() => !!rowOf(LIKE));
			// Still over the filter, which is open now
			expect(dragLabel()).toBe(`${STATUS}Into ${OR}, at the end`);
			await focus(rowOf("accountnumber"));
			await press(rowOf("accountnumber"), { key: "Delete" });
			await app.waitFor(() => !rowOf("accountnumber"));
			expect(dragLabel()).toBe("");
			const after = order();
			await release();
			expect(order()).toEqual(after);
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);
});

describe("moving with the keyboard (#213)", () => {
	it(
		"Space picks the row up, arrows step through the places, Enter drops, Escape cancels",
		async () => {
			const app = await launch();
			const before = order();
			await focus(rowOf(STATUS));
			await press(active(), { key: " " });
			expect(bar()).toContain(`Moving condition "${STATUS}"`);
			expect(bar()).toContain(`Where it is now, in ${AND}`);
			await app.waitFor(() => said().startsWith(`Picked up condition "${STATUS}".`));
			await press(active(), { key: "ArrowUp" });
			await app.waitFor(() =>
				said().includes(`Where it is now, in ${AND}. 1 of 4. No more places this way.`),
			);
			await press(active(), { key: "ArrowDown" });
			await press(active(), { key: "ArrowDown" });
			expect(bar()).toContain(`Before ${LIKE}, in ${OR}`);
			await app.waitFor(() => said().includes(`Before ${LIKE}, in ${OR}. 3 of 4.`));
			// Focus hasn't moved, and other keys do nothing
			expect(active()).toBe(rowOf(STATUS));
			await press(active(), { key: "Delete" });
			expect(order()).toEqual(before);
			await press(active(), { key: "Escape" });
			expect(bar()).toBe("");
			await app.waitFor(() => said().includes("Move cancelled."));
			expect(order()).toEqual(before);
			expect(active()).toBe(rowOf(STATUS));

			await press(active(), { key: " " });
			await press(active(), { key: "ArrowDown" });
			await press(active(), { key: "ArrowDown" });
			await press(active(), { key: "Enter" });
			await app.waitFor(() => toastTitles()[0] === `Moved "${STATUS}" to "${OR}"`);
			expect(order()).toEqual([...ATTRIBUTES, AND, HAS_NAME, OR, STATUS, LIKE]);
			expect(active()).toBe(rowOf(STATUS));

			// Leaving the row cancels it
			await press(active(), { key: " " });
			expect(bar()).not.toBe("");
			await focus(rowOf(LIKE));
			expect(bar()).toBe("");
			// And a row with nowhere to go isn't picked up
			await undo();
			await settle();
			await focus(rowOf(AND));
			await press(active(), { key: " " });
			expect(bar()).toBe("");
			await app.waitFor(() => said().includes("This row can't be moved."));
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"into a filter inside a closed one opens both, and the row has focus",
		async () => {
			const nested = QUERY.replace(
				"<filter type='or'>",
				"<filter type='or'><filter type='and'/>",
			);
			const app = await launch(nested, 8);
			const INNER = 7;
			expect(order()[INNER]).toBe(AND);
			// Selected first, so selecting it again after the move changes nothing
			await click(layoutOf(rowOf(STATUS)));
			await press(rowOf(OR), { key: "ArrowLeft" });
			await app.waitFor(() => !rowOf(LIKE));
			await point(STATUS);
			await click(gripper(STATUS));
			await app.waitFor(() => !!item("Move to filter"));
			await click(item("Move to filter"));
			await app.waitFor(() => menuItems().length === 7);
			expect(menuItems().at(-1)!.textContent).toContain("Empty");
			await click(menuItems().at(-1));
			await app.waitFor(() => !menuItems().length && !!rowOf(STATUS));
			expect(order()).toEqual([...ATTRIBUTES, AND, HAS_NAME, OR, LIKE, AND, STATUS]);
			await app.waitFor(() => active() === rowOf(STATUS));
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"Alt+Up and Alt+Down move it one place without a toast, also from its gripper",
		async () => {
			const app = await launch();
			const before = order();
			await focus(rowOf("Account Name"));
			await press(active(), { key: "ArrowDown", altKey: true });
			expect(order().slice(0, 2)).toEqual(["accountnumber", "Account Name"]);
			expect(active()).toBe(rowOf("Account Name"));
			await app.waitFor(() => said().includes('Moved "Account Name" down. 2 of 2.'));
			await press(active(), { key: "ArrowDown", altKey: true });
			await app.waitFor(() => said().includes("Already last in Account."));
			expect(toastTitles()).toEqual([]);
			await undo();
			await app.waitFor(() => order().join() === before.join());

			await settle();
			await focus(rowOf("Account Name"));
			await act(async () => gripper("Account Name")?.focus());
			await press(gripper("Account Name"), { key: "ArrowDown", altKey: true });
			expect(order().slice(0, 2)).toEqual(["accountnumber", "Account Name"]);
			expect(menuItems()).toEqual([]);
			await app.waitFor(() => active() === rowOf("Account Name"));
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);
});

describe("the grid's column filters (#213, #469)", () => {
	it(
		"their filter isn't offered to move into",
		async () => {
			const app = await launch();
			await click(button("Run", document));
			await app.waitFor(() => /Rows: \d/.test(app.status()));
			const header = [
				...document.querySelectorAll<HTMLElement>('[role="columnheader"]'),
			].find((h) => h.textContent?.trim() === "Account Name");
			await click(header?.querySelector("button") ?? header);
			await app.waitFor(() => !!item("Filter by…"));
			await click(item("Filter by…"));
			const surface = () =>
				[...document.querySelectorAll<HTMLElement>('[role="dialog"]')].find((d) =>
					d.textContent?.includes("Filter by Account Name"),
				);
			// Equals, then the value
			const operator = () => surface()?.querySelector<HTMLElement>('[role="combobox"]');
			await app.waitFor(() => !!operator());
			await click(operator());
			const option = () =>
				[...document.querySelectorAll<HTMLElement>('[role="option"]')].find(
					(o) => o.textContent?.trim() === "Equals",
				);
			await app.waitFor(() => !!option());
			await click(option());
			const value = () =>
				[...(surface()?.querySelectorAll<HTMLInputElement>("input") ?? [])].find(
					(i) => i.getAttribute("role") !== "combobox",
				);
			await app.waitFor(() => !!value());
			await typeInto(value(), "b");
			await click(button("Apply", surface()!));
			// Its own "and" filter, closed, in the root filter
			await app.waitFor(() => !surface() && order().length === 8);
			await settle();
			await point(STATUS);
			await click(gripper(STATUS));
			await app.waitFor(() => !!item("Move to filter"));
			await click(item("Move to filter"));
			await app.waitFor(() => menuItems().length > 5);
			// The "or" only: the column filters' "and" is theirs
			expect(
				menuItems()
					.slice(5)
					.map((i) => i.textContent),
			).toEqual([`${OR}With ${LIKE}`]);
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);
});
