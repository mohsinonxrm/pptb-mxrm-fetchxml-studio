/**
 * A tree row's full text in a tooltip, only when the row cuts it off (#454): on hover and on the row's
 * keyboard focus. jsdom has no layout, so the tests say how wide the text and its box are.
 */
import { act, createElement } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { cleanup, render } from "../../../../shared/testing/ui";
import { TreeRowText, type TreeRowTextProps } from "./TreeRowText";

let textWidth = 0;
let boxWidth = 0;
beforeEach(() => {
	vi.useFakeTimers();
	vi.spyOn(Element.prototype, "scrollWidth", "get").mockImplementation(() => textWidth);
	vi.spyOn(Element.prototype, "clientWidth", "get").mockImplementation(() => boxWidth);
});
afterEach(() => {
	vi.useRealTimers();
	vi.restoreAllMocks();
	cleanup();
});

const ROW: TreeRowTextProps = {
	label: "parent.Account Name does not contain data",
	caption: "parent.name null",
	showCaption: false,
};
/** Each line of the tooltip that shows */
const tooltip = () =>
	[...(document.querySelector('[role="tooltip"]')?.querySelectorAll("span") ?? [])].map(
		(line) => line.textContent,
	);
const row = () => document.querySelector<HTMLElement>('[role="treeitem"]')!;
const wait = () => act(async () => void vi.advanceTimersByTime(600));
const point = async (type: "pointerover" | "pointerout") => {
	const text = row().querySelector("div > div > span")!;
	// React's onPointerEnter and onPointerLeave listen to these
	await act(async () => {
		text.dispatchEvent(new MouseEvent(type, { bubbles: true, relatedTarget: document.body }));
	});
	await wait();
};
const show = (props: Partial<TreeRowTextProps>, widths: [text: number, box: number]) => {
	[textWidth, boxWidth] = widths;
	return render(
		createElement(
			"div",
			{ role: "treeitem", tabIndex: 0 },
			createElement(
				"div",
				{ className: "fui-TreeItemLayout" },
				createElement("div", null, createElement(TreeRowText, { ...ROW, ...props })),
			),
		),
	);
};

describe("a tree row's text (#454)", () => {
	it("cut off: all of it, with its logical form, while pointed at", async () => {
		await show({}, [300, 200]);
		expect(tooltip()).toEqual([]);
		await point("pointerover");
		expect(tooltip()).toEqual([ROW.label, ROW.caption]);
		await point("pointerout");
		expect(tooltip()).toEqual([]);
	});

	it("not cut off: no tooltip", async () => {
		await show({}, [200, 200]);
		await point("pointerover");
		expect(tooltip()).toEqual([]);
	});

	it("a value the label shortens shows at any width, after the label when that's cut too", async () => {
		const fullValue = "11111111-2222-3333-4444-555555555555";
		await show({ fullValue, hint: "(no attributes)" }, [200, 200]);
		await point("pointerover");
		expect(tooltip()).toEqual([fullValue]);
		cleanup();
		await show({ fullValue, hint: "(no attributes)" }, [300, 200]);
		await point("pointerover");
		expect(tooltip()).toEqual([`${ROW.label} (no attributes)`, fullValue, ROW.caption]);
	});

	it("follows its row while it shows (an undo, a name that arrives)", async () => {
		await show({}, [300, 200]);
		await point("pointerover");
		await show({ label: "Account Name equals x", caption: "name eq = x" }, [300, 200]);
		expect(tooltip()).toEqual(["Account Name equals x", "name eq = x"]);
	});

	it("says a shortened ID once when the logical form has it too", async () => {
		await show({ fullValue: "1111-2222", caption: "ownerid eq = 1111-2222" }, [300, 200]);
		await point("pointerover");
		expect(tooltip()).toEqual([ROW.label, "ownerid eq = 1111-2222"]);
	});

	it("Escape closes it", async () => {
		await show({}, [300, 200]);
		await point("pointerover");
		await act(async () => {
			document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		});
		expect(tooltip()).toEqual([]);
	});

	it("measures when it shows: the row's commands take room on hover", async () => {
		await show({}, [200, 200]);
		boxWidth = 150;
		await point("pointerover");
		expect(tooltip()).toHaveLength(2);
	});

	it("also on the row's keyboard focus, not on a click's, and goes with it", async () => {
		await show({}, [300, 200]);
		const focusVisible = vi.spyOn(row(), "matches").mockReturnValue(false);
		await act(async () => row().focus());
		await wait();
		expect(tooltip()).toEqual([]);
		await act(async () => row().blur());
		focusVisible.mockReturnValue(true);
		await act(async () => row().focus());
		await wait();
		expect(tooltip()).toEqual([ROW.label, ROW.caption]);
		await act(async () => row().blur());
		expect(tooltip()).toEqual([]);
	});
});
