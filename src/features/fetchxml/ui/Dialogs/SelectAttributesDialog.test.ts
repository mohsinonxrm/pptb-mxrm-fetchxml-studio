/**
 * Select attributes… (#452): a click outside doesn't throw away a changed selection.
 */
import { act, createElement } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { SelectAttributesDialog } from "./SelectAttributesDialog";
import type { AttributeMetadata } from "../../api/pptbClient";
import { cleanup, click, flush, openDialog, render } from "../../../../shared/testing/ui";

afterEach(cleanup);

const attribute = (LogicalName: string) =>
	({ LogicalName, SchemaName: LogicalName, AttributeType: "String" }) as AttributeMetadata;
const checkbox = (name: string) =>
	document.querySelector<HTMLInputElement>(`input[aria-label="Select ${name}"]`);
const SELECTED = ["name"];

const show = async (selectedAttributeNames = SELECTED) => {
	const onOpenChange = vi.fn();
	await render(
		createElement(SelectAttributesDialog, {
			open: true,
			onOpenChange,
			entityDisplayName: "Account",
			nodeId: "n1",
			attributes: ["name", "revenue"].map(attribute),
			selectedAttributeNames,
			onApply: () => {},
		}),
	);
	await flush(5);
	return onOpenChange;
};
const backdrop = () => document.querySelector(".fui-DialogSurface__backdrop");
const clickOutside = () => click(backdrop());
/** Whether pressing the mouse outside would move the focus out of the dialog */
const pressMovesFocus = () =>
	backdrop()!.dispatchEvent(new MouseEvent("mousedown", { bubbles: true, cancelable: true }));

describe("Select attributes (#452)", () => {
	it("a click outside closes it while nothing is changed", async () => {
		const onOpenChange = await show();
		await clickOutside();
		expect(onOpenChange).toHaveBeenCalledWith(false);
	});

	it("is ignored once the selection changed, and works again when it's changed back", async () => {
		const onOpenChange = await show();
		await click(checkbox("revenue"));
		await clickOutside();
		expect(onOpenChange).not.toHaveBeenCalled();
		// One ticked and one unticked: as many as before, but not the same ones
		await click(checkbox("name"));
		await clickOutside();
		expect(onOpenChange).not.toHaveBeenCalled();
		await click(checkbox("name"));
		await click(checkbox("revenue"));
		await clickOutside();
		expect(onOpenChange).toHaveBeenCalledWith(false);
	});

	it("an attribute that's in the query twice isn't a change", async () => {
		const onOpenChange = await show(["name", "name"]);
		await clickOutside();
		expect(onOpenChange).toHaveBeenCalledWith(false);
	});

	it("an ignored click keeps the focus in the dialog, where Escape works", async () => {
		await show();
		expect(pressMovesFocus()).toBe(true);
		await click(checkbox("revenue"));
		expect(pressMovesFocus()).toBe(false);
	});

	it("Cancel still closes it", async () => {
		const onOpenChange = await show();
		await click(checkbox("revenue"));
		await click(
			[...document.querySelectorAll("button")].find((b) => b.textContent === "Cancel"),
		);
		expect(onOpenChange).toHaveBeenCalledWith(false);
	});

	it("Escape still closes it", async () => {
		const onOpenChange = await show();
		await click(checkbox("revenue"));
		await act(async () => {
			openDialog()?.dispatchEvent(
				new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
			);
		});
		expect(onOpenChange).toHaveBeenCalledWith(false);
	});
});
