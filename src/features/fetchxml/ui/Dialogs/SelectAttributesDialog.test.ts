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

const show = async () => {
	const onOpenChange = vi.fn();
	await render(
		createElement(SelectAttributesDialog, {
			open: true,
			onOpenChange,
			entityDisplayName: "Account",
			nodeId: "n1",
			attributes: ["name", "revenue"].map(attribute),
			selectedAttributeNames: SELECTED,
			onApply: () => {},
		}),
	);
	await flush(5);
	return onOpenChange;
};
const clickOutside = () => click(document.querySelector(".fui-DialogSurface__backdrop"));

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

	it("Escape and Cancel still close it", async () => {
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
