/**
 * The scope chip in the builder pane's bar (#281, #227): its label, the popover it opens, focus after
 * closing, the icon-only chip when the bar is too narrow (the same popover and state), the first-run
 * tip, and the pane command beside it.
 */
import { createElement, useState } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
	button,
	cleanup,
	click,
	flush,
	render,
	stubOverflowWidths,
} from "../../../../shared/testing/ui";
import { BuilderPaneBar } from "./BuilderPaneBar";
import { SCOPE_TIP_TITLE, type ScopeChipProps } from "./ScopeChip";
import type { EntityScopeMode } from "../../model/displaySettings";

afterEach(() => cleanup());

const CONTOSO = {
	publisherid: "p1",
	friendlyname: "Contoso",
	uniquename: "contoso",
	customizationprefix: "con",
};
const SALES = {
	solutionid: "s1",
	friendlyname: "Sales Core",
	uniquename: "SalesCore",
	version: "1.2.0",
	_publisherid_value: "p1",
};
const SERVICE = {
	solutionid: "s2",
	friendlyname: "Service",
	uniquename: "Service",
	version: "2.0.0",
	_publisherid_value: "p1",
};

const baseProps = (over: Partial<ScopeChipProps> = {}): ScopeChipProps => ({
	mode: "all",
	onModeChange: () => {},
	canUsePublisherSolution: true,
	canUseSolutionOnly: true,
	publishers: [CONTOSO],
	selectedPublisherIds: [],
	publishersLoading: false,
	onPublishersChange: () => {},
	solutions: [SALES, SERVICE],
	selectedSolutionIds: [],
	solutionsLoading: false,
	onSolutionsChange: () => {},
	advancedFindOnly: true,
	onAdvancedFindOnlyChange: () => {},
	showTip: false,
	onTipDismiss: () => {},
	...over,
});

/** The bar with state for the mode, as the entity scope provider keeps it */
function Harness({ initialMode = "all" as EntityScopeMode, tip = false, onTipDismiss = () => {} }) {
	const [mode, setMode] = useState<EntityScopeMode>(initialMode);
	return createElement(BuilderPaneBar, {
		chip: baseProps({ mode, onModeChange: setMode, showTip: tip, onTipDismiss }),
		action: createElement("button", { type: "button", id: "pane-action" }, "Collapse"),
	});
}

/** The full chip: the button inside the chip's OverflowItem */
const fullChip = () =>
	document.querySelector<HTMLButtonElement>(
		'[data-overflow-item] button[aria-haspopup="dialog"]',
	) ??
	[...document.querySelectorAll<HTMLButtonElement>('button[aria-haspopup="dialog"]')].find(
		(b) => (b.textContent ?? "").trim() !== "",
	);
/** The icon-only chip: the popup button with no text */
const iconChip = () =>
	[...document.querySelectorAll<HTMLButtonElement>('button[aria-haspopup="dialog"]')].find(
		(b) => (b.textContent ?? "").trim() === "",
	);
const popover = () =>
	[...document.querySelectorAll<HTMLElement>('[role="dialog"]')].find((d) =>
		d.textContent?.includes("Entity scope"),
	);
const radio = (label: string) =>
	[...document.querySelectorAll<HTMLInputElement>('input[type="radio"]')].find((r) =>
		r.closest(".fui-Radio")?.textContent?.includes(label),
	);
/** Fluent marks an item that doesn't fit with data-overflowing (and hides it with CSS) */
const isHidden = (el: Element | undefined | null) => !el || !!el.closest("[data-overflowing]");

describe("the scope chip in the pane bar (#281)", () => {
	it("names the scope, and comes before the pane command", async () => {
		stubOverflowWidths({ container: 400, item: 200 });
		await render(
			createElement(BuilderPaneBar, {
				chip: baseProps(),
				action: createElement("button", { type: "button", id: "pane-action" }, "Collapse"),
			}),
		);
		await flush(5);
		expect(fullChip()?.textContent).toContain("All entities");
		expect(fullChip()?.getAttribute("aria-label")).toBe("Entity scope: All entities");
		expect(fullChip()?.className).toContain("fui-Button");
		expect(fullChip()?.className).not.toMatch(/primary/i);
		const toolbar = document.querySelector('[role="toolbar"]');
		// Not "Builder pane": the rail's nav has that name, and both show in a peek (review)
		expect(toolbar?.getAttribute("aria-label")).toBe("Builder pane bar");
		const order = [...(toolbar?.querySelectorAll("button") ?? [])].map((b) => b.id || "chip");
		expect(order).toEqual(["chip", "pane-action"]);
	});

	it("says Choose scope without solutions, and names a publisher and two solutions", async () => {
		stubOverflowWidths({ container: 400, item: 200 });
		await render(
			createElement(BuilderPaneBar, {
				chip: baseProps({ mode: "solution-only" }),
			}),
		);
		await flush(5);
		expect(fullChip()?.textContent).toContain("Choose scope");
		cleanup();
		stubOverflowWidths({ container: 400, item: 200 });
		await render(
			createElement(BuilderPaneBar, {
				chip: baseProps({
					mode: "publisher-solution",
					selectedPublisherIds: ["p1"],
					selectedSolutionIds: ["s1", "s2"],
				}),
			}),
		);
		await flush(5);
		expect(fullChip()?.textContent).toMatch(/Contoso › Sales Core.*\+1/);
	});

	it("opens the Entity scope popover; Done and Escape close it and focus goes back to the chip", async () => {
		stubOverflowWidths({ container: 400, item: 200 });
		await render(createElement(Harness));
		await flush(5);
		await click(fullChip());
		await flush(5);
		expect(popover()).toBeTruthy();
		expect(fullChip()?.getAttribute("aria-expanded")).toBe("true");

		await click(button("Done", popover()));
		await flush(5);
		await new Promise((r) => requestAnimationFrame(() => r(undefined)));
		expect(popover()).toBeUndefined();
		expect(document.activeElement).toBe(fullChip());

		await click(fullChip());
		await flush(5);
		popover()?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		await flush(5);
		await new Promise((r) => requestAnimationFrame(() => r(undefined)));
		expect(popover()).toBeUndefined();
		expect(document.activeElement).toBe(fullChip());
	});

	it("a second click on the chip closes the popover", async () => {
		stubOverflowWidths({ container: 400, item: 200 });
		await render(createElement(Harness));
		await flush(5);
		await click(fullChip());
		await flush(5);
		expect(popover()).toBeTruthy();
		await click(fullChip());
		await flush(5);
		expect(popover()).toBeUndefined();
	});

	it("too narrow: an icon-only chip named for the scope opens the same popover, with the same state", async () => {
		const widths = stubOverflowWidths({ container: 120, item: 200 });
		await render(createElement(Harness));
		await flush(5);
		expect(fullChip()).toBeTruthy();
		expect(isHidden(fullChip())).toBe(true);
		const icon = iconChip();
		expect(icon).toBeTruthy();
		expect(icon?.getAttribute("aria-label")).toBe("Entity scope: All entities");
		// The pane command never overflows: it isn't in the chip's Overflow area
		const action = document.getElementById("pane-action");
		expect(action).toBeTruthy();
		expect(document.querySelector(".fui-Overflow")?.contains(action)).toBe(false);
		expect(isHidden(action)).toBe(false);

		await click(icon);
		await flush(5);
		expect(popover()).toBeTruthy();
		// Change the scope in the icon chip's popover
		await click(radio("Solution only"));
		await flush(5);
		expect(iconChip()?.getAttribute("aria-label")).toBe("Choose scope");

		// Wide again: the full chip is back and shows the same scope
		await click(button("Done", popover()));
		await widths.resize({ container: 400 });
		await flush(5);
		expect(isHidden(fullChip())).toBe(false);
		expect(fullChip()?.textContent).toContain("Choose scope");
		expect(iconChip()).toBeUndefined();
	});

	it("the first-run tip points at the chip; Choose scope opens the popover and dismisses the tip", async () => {
		stubOverflowWidths({ container: 400, item: 200 });
		const onTipDismiss = vi.fn();
		await render(
			createElement(Harness, { initialMode: "solution-only", tip: true, onTipDismiss }),
		);
		await flush(10);
		expect(document.body.textContent).toContain(SCOPE_TIP_TITLE);
		// The tip's own Choose scope (the chip says Choose scope too)
		await click(
			button(
				"Choose scope",
				document.querySelector(".fui-TeachingPopoverSurface") ?? undefined,
			),
		);
		await flush(5);
		expect(onTipDismiss).toHaveBeenCalled();
		expect(popover()).toBeTruthy();
	});

	it("without the chip (access being checked) the bar still has the pane command", async () => {
		stubOverflowWidths({ container: 400, item: 200 });
		await render(
			createElement(BuilderPaneBar, {
				chip: null,
				action: createElement("button", { type: "button", id: "pane-action" }, "Collapse"),
			}),
		);
		await flush(5);
		expect(document.getElementById("pane-action")).toBeTruthy();
		expect(fullChip()).toBeUndefined();
	});
});

describe("the scope chip's looks (#281 review)", () => {
	it("before Overflow has measured, only the full chip shows (no frame with both)", async () => {
		// No widths stubbed: jsdom measures 0, so Overflow never measures
		await render(createElement(Harness));
		await flush(5);
		expect(fullChip()).toBeTruthy();
		expect(isHidden(fullChip())).toBe(false);
		expect(iconChip()).toBeUndefined();
	});

	it("focus moves to the other look when the bar narrows or widens under it", async () => {
		const widths = stubOverflowWidths({ container: 400, item: 200 });
		await render(createElement(Harness));
		await flush(5);
		fullChip()?.focus();
		expect(document.activeElement).toBe(fullChip());
		await widths.resize({ container: 120 });
		await flush(5);
		expect(document.activeElement).toBe(iconChip());
		await widths.resize({ container: 400 });
		await flush(5);
		expect(document.activeElement).toBe(fullChip());
	});

	it("doesn't take focus when the chip didn't have it", async () => {
		const widths = stubOverflowWidths({ container: 400, item: 200 });
		await render(createElement(Harness));
		await flush(5);
		document.getElementById("pane-action")?.focus();
		await widths.resize({ container: 120 });
		await flush(5);
		expect(document.activeElement?.id).toBe("pane-action");
	});
});
