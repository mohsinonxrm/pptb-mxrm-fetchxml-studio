/**
 * The toast with Undo (#282): it undoes and announces its own step, goes once that step isn't the last
 * one, and an Undo pressed as it goes undoes nothing but still puts focus back.
 */
import { act, createElement } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { cleanup, render } from "../../shared/testing/ui";
import { BuilderProvider } from "../../features/fetchxml/state/builderStore";
import { useBuilder, type BuilderContextValue } from "../../features/fetchxml/state/builderContext";
import { AnnouncerProvider } from "../../shared/feedback/Announcer";
import { FLUSH_MS } from "../../shared/feedback/useAnnouncer";
import { NotifyContext, createNotify, type NotifyApi } from "../../shared/feedback/useNotify";
import type { NotifyInput } from "../../shared/feedback/notifyOptions";
import { ANNOUNCE_DELAY_MS, useUndoRedo } from "./useUndoRedo";
import { useUndoToast, type ChangeWithUndo } from "./useUndoToast";

afterEach(() => cleanup());

let builder: BuilderContextValue;
let changeWithUndo: ChangeWithUndo;
const restoreFocus = vi.fn();
/** Every toast asked for; its Undo stays callable after it's dismissed, as while it leaves the screen */
let shown: NotifyInput[] = [];
const dismiss = vi.fn();
const api: NotifyApi = {
	notify: createNotify((_, input) => {
		shown.push(input);
		return { dismiss: () => undefined };
	}),
	dismiss,
	dismissAll: () => undefined,
};
beforeEach(() => {
	shown = [];
	dismiss.mockClear();
	restoreFocus.mockClear();
});

function Probe() {
	builder = useBuilder();
	const { undoStep } = useUndoRedo(builder.history);
	changeWithUndo = useUndoToast({
		lastEntryId: builder.history.lastEntryId,
		undoStep,
		restoreFocus,
	});
	return null;
}
const run = (fn: () => void) => act(async () => fn());
const wait = (ms: number) => act(() => new Promise<void>((resolve) => setTimeout(resolve, ms)));
const said = () => document.querySelector('[data-fxs-announcer="polite"]')?.textContent ?? "";
const filters = () => builder.fetchQuery!.entity.filters.length;
const addFilter = () =>
	run(() =>
		changeWithUndo("Added filter", () => builder.addFilter(builder.fetchQuery!.entity.id)),
	);

const show = async () => {
	await render(
		createElement(
			AnnouncerProvider,
			null,
			createElement(
				NotifyContext.Provider,
				{ value: api },
				createElement(BuilderProvider, null, createElement(Probe)),
			),
		),
	);
	await run(() =>
		builder.loadFetchXml("<fetch><entity name='account'/></fetch>", { baseline: true }),
	);
};

describe("useUndoToast", () => {
	it("undoes its step, announces it and puts focus back", async () => {
		await show();
		await addFilter();
		expect(shown.map((t) => t.title)).toEqual(["Added filter"]);
		expect(dismiss).not.toHaveBeenCalled();
		await run(() => shown[0].action!.onClick());
		expect(filters()).toBe(0);
		await wait(ANNOUNCE_DELAY_MS + FLUSH_MS + 60);
		expect(said()).toBe("Undone: Add filter");
		expect(restoreFocus).toHaveBeenCalled();
	});

	it("goes once another change is the last one; its Undo then undoes nothing, and puts focus back", async () => {
		await show();
		await addFilter();
		const entityId = builder.fetchQuery!.entity.id;
		await run(() => builder.addOrder(entityId, "name"));
		expect(dismiss).toHaveBeenCalledTimes(1);
		await run(() => shown[0].action!.onClick());
		expect(filters()).toBe(1);
		expect(builder.fetchQuery!.entity.orders).toHaveLength(1);
		await wait(ANNOUNCE_DELAY_MS + FLUSH_MS + 60);
		expect(said()).toBe("");
		expect(restoreFocus).toHaveBeenCalled();
	});

	it("goes when the change is undone elsewhere, and selecting a node leaves it", async () => {
		await show();
		await addFilter();
		await run(() => builder.selectNode(builder.fetchQuery!.entity.id));
		expect(dismiss).not.toHaveBeenCalled();
		await run(() => builder.history.undo());
		expect(dismiss).toHaveBeenCalledTimes(1);
	});

	it("says nothing about a change that made no step", async () => {
		await show();
		await run(() => changeWithUndo("Nothing", () => {}));
		expect(shown).toEqual([]);
	});
});
