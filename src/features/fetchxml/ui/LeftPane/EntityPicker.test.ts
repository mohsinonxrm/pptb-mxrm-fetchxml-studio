/**
 * The entity picker (#280): options name the entity, then its logical name and entity set; typing
 * matches any of them; an entity outside the scope shows by its logical name (#57); and the list
 * says why it's empty (no connection, no scope).
 */
import { act, createElement } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
	cleanup,
	click,
	flush,
	installHost,
	removeHost,
	render,
	typeInto,
} from "../../../../shared/testing/ui";
import {
	EntityScopeContextProvider,
	entityPickerHint,
	type EntityScopeValue,
} from "../../state/entityScopeContext";
import { EntityPicker } from "./EntityPicker";
import type { EntityMetadata } from "../../api/pptbClient";
import { rootHasContent } from "../../../../app/hooks/useChangeEntity";

afterEach(() => {
	cleanup();
	removeHost();
});

const entity = (logical: string, display: string, set: string) =>
	({
		LogicalName: logical,
		DisplayName: { UserLocalizedLabel: { Label: display } },
		EntitySetName: set,
	}) as unknown as EntityMetadata;
const ENTITIES = [
	entity("account", "Account", "accounts"),
	entity("contact", "Contact", "contacts"),
	entity("cr8a1_project", "Project", "cr8a1_projects"),
];

const scope = (over: Partial<EntityScopeValue> = {}): EntityScopeValue => ({
	accessLoading: false,
	noAccessMode: false,
	chip: null,
	entities: ENTITIES,
	entitiesLoading: false,
	entitiesError: null,
	hasScope: true,
	changeEntity: () => {},
	...over,
});

const show = (value: string | null, onPick = vi.fn(), over: Partial<EntityScopeValue> = {}) =>
	render(
		createElement(
			EntityScopeContextProvider,
			{ value: scope(over) },
			createElement(EntityPicker, { value, onPick, ariaLabel: "Entity" }),
		),
	);
const input = () => document.querySelector<HTMLInputElement>('[role="combobox"]');
const options = () =>
	[...document.querySelectorAll<HTMLElement>('[role="option"]')].map((o) => o.textContent);

describe("the entity picker (#280)", () => {
	it("each option is the display name, then the logical name and entity set", async () => {
		installHost();
		await show(null);
		await flush(5);
		await click(input());
		await flush(3);
		expect(options()).toEqual([
			"Account account · accounts",
			"Contact contact · contacts",
			"Project cr8a1_project · cr8a1_projects",
		]);
	});

	it("typing matches the display name, the logical name or the entity set", async () => {
		installHost();
		await show(null);
		await flush(5);
		await click(input());
		await typeInto(input(), "projects");
		await flush(3);
		expect(options()).toEqual(["Project cr8a1_project · cr8a1_projects"]);
		await typeInto(input(), "CONT");
		await flush(3);
		expect(options()).toEqual(["Contact contact · contacts"]);
	});

	it("shows the query's entity by display name, and an entity outside the scope by logical name (#57)", async () => {
		installHost();
		await show("contact");
		await flush(5);
		expect(input()?.value).toBe("Contact");
		cleanup();
		await show("new_outside");
		await flush(5);
		expect(input()?.value).toBe("new_outside");
	});

	it("picking another entity reports it; the picker keeps showing the query's entity", async () => {
		installHost();
		const onPick = vi.fn();
		await show("account", onPick);
		await flush(5);
		await click(input());
		await flush(3);
		await click(
			[...document.querySelectorAll<HTMLElement>('[role="option"]')].find((o) =>
				o.textContent?.startsWith("Contact"),
			),
		);
		await flush(3);
		expect(onPick).toHaveBeenCalledWith("contact");
		// The change may still be asked about (or cancelled): the query's entity until it happens
		expect(input()?.value).toBe("Account");
	});

	it("says why the list is empty: no scope, then no connection", async () => {
		installHost();
		await show(null, vi.fn(), { entities: [], hasScope: false });
		await flush(5);
		await click(input());
		await flush(3);
		expect(options()).toEqual(["Choose a scope to list entities"]);
		cleanup();
		removeHost();
		installHost({ connection: null });
		await show(null);
		await flush(5);
		await click(input());
		await flush(3);
		expect(options()).toEqual(["Not connected"]);
	});
});

describe("what's typed (PPTB check)", () => {
	it("survives a re-render with an equal but new list of entities", async () => {
		installHost();
		await show("account");
		await flush(5);
		await click(input());
		await typeInto(input(), "cont");
		await flush(3);
		// The provider re-renders with a copy of the same list
		await render(
			createElement(
				EntityScopeContextProvider,
				{ value: scope({ entities: [...ENTITIES] }) },
				createElement(EntityPicker, {
					value: "account",
					onPick: vi.fn(),
					ariaLabel: "Entity",
				}),
			),
		);
		await flush(3);
		expect(input()?.value).toBe("cont");
	});
});

describe("typing in a picker that shows the query's entity (#450)", () => {
	it("keeps text that starts no entity's name, and filters by it", async () => {
		installHost();
		const onPick = vi.fn();
		await show("account", onPick);
		await flush(5);
		await click(input());
		// Fluent clears the selection for these and reports it as an option select with no value
		for (const [typed, found] of [
			["cr8a1", ["Project cr8a1_project · cr8a1_projects"]],
			["ontact", ["Contact contact · contacts"]],
			["zzz", ["No entities found"]],
		] as const) {
			await typeInto(input(), typed);
			await flush(3);
			expect(input()?.value).toBe(typed);
			expect(options()).toEqual(found);
		}
		expect(onPick).not.toHaveBeenCalled();
	});

	it("selects the entity's name when it gets the focus, so typing replaces it", async () => {
		installHost();
		await show("account");
		await flush(5);
		await act(async () => {
			input()?.focus();
			await new Promise((r) => requestAnimationFrame(() => r(undefined)));
		});
		expect([input()?.selectionStart, input()?.selectionEnd]).toEqual([0, "Account".length]);
	});
});

describe("leaving the picker, and opening it by click (#450 review)", () => {
	const press = async (key: string) => {
		await act(async () => {
			input()?.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true }));
		});
		await flush(3);
	};
	const frame = () =>
		act(() => new Promise<void>((resolve) => requestAnimationFrame(() => resolve())));

	it.each([["account"], [null]])(
		"Tab or Enter in a cleared field picks nothing (entity %s); after an arrow key it does",
		async (value) => {
			installHost();
			const onPick = vi.fn();
			await show(value, onPick);
			await flush(5);
			for (const key of ["Tab", "Enter"]) {
				await click(input());
				await typeInto(input(), "z");
				await typeInto(input(), "");
				await flush(3);
				await press(key);
				expect(onPick).not.toHaveBeenCalled();
			}
			await click(input());
			await typeInto(input(), "z");
			await typeInto(input(), "");
			await press("ArrowDown");
			await press("Enter");
			expect(onPick).toHaveBeenCalledOnce();
		},
	);

	it("selects the name again when a click opens the list, but never what's being typed", async () => {
		installHost();
		await show("account");
		await flush(5);
		await act(async () => input()?.focus());
		await frame();
		input()?.setSelectionRange(7, 7); // where a click puts the cursor
		await click(input());
		await frame();
		expect([input()?.selectionStart, input()?.selectionEnd]).toEqual([0, "Account".length]);

		await press("Escape");
		// The first letter opens the list too, and is in the field before the next frame
		const setValue = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value")!.set!;
		await act(async () => {
			const field = input()!;
			field.dispatchEvent(new KeyboardEvent("keydown", { key: "c", bubbles: true }));
			setValue.call(field, "c");
			field.dispatchEvent(new Event("input", { bubbles: true }));
			field.setSelectionRange(1, 1);
		});
		expect(input()?.getAttribute("aria-expanded")).toBe("true");
		await frame();
		expect([input()?.value, input()?.selectionStart]).toEqual(["c", 1]);
	});
});

describe("a list that couldn't load (#280 review)", () => {
	it("says so in the list and in the hint, instead of 'No entities found'", async () => {
		installHost();
		await show(null, vi.fn(), { entities: [], entitiesError: "HTTP 403" });
		await flush(5);
		await click(input());
		await flush(3);
		expect(options()).toEqual(["Couldn't load the entities"]);
		expect(entityPickerHint(scope({ entities: [], entitiesError: "HTTP 403" }))).toBe(
			"Couldn't load the entities: HTTP 403",
		);
	});
});

describe("what counts as content under the root (#280 decision 2)", () => {
	const root = (over: Record<string, unknown> = {}) =>
		({
			entity: { attributes: [], orders: [], filters: [], links: [], ...over },
		}) as never;
	it("attributes, all attributes, sorts, filters and link-entities do; an empty root doesn't", () => {
		expect(rootHasContent(null)).toBe(false);
		expect(rootHasContent(root())).toBe(false);
		expect(rootHasContent(root({ attributes: [{}] }))).toBe(true);
		expect(rootHasContent(root({ allAttributes: { enabled: true } }))).toBe(true);
		expect(rootHasContent(root({ orders: [{}] }))).toBe(true);
		expect(rootHasContent(root({ filters: [{}] }))).toBe(true);
		expect(rootHasContent(root({ links: [{}] }))).toBe(true);
	});
});
