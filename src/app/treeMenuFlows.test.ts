/**
 * The query tree's one menu in the whole tool (#282, #305, owner decisions of 2026-12-15): right-click,
 * Shift+F10, the Menu key, the row's More actions button and the toolbar's Add show the same items;
 * an add puts focus in the new node's first field, wherever Properties are; a toast offers Undo for
 * the last change only; Delete never asks first.
 */
import { act } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { renderApp, type AppHarness } from "../shared/testing/app";
import { clearMetadataCache } from "../features/fetchxml/api/dataverseMetadata";
import { metadataCache } from "../features/fetchxml/state/cache";
import { sampleTables } from "../shared/testing/fakeDataverse";
import {
	button,
	cleanup,
	click,
	expectDisabledWithReason,
	flush,
	menuItemLabel,
	openDialog,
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

const originalWidth = window.innerWidth;
afterEach(() => {
	cleanup();
	removeHost();
	Object.defineProperty(window, "innerWidth", { configurable: true, value: originalWidth });
});

const FLOW_TIMEOUT = 120000;
const QUERY =
	"<fetch count='50'><entity name='account'><attribute name='name'/><order attribute='name'/>" +
	"<filter type='and'><condition attribute='statecode' operator='eq' value='0'/>" +
	"<filter type='or'><condition attribute='name' operator='like' value='a%'/></filter></filter>" +
	"<link-entity name='contact' from='parentcustomerid' to='accountid' alias='c' link-type='outer'><attribute name='fullname'/></link-entity>" +
	"</entity></fetch>";
const PLAIN = "<fetch count='50'><entity name='account'><attribute name='name'/></entity></fetch>";

const AND = "All of these (and)";
const CONTACT = "Contact (c) · outer join";
/** A condition as Add leaves it */
const NEW_CONDITION = "(no attribute) eq";

const rows = () => [...document.querySelectorAll<HTMLElement>('[role="treeitem"]')];
const rowText = (row: Element | null | undefined) =>
	row
		?.querySelector(":scope > .fui-TreeItemLayout .fui-TreeItemLayout__main")
		?.textContent?.trim() ?? "";
const rowsOf = (text: string) => rows().filter((r) => rowText(r) === text);
const rowOf = (text: string) => rowsOf(text)[0] as HTMLElement | undefined;
const layoutOf = (row: HTMLElement | undefined) =>
	row?.querySelector<HTMLElement>(":scope > .fui-TreeItemLayout");
const active = () => document.activeElement as HTMLElement | null;
const settle = (ms = 400) => act(() => new Promise<void>((resolve) => setTimeout(resolve, ms)));
const press = (target: Element | null | undefined, init: KeyboardEventInit) =>
	act(async () => {
		target?.dispatchEvent(
			new KeyboardEvent("keydown", { bubbles: true, cancelable: true, ...init }),
		);
	});

/** Launches the query and dismisses the first-run scope tip, which traps focus */
async function launch(fetchXml = QUERY): Promise<AppHarness> {
	const app = await renderApp({ launch: { fetchXml } });
	await app.waitFor(() => rowText(rows()[1]) === "Account" && !!rowOf("Account Name"));
	if (fetchXml === QUERY) await app.waitFor(() => !!rowOf(CONTACT));
	const gotIt = button("Got it", document);
	if (gotIt) await click(gotIt);
	await app.waitFor(() => !document.querySelector('[role="dialog"][aria-modal="true"]'));
	await settle();
	return app;
}
/** Opens a branch row from the keyboard, if it's closed */
const expand = async (row: HTMLElement | undefined) => {
	if (row?.getAttribute("aria-expanded") === "false") await press(row, { key: "ArrowRight" });
};

// ---- menus

const menu = () => document.querySelector<HTMLElement>('[role="menu"]');
const items = () => [...(menu()?.querySelectorAll<HTMLElement>('[role="menuitem"]') ?? [])];
const item = (label: string) => items().find((i) => menuItemLabel(i) === label);
/** Everything the open menu says, in order: headers, items, and which are off */
const shape = () =>
	[...(menu()?.querySelectorAll('.fui-MenuGroupHeader, [role="menuitem"]') ?? [])].map((e) =>
		e.getAttribute("role") === "menuitem"
			? `${menuItemLabel(e)}${e.getAttribute("aria-disabled") === "true" ? " (off)" : ""}`
			: `[${e.textContent?.trim()}]`,
	);
const toolbarButton = (name: string) =>
	[
		...document.querySelectorAll<HTMLButtonElement>(
			'[role="toolbar"][aria-label="Query tree commands"] button',
		),
	].find(
		(b) =>
			b.textContent?.trim() === name || b.getAttribute("aria-label")?.split(":")[0] === name,
	);

/** Every way to open a row's menu, as a user does */
const HOSTS = {
	"right-click": (row: HTMLElement | undefined) =>
		act(async () => {
			layoutOf(row)?.dispatchEvent(
				new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 5 }),
			);
		}),
	"Shift+F10": async (row: HTMLElement | undefined) => {
		await act(async () => row?.focus());
		await press(row, { key: "F10", shiftKey: true });
	},
	"the Menu key": async (row: HTMLElement | undefined) => {
		await act(async () => row?.focus());
		await press(row, { key: "ContextMenu" });
	},
	"More actions": async (row: HTMLElement | undefined) => {
		await act(async () => {
			layoutOf(row)?.dispatchEvent(new MouseEvent("mouseover", { bubbles: true }));
		});
		const more = layoutOf(row)?.querySelector<HTMLElement>('button[aria-label="More actions"]');
		await act(async () => more?.focus());
		await click(more);
	},
	// The selected row's: selected from the keyboard, then a branch is put back as it was
	"the toolbar's Add": async (row: HTMLElement | undefined) => {
		const open = row?.getAttribute("aria-expanded");
		await act(async () => row?.focus());
		await press(row, { key: "Enter" });
		if (open === "true") await press(row, { key: "ArrowRight" });
		await act(async () => toolbarButton("Add")?.focus());
		await click(toolbarButton("Add"));
	},
};
type Host = keyof typeof HOSTS;
const ROW_HOSTS: Host[] = ["right-click", "Shift+F10", "the Menu key", "More actions"];

const openMenu = async (app: AppHarness, host: Host, row: HTMLElement | undefined) => {
	expect(row, `row for ${host}`).toBeTruthy();
	await HOSTS[host](row);
	await app.waitFor(() => items().length > 0);
	// Fluent moves focus to the first item; its focus finder needs a layout, which jsdom hasn't got
	await act(async () => items()[0].focus());
};
const closeMenu = async (app: AppHarness) => {
	await press(active(), { key: "Escape" });
	await app.waitFor(() => !menu());
	// The focus return takes two frames, sooner than anyone moves on: let it finish
	await settle(100);
};
const choose = async (app: AppHarness, host: Host, row: HTMLElement | undefined, label: string) => {
	await openMenu(app, host, row);
	expect(item(label), `${label} in ${shape().join(", ")}`).toBeTruthy();
	await click(item(label));
	await app.waitFor(() => !menu());
};

// ---- what follows a change

/** The label of the Properties field that has focus ("Attribute"), or "" */
const focusedField = () =>
	(active()?.closest("[data-properties-of]") &&
		active()
			?.closest(".fui-Field")
			?.querySelector("label")
			?.textContent?.replaceAll("*", "")
			.trim()) ||
	"";
const toastUndo = () =>
	[...document.querySelectorAll<HTMLElement>(".fui-Toast button")].find(
		(b) => b.textContent?.trim() === "Undo",
	);
/** Each toast's own text, without its action */
const toastTitles = () => toasts().map((t) => t.replace(/\.\s*Undo\s*\.?$/, "").trim());
const undoStep = () => toolbarButton("Undo")?.getAttribute("aria-label");
/** What the app's announcer says now, for screen readers */
const said = () => document.querySelector('[data-fxs-announcer="polite"]')?.textContent ?? "";

/**
 * Attribute lists that arrive when the test says so: the cached ones are forgotten, and the next
 * requests wait for `release`
 */
const holdAttributes = () => {
	clearMetadataCache();
	metadataCache.clear();
	const api = (window as unknown as { dataverseAPI: { queryData: (q: string) => unknown } })
		.dataverseAPI;
	const answer = api.queryData;
	let release = () => {};
	const held = new Promise<void>((resolve) => (release = resolve));
	let asked = 0;
	api.queryData = async (query: string) => {
		if (/\/Attributes/.test(query)) {
			asked++;
			await held;
		}
		return answer(query);
	};
	return { asked: () => asked, release: () => act(async () => release()) };
};

describe("one menu, five hosts (#282)", () => {
	const EXPECTED: [string, string[]][] = [
		[
			"Account",
			[
				"[Add to Account]",
				"All attributes",
				"Select attributes…",
				"Blank attribute",
				"Order by",
				"Condition (in the existing filter)",
				"Link-entity",
				"Change entity…",
				"Copy FetchXML for this node",
				"Delete (off)",
			],
		],
		[
			"Account Name",
			[
				"[Add to Account]",
				"Add attribute",
				"Filter on this attribute",
				"Order by this attribute (off)",
				"Copy FetchXML for this node",
				"Delete",
			],
		],
		[
			"Sort: Account Name ascending",
			["[Add to Account]", "Add order", "Copy FetchXML for this node", "Delete"],
		],
		[
			AND,
			[
				"[Add to this filter]",
				"Condition",
				"Sub-filter",
				"Link-entity (any/not any/all)",
				"Duplicate",
				"Copy FetchXML for this node",
				"Delete",
			],
		],
		[
			"Status equals Active",
			[
				"[Add to this filter]",
				"Add condition",
				"Sub-filter",
				"Duplicate",
				"Copy FetchXML for this node",
				"Delete",
			],
		],
		[
			CONTACT,
			[
				"[Add to Contact (c)]",
				"All attributes",
				"Select attributes…",
				"Blank attribute",
				"Order by",
				"Filter",
				"Link-entity",
				"Duplicate",
				"Copy FetchXML for this node",
				"Delete",
			],
		],
	];

	it(
		"show the same items for the same row",
		async () => {
			const app = await launch();
			await expand(rowOf(AND));
			await app.waitFor(() => !!rowOf("Status equals Active"));
			for (const [label, all] of EXPECTED) {
				for (const host of ROW_HOSTS) {
					await openMenu(app, host, rowOf(label));
					expect(shape(), `${host} on ${label}`).toEqual(all);
					await closeMenu(app);
				}
				// The toolbar's Add shows the part that adds
				await openMenu(app, "the toolbar's Add", rowOf(label));
				const rest = all.findIndex((l) => /^(Change entity|Duplicate|Copy)/.test(l));
				expect(shape(), `the toolbar's Add on ${label}`).toEqual(all.slice(0, rest));
				await closeMenu(app);
			}
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"Del shows beside Delete, in danger; the root's says why it can't; a row has the gripper and one button",
		async () => {
			const app = await launch();
			await openMenu(app, "More actions", rowOf("Account Name"));
			expect(
				[...layoutOf(rowOf("Account Name"))!.querySelectorAll("button")].map((b) =>
					b.getAttribute("aria-label"),
				),
			).toEqual(["Move", "More actions"]);
			const del = item("Delete")!;
			expect(del.querySelector(".fui-MenuItem__secondaryContent")?.textContent).toBe("Del");
			expect(getComputedStyle(del).color).toMatch(/colorStatusDangerForeground1/);
			await closeMenu(app);

			await openMenu(app, "More actions", rowOf("Account"));
			// Its own Change entity… button stays (#280)
			expect(
				[...(layoutOf(rowOf("Account"))?.querySelectorAll("button") ?? [])].map((b) =>
					b.getAttribute("aria-label"),
				),
			).toEqual(["Change entity…", "More actions"]);
			expectDisabledWithReason(
				item("Delete"),
				"The root entity can't be deleted. Use Change entity… instead",
			);
			await click(item("Delete"));
			expect(rowText(rows()[1])).toBe("Account");
		},
		FLOW_TIMEOUT,
	);

	it(
		"a menu opened from More actions stays while the pointer crosses the tree",
		async () => {
			const app = await launch();
			for (const label of ["Account Name", "Account"]) {
				await openMenu(app, "More actions", rowOf(label));
				const row = rowOf(label)!;
				await act(async () => {
					for (const target of [layoutOf(row)!, row])
						target.dispatchEvent(
							new MouseEvent("mouseout", {
								bubbles: true,
								relatedTarget: rowOf(AND),
							}),
						);
				});
				await flush(5);
				expect(items().length, label).toBeGreaterThan(1);
				expect(
					layoutOf(row)?.querySelector('button[aria-label="More actions"]'),
				).toBeTruthy();
				await closeMenu(app);
			}
		},
		FLOW_TIMEOUT,
	);

	it(
		"More actions leaves the selection alone: deleting another row keeps Properties",
		async () => {
			const app = await launch();
			const selected = () =>
				rowText(rows().find((r) => r.getAttribute("aria-selected") === "true"));
			expect(selected()).toBe("Account");
			await openMenu(app, "More actions", rowOf("Account Name"));
			expect(selected()).toBe("Account");
			await click(item("Delete"));
			await app.waitFor(() => !rowOf("Account Name"));
			expect(selected()).toBe("Account");
			expect(document.querySelector("[data-properties-of]")?.textContent).toContain(
				"Entity set",
			);
			expect(toolbarButton("Add")?.getAttribute("aria-disabled")).not.toBe("true");
			// A right-click still selects the row it opens on
			await openMenu(app, "right-click", rowOf(AND));
			expect(selected()).toBe(AND);
		},
		FLOW_TIMEOUT,
	);

	it(
		"a right-click on an item of More actions doesn't open a second menu",
		async () => {
			const app = await launch();
			await openMenu(app, "More actions", rowOf("Account Name"));
			const event = new MouseEvent("contextmenu", { bubbles: true, cancelable: true });
			await act(async () => {
				item("Add attribute")?.dispatchEvent(event);
			});
			await settle(100);
			expect(document.querySelectorAll('[role="menu"]')).toHaveLength(1);
			expect(event.defaultPrevented).toBe(true);
		},
		FLOW_TIMEOUT,
	);

	it(
		"items that open a dialog say so",
		async () => {
			const app = await launch();
			await openMenu(app, "right-click", rowOf("Account"));
			expect(
				items()
					.filter((i) => i.getAttribute("aria-haspopup") === "dialog")
					.map(menuItemLabel),
			).toEqual(["Select attributes…", "Change entity…"]);
		},
		FLOW_TIMEOUT,
	);

	it(
		"Escape puts focus back: on the row, or on the button in it that opened the menu",
		async () => {
			const app = await launch();
			for (const host of ["Shift+F10", "the Menu key", "right-click"] as const) {
				await openMenu(app, host, rowOf("Account Name"));
				await closeMenu(app);
				await app.waitFor(() => active() === rowOf("Account Name"));
				await settle();
				expect(active(), host).toBe(rowOf("Account Name"));
			}
			await openMenu(app, "More actions", rowOf("Account Name"));
			await closeMenu(app);
			await app.waitFor(() => active()?.getAttribute("aria-label") === "More actions");
			await settle();
			expect(rowOf("Account Name")?.contains(active())).toBe(true);
			expect(toasts()).toEqual([]);
		},
		FLOW_TIMEOUT,
	);

	it(
		"Change entity… opens the root row's picker, as its button does",
		async () => {
			const app = await launch();
			await choose(app, "Shift+F10", rowOf("Account"), "Change entity…");
			const picker = () =>
				document.querySelector<HTMLInputElement>(".fui-PopoverSurface [role=combobox]");
			await app.waitFor(() => !!picker());
			// In the root row, and still open once the menu's focus return has had its turn
			await settle();
			expect(picker()).toBeTruthy();
			expect(
				layoutOf(rowOf("Account"))?.querySelector('button[aria-label="Change entity…"]'),
			).toBeTruthy();
		},
		FLOW_TIMEOUT,
	);
});

describe("after an add (#282)", () => {
	it.each(Object.keys(HOSTS) as Host[])(
		"from %s: the new condition is selected, its Attribute has focus, and the toast undoes it",
		async (host) => {
			const app = await launch();
			await choose(app, host, rowOf(AND), "Condition");
			await app.waitFor(() => focusedField() === "Attribute");
			// Nothing takes it back (the menu's focus return)
			await settle();
			expect(focusedField()).toBe("Attribute");
			expect(active()?.getAttribute("role")).toBe("combobox");
			expect((active() as HTMLInputElement).value).toBe("");
			expect(rowOf(NEW_CONDITION)?.getAttribute("aria-selected")).toBe("true");
			expect(toastTitles()).toEqual(['Added condition to "All of these (and)"']);
			expect(undoStep()).toBe("Undo: Add condition (Ctrl+Z)");

			await click(toastUndo());
			await app.waitFor(() => !rowOf(NEW_CONDITION));
			// Focus isn't left on the toast or the page: the filter's row
			await app.waitFor(() => active() === rowOf(AND));
			expect(undoStep()).toBe("Undo: Nothing to undo");
			// Screen readers hear it, as from the Undo button
			await app.waitFor(() => said() === "Undone: Add condition");
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"with logical names in the tree, the toolbar's Add and the toasts name nodes that way too (#442)",
		async () => {
			const app = await launch();
			const settingsButton = () =>
				document.querySelector<HTMLButtonElement>('button[aria-label="Settings"]');
			await app.waitFor(() => !!settingsButton());
			await click(settingsButton());
			const logical = () =>
				[
					...document.querySelectorAll<HTMLInputElement>(
						'[role="dialog"] input[type="radio"]',
					),
				].find((r) => r.labels?.[0].textContent?.startsWith("Logical names"));
			await app.waitFor(() => !!logical());
			await click(logical());
			await app.waitFor(() => !!rowOf("account"));
			await press(active(), { key: "Escape" });
			await app.waitFor(() => !logical());
			await openMenu(app, "the toolbar's Add", rowOf("account"));
			expect(shape()[0]).toBe("[Add to account]");
			await click(item("Order by"));
			await app.waitFor(() => toastTitles()[0] === 'Added order to "account"');
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"each kind of add goes to its own first field; All attributes to its row",
		async () => {
			const app = await launch();
			const add = async (row: string, label: string, title: string, field: string) => {
				await choose(app, "right-click", rowOf(row), label);
				await app.waitFor(() => toastTitles()[0] === title && focusedField() === field);
				// The field of the new node: the selected one
				expect(
					active()?.closest("[data-properties-of]")?.getAttribute("data-properties-of"),
				).toBe(
					rows()
						.find((r) => r.getAttribute("aria-selected") === "true")
						?.getAttribute("data-fui-tree-item-value"),
				);
				await settle(100);
			};
			await add("Account", "Blank attribute", 'Added attribute to "Account"', "Attribute");
			await add("Account", "Order by", 'Added order to "Account"', "Attribute");
			await add("Account Name", "Add attribute", 'Added attribute to "Account"', "Attribute");
			await add(
				"Account",
				"Condition (in the existing filter)",
				'Added condition to "All of these (and)"',
				"Attribute",
			);
			await add(CONTACT, "Filter", 'Added filter to "Contact (c)"', "Attribute");
			await choose(app, "right-click", rowOf(CONTACT), "All attributes");
			await app.waitFor(
				() => !!rowOf("All attributes") && active() === rowOf("All attributes"),
			);
			expect(active()?.getAttribute("aria-selected")).toBe("true");
			expect(toastTitles()).toEqual(['Added all attributes to "Contact (c)"']);
			// The sample data has no relationships, so that picker can't be used: the field after it
			await add("Account", "Link-entity", 'Added link-entity to "Account"', "Entity");
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"a filter or a sub-filter brings a blank condition, as one step (#305)",
		async () => {
			const app = await launch(PLAIN);
			await choose(app, "right-click", rowOf("Account"), "Filter");
			await app.waitFor(() => focusedField() === "Attribute");
			// Expanded, with the condition inside selected
			expect(rowOf(AND)?.getAttribute("aria-expanded")).toBe("true");
			expect(rowOf(NEW_CONDITION)?.getAttribute("aria-selected")).toBe("true");
			expect(toastTitles()).toEqual(['Added filter to "Account"']);
			expect(undoStep()).toBe("Undo: Add filter (Ctrl+Z)");

			await choose(app, "right-click", rowOf(NEW_CONDITION), "Sub-filter");
			await app.waitFor(() => rowsOf(NEW_CONDITION).length === 2);
			await app.waitFor(() => focusedField() === "Attribute");
			expect(toastTitles()).toEqual(['Added sub-filter to "All of these (and)"']);
			expect(undoStep()).toBe("Undo: Add sub-filter (Ctrl+Z)");
			await click(toastUndo());
			await app.waitFor(() => rowsOf(NEW_CONDITION).length === 1);
			expect(rowsOf(AND)).toHaveLength(1);
			await click(toolbarButton("Undo"));
			await app.waitFor(() => !rowOf(NEW_CONDITION) && !rowOf(AND));
			expect(undoStep()).toBe("Undo: Nothing to undo");
			await click(toolbarButton("Redo"));
			await app.waitFor(() => !!rowOf(NEW_CONDITION));
			expect(rowOf(NEW_CONDITION)?.getAttribute("aria-selected")).toBe("true");
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"doesn't take focus from someone who went on to type somewhere else",
		async () => {
			const app = await launch();
			const elsewhere = document.createElement("input");
			document.body.append(elsewhere);
			await openMenu(app, "right-click", rowOf(AND));
			// Straight on to another field, before focus has moved
			await act(async () => {
				item("Condition")?.click();
				elsewhere.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true }));
				elsewhere.focus();
			});
			await typeInto(elsewhere, "hello");
			await app.waitFor(() => !!rowOf(NEW_CONDITION));
			await act(async () => elsewhere.focus());
			await settle(600);
			expect(active()).toBe(elsewhere);
			elsewhere.remove();
		},
		FLOW_TIMEOUT,
	);

	it(
		"then its attribute, then its value: the operator stays, and the add's toast goes",
		async () => {
			const app = await launch();
			await choose(app, "right-click", rowOf(AND), "Condition");
			await app.waitFor(() => focusedField() === "Attribute");
			expect(toasts()).toHaveLength(1);
			await click(active());
			const option = () =>
				[...document.querySelectorAll<HTMLElement>('[role="option"]')].find((o) =>
					o.textContent?.startsWith("Account Name"),
				);
			await app.waitFor(() => !!option());
			await click(option());
			await app.waitFor(() => !rowOf(NEW_CONDITION));
			// Still Equals (owner decision): only the value is left
			expect(rowOf("Account Name equals")?.getAttribute("aria-selected")).toBe("true");
			// The add isn't the last change any more: nothing left for that Undo to do
			await app.waitFor(() => toasts().length === 0);
			// Choosing it moved no focus
			await settle();
			expect(focusedField()).toBe("Attribute");
		},
		FLOW_TIMEOUT,
	);

	it(
		"waits for attributes that are still loading",
		async () => {
			const app = await launch();
			const attributes = holdAttributes();
			await choose(app, "Shift+F10", rowOf(AND), "Condition");
			await app.waitFor(() => attributes.asked() > 0);
			await settle();
			// Back on the row meanwhile
			expect(active()).toBe(rowOf(AND));
			await attributes.release();
			await app.waitFor(() => focusedField() === "Attribute");
		},
		FLOW_TIMEOUT,
	);

	it.each<[string, (app: AppHarness) => Promise<void>]>([
		[
			"opened another menu and closed it",
			async (app) => {
				// Another row's, which leaves the new condition selected
				await openMenu(app, "More actions", rowOf("Account Name"));
				await closeMenu(app);
			},
		],
		[
			"deleted another row",
			async (app) => {
				await openMenu(app, "More actions", rowOf("Account Name"));
				await click(item("Delete"));
				await app.waitFor(() => !menu() && !rowOf("Account Name"));
			},
		],
	])(
		"doesn't jump to the field when its attributes arrive after the user %s",
		async (_, moveOn) => {
			const app = await launch();
			const attributes = holdAttributes();
			await choose(app, "Shift+F10", rowOf(AND), "Condition");
			await app.waitFor(() => attributes.asked() > 0);
			await settle();
			await moveOn(app);
			await settle();
			const before = active();
			expect(before?.closest('[role="treeitem"]')).toBeTruthy();
			await attributes.release();
			await app.waitFor(
				() =>
					!!document.querySelector(
						"[data-properties-of] [data-first-field] input:not([disabled])",
					),
			);
			await settle();
			expect(active()).toBe(before);
		},
		FLOW_TIMEOUT,
	);

	it(
		"a link-entity starts at Relationship when its entity has some",
		async () => {
			const app = await launch();
			metadataCache.setEntityRelationships("account__all", {
				oneToMany: [],
				manyToOne: [
					{
						SchemaName: "account_primary_contact",
						RelationshipType: "OneToManyRelationship",
						ReferencedEntity: "contact",
						ReferencedAttribute: "contactid",
						ReferencingEntity: "account",
						ReferencingAttribute: "primarycontactid",
						MetadataId: "account_primary_contact",
						IsValidForAdvancedFind: true,
					},
				],
				manyToMany: [],
			});
			await choose(app, "right-click", rowOf("Account"), "Link-entity");
			await app.waitFor(() => focusedField() === "Relationship");
			await settle();
			expect(focusedField()).toBe("Relationship");
		},
		FLOW_TIMEOUT,
	);

	it(
		"opens the Properties drawer on a narrow window, with focus in the field",
		async () => {
			Object.defineProperty(window, "innerWidth", { configurable: true, value: 900 });
			const app = await launch();
			expect(document.querySelector("[data-properties-of]")).toBeNull();
			await choose(app, "Shift+F10", rowOf(AND), "Condition");
			await app.waitFor(() => focusedField() === "Attribute");
			await settle();
			expect(focusedField()).toBe("Attribute");
			const drawer = active()?.closest("[aria-label^='Properties:']");
			expect(drawer?.getAttribute("aria-label")).toBe(
				"Properties: Condition · (no attribute)",
			);
			// With the drawer open already, the next one goes there too
			await choose(app, "Shift+F10", rowOf("Account Name"), "Add attribute");
			await app.waitFor(
				() =>
					focusedField() === "Attribute" &&
					!!active()?.closest("[aria-label='Properties: Attribute · (no attribute)']"),
			);
		},
		FLOW_TIMEOUT,
	);

	it(
		"from the tree's peek, shows the Properties peek with focus in the field",
		async () => {
			const app = await launch();
			const named = (name: string) =>
				document.querySelector<HTMLButtonElement>(`button[aria-label="${name}"]`);
			const peek = (label: string) => document.querySelector(`aside[aria-label="${label}"]`);
			await click(named("Collapse the builder pane"));
			await app.waitFor(() => !!named("Query tree"));
			await click(named("Query tree"));
			await app.waitFor(() => !!peek("Query tree"));
			await choose(app, "Shift+F10", rowOf(AND), "Condition");
			await app.waitFor(() => !!peek("Properties") && focusedField() === "Attribute");
			await settle();
			expect(focusedField()).toBe("Attribute");
			expect(peek("Properties")?.contains(active())).toBe(true);
		},
		FLOW_TIMEOUT,
	);

	it(
		"Select attributes… says what changed, gives focus back to the row, and Undo takes it back",
		async () => {
			const app = await launch();
			const pick = (label: string) =>
				openDialog()?.querySelector<HTMLInputElement>(
					`input[aria-label="Select ${label}"]`,
				);
			const open = async () => {
				await choose(app, "Shift+F10", rowOf("Account"), "Select attributes…");
				await app.waitFor(() => !!pick("Status"));
			};
			// Applied with nothing changed: nothing to say
			await open();
			await click(button("Apply"));
			await app.waitFor(() => !openDialog());
			await settle();
			expect(toasts()).toEqual([]);
			expect(undoStep()).toBe("Undo: Nothing to undo");

			await open();
			await click(pick("Status"));
			await click(button("Apply"));
			await app.waitFor(() => !openDialog() && !!rowOf("Status"));
			expect(toastTitles()).toEqual(['Changed the attributes of "Account"']);
			await app.waitFor(() => active() === rowOf("Account"));
			await click(toastUndo());
			await app.waitFor(() => !rowOf("Status"));
		},
		FLOW_TIMEOUT,
	);
});

describe("the toast (#282)", () => {
	it(
		"quick repeated adds show one toast, for the last; its Undo takes back only that one",
		async () => {
			const app = await launch();
			for (let i = 1; i <= 3; i++) {
				await choose(app, "Shift+F10", rowOf(AND), "Condition");
				await app.waitFor(() => rowsOf(NEW_CONDITION).length === i);
			}
			await choose(app, "Shift+F10", rowOf("Account Name"), "Add attribute");
			await app.waitFor(() => !!rowOf("(no attribute)"));
			await app.waitFor(() => toasts().length === 1);
			expect(toastTitles()).toEqual(['Added attribute to "Account"']);
			await click(toastUndo());
			await app.waitFor(() => !rowOf("(no attribute)"));
			expect(rowsOf(NEW_CONDITION)).toHaveLength(3);
			expect(undoStep()).toBe("Undo: Add condition (Ctrl+Z)");
		},
		FLOW_TIMEOUT,
	);

	it(
		"goes when Ctrl+Z undoes its change, and the step before it stays",
		async () => {
			const app = await launch();
			await choose(app, "Shift+F10", rowOf("Account Name"), "Add attribute");
			await app.waitFor(() => !!rowOf("(no attribute)"));
			await choose(app, "Shift+F10", rowOf(AND), "Condition");
			await app.waitFor(() => !!rowOf(NEW_CONDITION) && toasts().length === 1);
			// With focus in the toast itself: it isn't left on the page
			const undo = toastUndo();
			await act(async () => undo?.focus());
			await press(undo, { key: "z", ctrlKey: true });
			await app.waitFor(() => !rowOf(NEW_CONDITION));
			await app.waitFor(() => toasts().length === 0);
			await app.waitFor(() => active() === rowOf(AND));
			expect(rowOf("(no attribute)")).toBeTruthy();
			expect(undoStep()).toBe("Undo: Add attribute (Ctrl+Z)");
		},
		FLOW_TIMEOUT,
	);
});

describe("Delete, at once (#282, owner decision 1)", () => {
	const HOW: Record<string, (app: AppHarness) => Promise<void>> = {
		"the Delete key": async () => {
			await act(async () => rowOf(AND)?.focus());
			await press(active(), { key: "Delete" });
		},
		"right-click": (app) => choose(app, "right-click", rowOf(AND), "Delete"),
		"More actions": (app) => choose(app, "More actions", rowOf(AND), "Delete"),
		"the toolbar": async () => {
			await click(layoutOf(rowOf(AND))?.querySelector(".fui-TreeItemLayout__main"));
			await click(toolbarButton("Delete"));
		},
	};
	it.each(Object.keys(HOW))(
		"%s: a filter with items inside goes without asking, and Undo brings it all back",
		async (how) => {
			const app = await launch();
			await HOW[how](app);
			await app.waitFor(() => !rowOf(AND));
			expect(openDialog()).toBeUndefined();
			expect(toastTitles()).toEqual(['Deleted "All of these (and)" and 3 items inside it']);
			expect(undoStep()).toBe("Undo: Delete filter (Ctrl+Z)");
			// Focus goes to the next row (#186)
			await app.waitFor(() => active() === rowOf(CONTACT));

			await click(toastUndo());
			await app.waitFor(() => !!rowOf(AND));
			expect(rowOf(AND)?.getAttribute("aria-selected")).toBe("true");
			await app.waitFor(() => active() === rowOf(AND));
			await expand(rowOf(AND));
			await app.waitFor(
				() => !!rowOf("Status equals Active") && !!rowOf("Any of these (or)"),
			);
			expect(undoStep()).toBe("Undo: Nothing to undo");
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);

	it(
		"a row on its own is named as it reads",
		async () => {
			const app = await launch();
			await expand(rowOf(AND));
			await app.waitFor(() => !!rowOf("Status equals Active"));
			await act(async () => rowOf("Status equals Active")?.focus());
			await press(active(), { key: "Delete" });
			await app.waitFor(() => !rowOf("Status equals Active"));
			expect(toastTitles()).toEqual(['Deleted "Status equals Active"']);
			await app.waitFor(() => active() === rowOf("Any of these (or)"));
		},
		FLOW_TIMEOUT,
	);
});

describe("a condition with no attribute yet (#282)", () => {
	it(
		"the tree says what's missing, Run says so instead of sending it (#462), and the Code tab still works",
		async () => {
			const app = await launch(PLAIN);
			await choose(app, "right-click", rowOf("Account"), "Filter");
			await app.waitFor(() => focusedField() === "Attribute");
			expect(
				layoutOf(rowOf(NEW_CONDITION))?.querySelector(
					'[aria-label*="Choose an attribute: a condition needs one"]',
				),
			).toBeTruthy();
			// Run can be chosen, and says why the query isn't sent
			const run = button("Run", document);
			expect(run?.getAttribute("aria-disabled")).not.toBe("true");
			await click(run);
			await app.waitFor(() => !!document.body.textContent?.includes("The query didn't run"));
			expect(app.dataverse.calls.some((c) => /fetchXml/i.test(c))).toBe(false);

			const codeTab = [...document.querySelectorAll<HTMLElement>('[role="tab"]')].find((t) =>
				t.textContent?.trim().startsWith("Code"),
			);
			await click(codeTab);
			await app.waitFor(() => codeTab?.getAttribute("aria-selected") === "true");
			await settle();
			expect(document.body.textContent).not.toContain("couldn't be shown");
			expect(rowOf(NEW_CONDITION)).toBeTruthy();
		},
		FLOW_TIMEOUT,
	);
});

describe("from what's there (#282 part 2, owner decisions of 2026-12-16)", () => {
	/** What the host was asked to put on the clipboard */
	const watchClipboard = () => {
		const copyToClipboard = vi.fn(async (_text: string) => undefined);
		const api = (window as unknown as { toolboxAPI: { utils: Record<string, unknown> } })
			.toolboxAPI;
		api.utils = { ...api.utils, copyToClipboard };
		return copyToClipboard;
	};
	const ctrl = (row: HTMLElement | undefined, key: string, init: KeyboardEventInit = {}) =>
		press(row, { key, ctrlKey: true, ...init });

	it(
		"Filter on this attribute: in the and filter, with the cursor in Value, as one undo step",
		async () => {
			const app = await launch();
			await choose(app, "More actions", rowOf("Account Name"), "Filter on this attribute");
			await app.waitFor(() => focusedField() === "Value");
			const added = rowOf("Account Name equals");
			expect(added?.getAttribute("aria-selected")).toBe("true");
			expect(added?.parentElement?.closest('[role="treeitem"]')).toBe(rowOf(AND));
			expect(toastTitles()).toEqual([`Added condition to "${AND}"`]);
			expect(undoStep()).toMatch(/^Undo: Filter on attribute/);
			await click(toastUndo());
			await app.waitFor(() => !rowOf("Account Name equals"));
			expect(rowOf("Status equals Active")).toBeTruthy();
		},
		FLOW_TIMEOUT,
	);

	it(
		"waits for a number or date attribute's own field, which replaces the plain one (review)",
		async () => {
			const tables = sampleTables();
			const own = {
				numberofemployees: { type: "Integer", label: "Employees" },
				createdon: { type: "DateTime", label: "Created On" },
			};
			for (const [name, rest] of Object.entries(own))
				tables[0].attributes.push({ name, ...rest });
			const app = await renderApp({
				tables,
				launch: {
					fetchXml:
						"<fetch><entity name='account'><attribute name='numberofemployees'/><attribute name='createdon'/></entity></fetch>",
				},
			});
			await app.waitFor(() => !!rowOf("Employees") && !!rowOf("Created On"));
			const gotIt = button("Got it", document);
			if (gotIt) await click(gotIt);
			await settle();

			// The type's own request, held until the test says so
			const api = (
				window as unknown as { dataverseAPI: { queryData: (q: string) => unknown } }
			).dataverseAPI;
			const answer = api.queryData;
			let release = () => {};
			api.queryData = async (query: string) => {
				if (!/Attributes\(LogicalName='\w+'\)\/Microsoft/.test(query)) return answer(query);
				await new Promise<void>((resolve) => (release = resolve));
				return { SchemaName: "x", MaxValue: 100, MinValue: 0, Format: "None" };
			};
			for (const [label, placeholder] of [
				["Employees", "Enter a number"],
				["Created On", "Select date"],
			]) {
				await choose(app, "More actions", rowOf(label), "Filter on this attribute");
				await app.waitFor(() => !!document.querySelector("[data-value-field]"));
				await settle(600);
				// The plain field is there, but it's about to go
				expect(focusedField(), label).toBe("");
				await act(async () => release());
				await app.waitFor(() => focusedField() === "Value");
				await settle();
				expect((active() as HTMLInputElement).placeholder, label).toBe(placeholder);
			}
		},
		FLOW_TIMEOUT,
	);

	it(
		"an or filter goes with the new condition into a new and filter, and back on Undo",
		async () => {
			const app = await launch(
				"<fetch count='50'><entity name='account'><attribute name='name'/><filter type='or'><condition attribute='statecode' operator='eq' value='0'/></filter></entity></fetch>",
			);
			const OR = "Any of these (or)";
			expect(rowOf(AND)).toBeUndefined();
			await choose(app, "Shift+F10", rowOf("Account Name"), "Filter on this attribute");
			await app.waitFor(() => focusedField() === "Value");
			expect(rowOf(OR)?.parentElement?.closest('[role="treeitem"]')).toBe(rowOf(AND));
			await click(toolbarButton("Undo"));
			await app.waitFor(() => !rowOf(AND));
			expect(rowOf(OR)?.parentElement?.closest('[role="treeitem"]')).toBe(rowOf("Account"));
		},
		FLOW_TIMEOUT,
	);

	it(
		"Order by this attribute adds the sort once, then says the query has it",
		async () => {
			const app = await launch(PLAIN);
			await choose(app, "More actions", rowOf("Account Name"), "Order by this attribute");
			await app.waitFor(() => !!rowOf("Sort: Account Name ascending"));
			await app.waitFor(() => focusedField() === "Attribute");
			expect(toastTitles()).toEqual(['Added order to "Account"']);
			await openMenu(app, "More actions", rowOf("Account Name"));
			expectDisabledWithReason(
				item("Order by this attribute"),
				"The query is already sorted by this attribute",
			);
		},
		FLOW_TIMEOUT,
	);

	it(
		"Ctrl+D duplicates the focused row and goes to the copy, so it can be pressed again",
		async () => {
			const app = await launch();
			await expand(rowOf(AND));
			await app.waitFor(() => !!rowOf("Status equals Active"));
			const copies = () => rowsOf("Status equals Active");
			await act(async () => copies()[0].focus());
			await ctrl(copies()[0], "d");
			await app.waitFor(() => copies().length === 2 && active() === copies()[1]);
			expect(copies()[1].getAttribute("aria-selected")).toBe("true");
			expect(toastTitles()).toEqual(['Duplicated "Status equals Active"']);
			expect(undoStep()).toMatch(/^Undo: Duplicate condition/);
			await ctrl(active() ?? undefined, "d");
			await app.waitFor(() => copies().length === 3);
			// Held down, once; another modifier isn't it
			await ctrl(copies()[0], "d", { repeat: true });
			await ctrl(copies()[0], "D", { shiftKey: true });
			await settle(200);
			expect(copies()).toHaveLength(3);
			await click(toastUndo());
			await app.waitFor(() => copies().length === 2);
		},
		FLOW_TIMEOUT,
	);

	it(
		"Ctrl+D does nothing on a row without Duplicate, and says why a join needs an alias first",
		async () => {
			const app = await launch(
				"<fetch count='50'><entity name='account'><attribute name='name'/><order attribute='fullname' entityname='contact'/><link-entity name='contact' from='parentcustomerid' to='accountid' link-type='outer'/></entity></fetch>",
			);
			const before = rows().length;
			await ctrl(rowOf("Account Name"), "d");
			await settle(200);
			expect(rows()).toHaveLength(before);
			expect(toasts()).toEqual([]);
			const join = rows().find((r) => rowText(r).startsWith("Contact ·"));
			await ctrl(join, "d");
			await app.waitFor(() => toasts().length > 0);
			expect(toasts()[0]).toContain(
				"Give this link-entity an alias first: a filter or a sort uses its name",
			);
			expect(rows()).toHaveLength(before);
		},
		FLOW_TIMEOUT,
	);

	it(
		"Copy FetchXML for this node: from the menu and with Ctrl+C, unless text is selected",
		async () => {
			const app = await launch();
			const clipboard = watchClipboard();
			await choose(app, "right-click", rowOf("Account Name"), "Copy FetchXML for this node");
			await app.waitFor(() => clipboard.mock.calls.length === 1);
			expect(clipboard.mock.calls[0][0]).toBe('<attribute name="name" />');
			await app.waitFor(() =>
				toasts().some((t) => t.startsWith(`Copied the FetchXML of "Account Name"`)),
			);
			await ctrl(rowOf(CONTACT), "c");
			await app.waitFor(() => clipboard.mock.calls.length === 2);
			expect(clipboard.mock.calls[1][0]).toMatch(
				/^<link-entity name="contact"[^]*\n {2}<attribute name="fullname" \/>\n<\/link-entity>$/,
			);

			const selection = vi
				.spyOn(window, "getSelection")
				.mockReturnValue({ toString: () => "some text" } as Selection);
			const event = new KeyboardEvent("keydown", {
				key: "c",
				ctrlKey: true,
				bubbles: true,
				cancelable: true,
			});
			await act(async () => {
				rowOf(CONTACT)?.dispatchEvent(event);
			});
			selection.mockRestore();
			expect(event.defaultPrevented).toBe(false);
			expect(clipboard).toHaveBeenCalledTimes(2);
			app.expectClean();
		},
		FLOW_TIMEOUT,
	);
});
