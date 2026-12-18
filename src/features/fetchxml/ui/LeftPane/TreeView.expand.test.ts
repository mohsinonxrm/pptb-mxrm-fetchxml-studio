/**
 * The tree's root after a query replaces the open one (#375): Open view and Parse to tree bring a
 * query with new node ids, and its root entity used to stay collapsed. It opens as on a fresh launch;
 * a root the user collapsed stays collapsed while they edit (the ids don't change).
 */
import { act, createElement, createRef } from "react";
import { createRoot, type Root } from "react-dom/client";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { TreeView, type TreeViewControl } from "./TreeView";
import { parseFetchXml } from "../../model/fetchxmlParser";
import type { FetchNode, NodeId } from "../../model/nodes";

let root: Root;
/** The tree toolbar's handle on the tree (#283) */
const control = createRef<TreeViewControl>();
let container: HTMLDivElement;

beforeEach(() => {
	(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
	Element.prototype.scrollIntoView = () => {};
	container = document.createElement("div");
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => root.unmount());
	container.remove();
});

const selected: NodeId[] = [];
const show = (fetchQuery: FetchNode, selectedNodeId: NodeId | null = null) =>
	act(async () => {
		root.render(
			createElement(
				FluentProvider,
				{ theme: webLightTheme },
				createElement(TreeView, {
					fetchQuery,
					selectedNodeId,
					onNodeSelect: (id) => selected.push(id),
					onAddAttribute: () => {},
					onAddAllAttributes: () => {},
					onAddOrder: () => {},
					onAddFilter: () => {},
					onAddSubfilter: () => {},
					onAddCondition: () => {},
					onAddLinkEntity: () => {},
					onRemoveNode: () => {},
					onFilterOnAttribute: () => {},
					onOrderByAttribute: () => {},
					onDuplicateNode: () => {},
					onCopyNode: () => {},
					onUpdateAttributes: () => {},
					controlRef: control,
				}),
			),
		);
	});

const parse = (xml: string) => parseFetchXml(xml).fetchNode!;
const ACCOUNT = `<fetch><entity name="account"><attribute name="name" /><filter><condition attribute="statecode" operator="eq" value="0" /></filter><order attribute="name" /></entity></fetch>`;
const CONTACT = `<fetch><entity name="contact"><attribute name="fullname" /><order attribute="fullname" /></entity></fetch>`;

const row = (id: NodeId) =>
	container.querySelector<HTMLElement>(`[data-fui-tree-item-value="${CSS.escape(id)}"]`);
const expanded = (id: NodeId) => row(id)?.getAttribute("aria-expanded");
/** Toggle a row the way a click on its chevron does (collapses an open row, opens a closed one) */
const collapse = (id: NodeId) =>
	act(async () => {
		row(id)
			?.querySelector<HTMLElement>(
				":scope > .fui-TreeItemLayout .fui-TreeItemLayout__expandIcon",
			)
			?.click();
	});

describe("a click on a row only selects it (#463)", () => {
	const clickRow = (id: NodeId) =>
		act(async () => {
			row(id)?.querySelector<HTMLElement>(".fui-TreeItemLayout__main")?.click();
		});
	const press = (id: NodeId, key: string) =>
		act(async () => {
			row(id)?.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true }));
		});

	it("leaves an open branch open and a closed one closed; the chevron toggles it", async () => {
		const query = parse(ACCOUNT);
		await show(query);
		const filter = query.entity.filters[0].id;
		for (const state of ["true", "false"]) {
			await collapse(filter);
			expect(expanded(filter)).toBe(state);
			selected.length = 0;
			await clickRow(filter);
			expect(selected).toEqual([filter]);
			expect(expanded(filter)).toBe(state);
		}
	});

	it("so does Enter; the arrow keys open and close it", async () => {
		const query = parse(ACCOUNT);
		await show(query);
		const filter = query.entity.filters[0].id;
		const before = expanded(filter);
		selected.length = 0;
		await press(filter, "Enter");
		expect(selected).toEqual([filter]);
		expect(expanded(filter)).toBe(before);
		await press(filter, "ArrowRight");
		expect(expanded(filter)).toBe("true");
		await press(filter, "Enter");
		expect(expanded(filter)).toBe("true");
		await press(filter, "ArrowLeft");
		expect(expanded(filter)).toBe("false");
	});
});

describe("the tree's root after a query replaces the open one (#375)", () => {
	it("opens the root entity of a query that replaces the open one (Open view, Parse to tree)", async () => {
		const first = parse(ACCOUNT);
		await show(first);
		expect(expanded(first.entity.id)).toBe("true");

		const replaced = parse(CONTACT);
		await show(replaced, replaced.entity.id);
		expect(expanded(replaced.id)).toBe("true");
		expect(expanded(replaced.entity.id)).toBe("true");
		// Its nodes show straight away
		expect(container.textContent).toContain("fullname");
	});

	it("opens it even when the replacing query is the same FetchXML parsed again", async () => {
		const first = parse(ACCOUNT);
		await show(first);
		await collapse(first.entity.id);
		expect(expanded(first.entity.id)).toBe("false");
		const again = parse(ACCOUNT);
		await show(again);
		expect(expanded(again.entity.id)).toBe("true");
	});

	it("opens a new root entity (Change entity gives a new query)", async () => {
		const first = parse(ACCOUNT);
		await show(first);
		const changed = parse(CONTACT);
		await show({ ...changed, entity: { ...changed.entity, attributes: [] } });
		expect(expanded(changed.entity.id)).toBe("true");
	});

	it("keeps a root the user collapsed collapsed when Undo brings its query back (review)", async () => {
		const account = parse(ACCOUNT);
		await show(account);
		await collapse(account.entity.id);
		const contact = parse(CONTACT);
		await show(contact);
		expect(expanded(contact.entity.id)).toBe("true");
		// Undo: the earlier snapshot, with its ids
		await show(account);
		expect(expanded(account.entity.id)).toBe("false");
	});

	it("and when Redo brings it back, until the user opens it again (review)", async () => {
		const account = parse(ACCOUNT);
		await show(account);
		const contact = parse(CONTACT);
		await show(contact);
		await collapse(contact.entity.id);
		await show(account); // Undo
		await show(contact); // Redo
		expect(expanded(contact.entity.id)).toBe("false");
		// Opened again by the user, it opens on the next return too
		await collapse(contact.entity.id); // the chevron toggles: open
		expect(expanded(contact.entity.id)).toBe("true");
		await show(account);
		await collapse(account.entity.id);
		await show(contact);
		expect(expanded(contact.entity.id)).toBe("true");
	});

	it("keeps a root the user collapsed collapsed while they edit (same ids)", async () => {
		const first = parse(ACCOUNT);
		await show(first);
		await collapse(first.entity.id);
		expect(expanded(first.entity.id)).toBe("false");
		// An edit: a new FetchNode object with the same ids
		const edited: FetchNode = {
			...first,
			options: { ...first.options, top: 10 },
			entity: { ...first.entity, attributes: [...first.entity.attributes] },
		};
		await show(edited);
		expect(expanded(first.entity.id)).toBe("false");
	});
});

describe("Expand all and Collapse all with the remembered roots (#283, #375)", () => {
	const run = (command: "expandAll" | "collapseAll") =>
		act(async () => control.current?.[command]());

	it("Collapse all keeps the query open and its root showing, closed, also when the query comes back", async () => {
		const account = parse(ACCOUNT);
		await show(account);
		await run("collapseAll");
		expect(expanded(account.id)).toBe("true");
		expect(expanded(account.entity.id)).toBe("false");
		// Change entity, then Undo: the query row isn't remembered as closed; its root is
		await show(parse(CONTACT));
		await show(account);
		expect(expanded(account.id)).toBe("true");
		expect(expanded(account.entity.id)).toBe("false");
		// A reveal (the same selection again) doesn't close anything either
		await show(account, account.entity.id);
		expect(expanded(account.id)).toBe("true");
	});

	it("Expand all forgets this query's closed rows, so a query row closed by hand opens when it comes back", async () => {
		const account = parse(ACCOUNT);
		await show(account);
		await collapse(account.id);
		expect(expanded(account.id)).toBe("false");
		await run("expandAll");
		expect(expanded(account.id)).toBe("true");
		expect(expanded(account.entity.id)).toBe("true");
		expect(expanded(account.entity.filters[0].id)).toBe("true");
		await show(parse(CONTACT));
		await show(account);
		expect(expanded(account.id)).toBe("true");
		expect(expanded(account.entity.id)).toBe("true");
	});

	it("Expand all keeps what's remembered of another query", async () => {
		const account = parse(ACCOUNT);
		await show(account);
		await collapse(account.entity.id);
		const contact = parse(CONTACT);
		await show(contact);
		await run("expandAll");
		// Undo back to the account query: its root stays as the user left it
		await show(account);
		expect(expanded(account.entity.id)).toBe("false");
	});
});
