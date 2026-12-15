/**
 * The selected node follows the query (#283 review): an action that changes the query and keeps the
 * selection stores the selected node's copy from the new query, never the old one. A stale copy made
 * the tree toolbar's second Select attributes… show the first one's picks unticked (and drop them on
 * Apply), and its Delete miss a link-entity's new items.
 */
import { describe, expect, it } from "vitest";
import { parseFetchXml } from "../model/fetchxmlParser";
import { findNodeById, builderReducer, initialState, type BuilderState } from "./builderReducer";
import type { NodeId } from "../model/nodes";

const XML = `<fetch><entity name="account"><attribute name="name" />
	<filter><condition attribute="statecode" operator="eq" value="0" /></filter>
	<link-entity name="contact" from="parentcustomerid" to="accountid" alias="c">
		<attribute name="fullname" /><order attribute="fullname" />
	</link-entity>
</entity></fetch>`;

const load = (): BuilderState =>
	builderReducer(initialState, {
		type: "LOAD_FETCHXML",
		fetchNode: parseFetchXml(XML).fetchNode!,
	});
const select = (state: BuilderState, nodeId: NodeId) =>
	builderReducer(state, { type: "SELECT_NODE", nodeId });
/** The selected node is the one in the current query, not a copy of an earlier one */
const expectFresh = (state: BuilderState) =>
	expect(state.selectedNode).toBe(findNodeById(state.fetchQuery, state.selectedNodeId!));

describe("the selected node after a change that keeps the selection (#283 review)", () => {
	it("UPDATE_ATTRIBUTES: the selected entity has its new attributes", () => {
		const loaded = load();
		const state = builderReducer(loaded, {
			type: "UPDATE_ATTRIBUTES",
			parentId: loaded.fetchQuery!.entity.id,
			attributeNames: ["name", "statecode"],
		});
		expect(state.selectedNodeId).toBe(loaded.fetchQuery!.entity.id);
		expectFresh(state);
		expect(
			(state.selectedNode as { attributes: { name: string }[] }).attributes.map(
				(a) => a.name,
			),
		).toEqual(["name", "statecode"]);
	});

	it("UPDATE_ATTRIBUTES: a selected attribute it removes is no longer selected", () => {
		const loaded = load();
		const attribute = loaded.fetchQuery!.entity.attributes[0];
		const state = builderReducer(select(loaded, attribute.id), {
			type: "UPDATE_ATTRIBUTES",
			parentId: loaded.fetchQuery!.entity.id,
			attributeNames: [],
		});
		expect(state.selectedNodeId).toBeNull();
		expect(state.selectedNode).toBeNull();
	});

	it("SET_SORT: a selected link-entity whose sort the new one replaced has no sort", () => {
		const loaded = load();
		const link = loaded.fetchQuery!.entity.links[0];
		const state = builderReducer(select(loaded, link.id), {
			type: "SET_SORT",
			plan: { spec: { attribute: "name" } },
			descending: false,
			isMultiSort: false,
		});
		expect(state.selectedNodeId).toBe(link.id);
		expectFresh(state);
		expect((state.selectedNode as typeof link).orders).toEqual([]);
	});

	it("SET_SORT: a selected sort it replaced leaves the root selected, as the column filters do", () => {
		const loaded = load();
		const order = loaded.fetchQuery!.entity.links[0].orders[0];
		const state = builderReducer(select(loaded, order.id), {
			type: "SET_SORT",
			plan: { spec: { attribute: "name" } },
			descending: false,
			isMultiSort: false,
		});
		expect(state.selectedNodeId).toBe(state.fetchQuery!.entity.id);
		expectFresh(state);
	});

	it("UPDATE_NODE: a selected filter has the condition's change", () => {
		const loaded = load();
		const filter = loaded.fetchQuery!.entity.filters[0];
		const state = builderReducer(select(loaded, filter.id), {
			type: "UPDATE_NODE",
			nodeId: filter.conditions[0].id,
			updates: { value: "1" },
		});
		expectFresh(state);
		expect((state.selectedNode as typeof filter).conditions[0].value).toBe("1");
	});
});
