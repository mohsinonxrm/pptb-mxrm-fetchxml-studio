/**
 * A saved view's record names (uiname, uitype) follow the condition's value (#283, owner decision
 * A): changing the value or the attribute drops them, so the tree never names the wrong record.
 */
import { describe, expect, it } from "vitest";
import { parseFetchXml } from "../model/fetchxmlParser";
import { generateFetchXml } from "../model/fetchxml";
import type { ConditionNode } from "../model/nodes";
import { builderReducer, initialState, type BuilderState } from "./builderReducer";

const GUID = "{3f2b1c9a-0d4e-4f5a-8b6c-7d8e9f0a1b2c}";
const OTHER = "{11111111-2222-3333-4444-555555555555}";
const XML = `<fetch><entity name="account"><filter>
	<condition attribute="primarycontactid" operator="eq" value="${GUID}" uiname="Rene Valdes" uitype="contact" uihidden="1" />
	<condition attribute="primarycontactid" operator="in">
		<value uiname="Rene Valdes" uitype="contact">${GUID}</value>
		<value uiname="Paul Cannon" uitype="contact">${OTHER}</value>
	</condition>
</filter></entity></fetch>`;

const load = (): BuilderState =>
	builderReducer(initialState, {
		type: "LOAD_FETCHXML",
		fetchNode: parseFetchXml(XML).fetchNode!,
	});
const conditions = (state: BuilderState) => state.fetchQuery!.entity.filters[0].conditions;
/** The generated FetchXML of the eq condition (0) or the in condition (1) */
const written = (state: BuilderState, index: number) =>
	generateFetchXml(state.fetchQuery!).split('operator="in"')[index];
const update = (state: BuilderState, index: number, updates: Partial<ConditionNode>) =>
	builderReducer(state, {
		type: "UPDATE_NODE",
		nodeId: conditions(state)[index].id,
		updates,
	});

describe("record names after a condition edit (#283, owner decision A)", () => {
	it("drops the condition's uiname and uitype when its value changes, and keeps the rest", () => {
		const state = update(load(), 0, { value: OTHER });
		expect(conditions(state)[0].extraAttributes).toEqual({ uihidden: "1" });
		expect(written(state, 0)).not.toContain("Rene Valdes");
		expect(written(state, 0)).toContain('uihidden="1"');
	});

	it("drops them when the attribute changes", () => {
		const state = update(load(), 0, { attribute: "parentcustomerid" });
		expect(conditions(state)[0].extraAttributes).toEqual({ uihidden: "1" });
	});

	it("keeps them when the value and attribute stay (another field, or the same value)", () => {
		let state = update(load(), 0, { operator: "ne" });
		state = update(state, 0, { value: GUID });
		expect(conditions(state)[0].extraAttributes).toEqual({
			uiname: "Rene Valdes",
			uitype: "contact",
			uihidden: "1",
		});
	});

	it("keeps what an update writes itself", () => {
		const state = update(load(), 0, {
			value: OTHER,
			extraAttributes: { uiname: "Paul Cannon", uitype: "contact" },
		});
		expect(conditions(state)[0].extraAttributes).toEqual({
			uiname: "Paul Cannon",
			uitype: "contact",
		});
	});

	it("keeps a <value>'s own attributes while the value stays, and drops a removed value's", () => {
		const state = update(load(), 1, { value: [OTHER] });
		expect(conditions(state)[1].valueAttributes).toEqual({
			[OTHER]: { uiname: "Paul Cannon", uitype: "contact" },
		});
		expect(written(state, 1)).toContain("Paul Cannon");
		expect(written(state, 1)).not.toContain("Rene Valdes");
	});

	it("drops every <value>'s record name when the attribute changes", () => {
		const state = update(load(), 1, { attribute: "parentcustomerid" });
		expect(conditions(state)[1].valueAttributes).toBeUndefined();
		expect(written(state, 1)).not.toContain("uiname");
	});
});
