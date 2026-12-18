/**
 * Choosing or changing a condition's attribute keeps its operator while the new attribute's Operator
 * list has it (#282, owner decision of 2026-12-15), so a new condition is attribute, then value. The
 * value goes either way. An attribute whose type isn't known, and clearing the attribute, keep it too.
 */
import { createElement } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
	cleanup,
	click,
	flush,
	installHost,
	removeHost,
	render,
	typeInto,
} from "../../../../../../shared/testing/ui";
import { parseFetchXml } from "../../../../model/fetchxmlParser";
import { clearMetadataCache } from "../../../../api/dataverseMetadata";
import { metadataCache } from "../../../../state/cache";
import type { AttributeMetadata } from "../../../../api/pptbClient";
import { ConditionEditor } from "./ConditionEditor";

afterEach(() => {
	cleanup();
	removeHost();
	clearMetadataCache();
	metadataCache.clear();
});

const attribute = (LogicalName: string, AttributeType: string, rest = {}) =>
	({
		LogicalName,
		SchemaName: LogicalName,
		AttributeType,
		DisplayName: { UserLocalizedLabel: { Label: LogicalName.toUpperCase() } },
		IsValidForAdvancedFind: { Value: true },
		...rest,
	}) as unknown as AttributeMetadata;

const ATTRIBUTES = [
	attribute("name", "String"),
	attribute("telephone1", "String"),
	attribute("revenue", "Money"),
	attribute("createdon", "DateTime"),
	attribute("birthdate", "DateTime"),
];

async function show(condition: string, known = true) {
	installHost({
		dataverseAPI: known ? undefined : { queryData: () => new Promise(() => {}) },
	});
	clearMetadataCache();
	metadataCache.clear();
	if (known) metadataCache.setEntityAttributes("account__all", ATTRIBUTES);
	for (const [name, behaviour] of [
		["createdon", "UserLocal"],
		["birthdate", "DateOnly"],
	])
		metadataCache.setEntityAttributes(`account_${name}_detailed`, [
			attribute(name, "DateTime", { DateTimeBehavior: { Value: behaviour } }),
		]);
	const onUpdate = vi.fn();
	const fetch = parseFetchXml(
		`<fetch><entity name="account"><filter>${condition}</filter></entity></fetch>`,
	).fetchNode!;
	await render(
		createElement(ConditionEditor, {
			node: fetch.entity.filters[0].conditions[0],
			entityName: "account",
			fetchQuery: fetch,
			findings: [],
			onUpdate,
		}),
	);
	await flush(5);
	return onUpdate;
}
const field = () =>
	document.querySelector<HTMLInputElement>("[data-first-field] input[role=combobox]");
const pick = async (name: string) => {
	await click(field());
	// Searched by name, as a person would: the list starts filtered to the current attribute
	await typeInto(field(), name);
	const option = [...document.querySelectorAll<HTMLElement>('[role="option"]')].find(
		(o) => o.querySelectorAll(":scope > span > span")[1]?.textContent === name,
	);
	await click(option);
	await flush(5);
};

describe("a condition's operator when its attribute changes (#282)", () => {
	it.each([
		["a new condition", `<condition attribute="" operator="eq" />`, "name", true],
		[
			"another text attribute",
			`<condition attribute="name" operator="like" value="a%" />`,
			"telephone1",
			true,
		],
		[
			"a type without it",
			`<condition attribute="name" operator="like" value="a%" />`,
			"revenue",
			false,
		],
		[
			"a date with a time",
			`<condition attribute="name" operator="last-x-hours" value="3" />`,
			"createdon",
			true,
		],
		[
			"a date-only one, for an operator in hours",
			`<condition attribute="createdon" operator="last-x-hours" value="3" />`,
			"birthdate",
			false,
		],
	])("%s", async (_, condition, name, kept) => {
		const onUpdate = await show(condition);
		await pick(name);
		const calls = onUpdate.mock.calls.map((c) => c[0] as Record<string, unknown>);
		// Typing over an attribute clears it first (Fluent's Combobox): the operator has to survive that
		for (const cleared of calls.slice(0, -1)) {
			expect(cleared.attribute).toBeUndefined();
			expect("operator" in cleared).toBe(false);
		}
		const updates = calls.at(-1)!;
		expect(updates).toMatchObject({ attribute: name, value: undefined });
		expect("value" in updates).toBe(true);
		// Kept: not written at all. Cleared: written as undefined.
		expect("operator" in updates).toBe(!kept);
		expect(updates.operator).toBeUndefined();
	});

	it("comparing to another attribute starts over, and stays in that mode", async () => {
		const onUpdate = await show(
			`<condition attribute="name" operator="eq" valueof="telephone1" />`,
		);
		await pick("revenue");
		expect(onUpdate).toHaveBeenCalledWith({
			attribute: "revenue",
			value: undefined,
			valueof: "",
		});
	});

	it("clearing the attribute leaves the operator", async () => {
		const onUpdate = await show(`<condition attribute="name" operator="like" value="a%" />`);
		await click(document.querySelector("[data-first-field] .fui-Combobox__clearIcon"));
		expect(onUpdate).toHaveBeenCalledTimes(1);
		const updates = onUpdate.mock.calls[0][0] as Record<string, unknown>;
		expect(updates.attribute).toBeUndefined();
		expect("operator" in updates).toBe(false);
	});
});
