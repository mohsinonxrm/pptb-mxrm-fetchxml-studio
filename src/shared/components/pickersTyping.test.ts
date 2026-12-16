/**
 * Typing in the searchable pickers (#460): it searches what the list shows and changes nothing until
 * an option is picked. Fluent reports typing, Enter on "nothing found" and the clear button through
 * the same event, and the pickers took the first two for a choice: the text was erased and the value
 * cleared.
 */
import { act, createElement, useState, type ReactElement } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { AttributePicker } from "./AttributePicker";
import { BooleanValuePicker } from "./BooleanValuePicker";
import { OptionSetValuePicker } from "./OptionSetValuePicker";
import { RelationshipPicker } from "./RelationshipPicker";
import { SolutionPicker } from "../../features/fetchxml/ui/Dialogs/SolutionPicker";
import { metadataCache } from "../../features/fetchxml/state/cache";
import type { AttributeMetadata, Solution } from "../../features/fetchxml/api/pptbClient";
import { cleanup, click, flush, installHost, removeHost, render, typeInto } from "../testing/ui";

const label = (text: string) => ({ UserLocalizedLabel: { Label: text } });
const attribute = (LogicalName: string, display: string, extra: object = {}) =>
	({
		LogicalName,
		SchemaName: LogicalName,
		DisplayName: label(display),
		AttributeType: "String",
		...extra,
	}) as unknown as AttributeMetadata;

const input = () => document.querySelector<HTMLInputElement>('[role="combobox"]')!;
const options = () => [...document.querySelectorAll('[role="option"]')].map((o) => o.textContent);
const press = async (key: string) => {
	await act(async () => {
		input().dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true }));
	});
	await flush(3);
};
/** A picker with real state: what onChange gets is the next value */
async function show<T>(
	initial: T,
	picker: (value: T, onChange: (next: T) => void) => ReactElement,
): Promise<ReturnType<typeof vi.fn>> {
	const onChange = vi.fn();
	const Host = () => {
		const [value, setValue] = useState(initial);
		return picker(value, (next) => {
			onChange(next);
			setValue(() => next);
		});
	};
	await render(createElement(Host));
	await flush(5);
	return onChange;
}
/** Opens the list, as a click does, and types over the value */
const search = async (text: string) => {
	await click(input());
	await typeInto(input(), text);
	await flush(3);
};

beforeEach(() => {
	metadataCache.clear();
	installHost();
	metadataCache.setEntityAttributes("account__all", [
		attribute("name", "Account Name"),
		attribute("accountnumber", "Account Number"),
		attribute("address1_city", "City"),
	]);
	metadataCache.setEntityAttributes("account_statuscode_optionset", [
		attribute("statuscode", "Status Reason", {
			AttributeType: "Status",
			OptionSet: {
				Options: [
					{ Value: 0, Label: label("None yet") },
					{ Value: 1, Label: label("Active") },
					{ Value: 2, Label: label("Inactive") },
				],
			},
		}),
	]);
	metadataCache.setEntityAttributes("account_donotemail_optionset", [
		attribute("donotemail", "Email", {
			AttributeType: "Boolean",
			OptionSet: {
				TrueOption: { Value: 1, Label: label("Do Not Allow") },
				FalseOption: { Value: 0, Label: label("Allow") },
			},
		}),
	]);
});

afterEach(() => {
	cleanup();
	removeHost();
	metadataCache.clear();
});

describe("the attribute picker", () => {
	const showAttribute = (value: string) =>
		show(value, (v, onChange) =>
			createElement(AttributePicker, { entityLogicalName: "account", value: v, onChange }),
		);

	it("finds attributes by display name or logical name, and picks with Enter", async () => {
		const onChange = await showAttribute("");
		await search("account nu");
		expect(options()).toEqual(["Account Number (accountnumber)"]);
		await typeInto(input(), "address1");
		await flush(3);
		expect(options()).toEqual(["City (address1_city)"]);
		await press("ArrowDown");
		await press("Enter");
		expect(onChange.mock.calls).toEqual([["address1_city"]]);
		expect(input().value).toBe("City (address1_city)");
	});

	it("keeps the attribute while typing, and shows it again when left", async () => {
		const onChange = await showAttribute("name");
		await search("address1");
		expect(input().value).toBe("address1");
		await press("Escape");
		expect(input().value).toBe("Account Name (name)");
		expect(onChange).not.toHaveBeenCalled();
	});

	it("Enter or a click on 'No attributes match your search' changes nothing", async () => {
		const onChange = await showAttribute("name");
		await search("zzz");
		expect(options()).toEqual(["No attributes match your search."]);
		await click(document.querySelector('[role="option"]'));
		expect(onChange).not.toHaveBeenCalled();
		await search("zzz");
		await press("ArrowDown");
		await press("Enter");
		expect(onChange).not.toHaveBeenCalled();
		expect(input().value).toBe("Account Name (name)");
	});

	it("lists every attribute when opened on the one that's set", async () => {
		await showAttribute("name");
		await click(input());
		await flush(3);
		expect(options()).toHaveLength(3);
	});

	it("the clear button clears it", async () => {
		const onChange = await showAttribute("name");
		await click(document.querySelector(".fui-Combobox__clearIcon"));
		expect(onChange.mock.calls).toEqual([[""]]);
		expect(input().value).toBe("");
	});
});

describe("the choice and two-option pickers", () => {
	it("a choice: typing keeps the value, 0 included; a pick and the clear button change it", async () => {
		const onChange = await show<number | undefined>(0, (value, change) =>
			createElement(OptionSetValuePicker, {
				entityLogicalName: "account",
				attributeLogicalName: "statuscode",
				value,
				onChange: change,
			}),
		);
		expect(input().value).toBe("None yet - 0");
		await search("2");
		expect([input().value, options()]).toEqual(["2", ["Inactive - 2"]]);
		expect(onChange).not.toHaveBeenCalled();
		await press("ArrowDown");
		await press("Enter");
		expect(onChange.mock.calls).toEqual([[2]]);
		await click(document.querySelector(".fui-Combobox__clearIcon"));
		expect(onChange.mock.calls).toEqual([[2], [undefined]]);
	});

	it("a two-option value: the same", async () => {
		const onChange = await show<boolean | string | undefined>("0", (value, change) =>
			createElement(BooleanValuePicker, {
				entityLogicalName: "account",
				attributeLogicalName: "donotemail",
				value,
				onChange: change,
			}),
		);
		expect(input().value).toBe("Allow - false");
		await search("not");
		expect(options()).toEqual(["Do Not Allow - true"]);
		expect(onChange).not.toHaveBeenCalled();
		await press("ArrowDown");
		await press("Enter");
		expect(onChange.mock.calls).toEqual([[true]]);
	});
});

describe("the relationship and solution pickers", () => {
	it("a relationship: the first search isn't erased", async () => {
		removeHost();
		installHost({
			dataverseAPI: {
				queryData: async (query: unknown) => ({
					value: String(query).includes("ManyToOneRelationships")
						? [
								{
									SchemaName: "account_primary_contact",
									ReferencingEntity: "account",
									ReferencingAttribute: "primarycontactid",
									ReferencedEntity: "contact",
									ReferencedAttribute: "contactid",
								},
								{
									SchemaName: "user_accounts",
									ReferencingEntity: "account",
									ReferencingAttribute: "owninguser",
									ReferencedEntity: "systemuser",
									ReferencedAttribute: "systemuserid",
								},
							]
						: [],
				}),
			},
		});
		const onChange = await show<string>("", (value, change) =>
			createElement(RelationshipPicker, {
				entityLogicalName: "account",
				value,
				onChange: (rel) => change(rel.schemaName),
			}),
		);
		await act(() => vi.waitFor(() => expect(input()).toBeTruthy()));
		await search("user_acc");
		await press("ArrowDown");
		await press("Enter");
		expect(onChange.mock.calls).toEqual([["user_accounts"]]);
		await search("primarycontact");
		expect(input().value).toBe("primarycontact");
		expect(options()).toHaveLength(1);
	});

	it("a solution: typing searches and keeps the solution; None removes it", async () => {
		const solution = (solutionid: string, friendlyname: string, uniquename: string) =>
			({ solutionid, friendlyname, uniquename }) as Solution;
		const core = solution("1", "Sales Core", "contoso_sales");
		const onChange = await show<Solution | null>(core, (selectedSolution, change) =>
			createElement(SolutionPicker, {
				solutions: [core, solution("2", "Service", "contoso_service")],
				selectedSolution,
				onSolutionChange: change,
			}),
		);
		await search("contoso_serv");
		expect(options()).toHaveLength(1);
		expect(onChange).not.toHaveBeenCalled();
		await press("Escape");
		expect(input().value).toBe("Sales Core");
		await click(input());
		await flush(3);
		await click(document.querySelector('[role="option"]'));
		expect(onChange.mock.calls).toEqual([[null]]);
		expect(input().value).toBe("");
	});
});
