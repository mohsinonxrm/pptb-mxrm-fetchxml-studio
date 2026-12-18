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
/** An option as one line: its two lines (#284) as "Name (logical)" or "Label - value" */
const optionText = (o: Element) => {
	const lines = o.querySelectorAll(":scope > span > span");
	if (lines.length !== 2) return o.textContent;
	const [name, second] = [...lines].map((l) => l.textContent);
	return /^(-?\d+|true|false)$/.test(second ?? "")
		? `${name} - ${second}`
		: `${name} (${second})`;
};
const options = () => [...document.querySelectorAll('[role="option"]')].map(optionText);
const press = async (key: string) => {
	await act(async () => {
		input().dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true }));
	});
	await flush(3);
};
/** Leaves the field, as Tab or a click elsewhere does */
const leave = async () => {
	await act(async () => {
		input().dispatchEvent(new FocusEvent("focusout", { bubbles: true }));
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
		attribute("address1_telephone1", "Address 1: Phone"),
		attribute("telephone1", "Main Phone"),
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
		await typeInto(input(), "address1_c");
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
		expect(options()).toHaveLength(5);
	});

	it.each(["Tab", "Enter"])(
		"opening it and leaving with %s changes nothing, also for an attribute not in the list",
		async (key) => {
			for (const value of ["name", "hidden_attr"]) {
				const onChange = await showAttribute(value);
				await click(input());
				await flush(3);
				await press(key);
				await leave();
				expect(onChange).not.toHaveBeenCalled();
				cleanup();
			}
		},
	);

	it("picking the attribute it already has isn't a change", async () => {
		const onChange = await showAttribute("name");
		await search("account na");
		await press("Enter");
		expect(onChange).not.toHaveBeenCalled();
		expect(input().value).toBe("Account Name (name)");
	});

	it("an exact logical name is what Enter picks", async () => {
		const onChange = await showAttribute("");
		await search("telephone1");
		expect(options()).toEqual([
			"Main Phone (telephone1)",
			"Address 1: Phone (address1_telephone1)",
		]);
		await press("Enter");
		expect(onChange.mock.calls).toEqual([["telephone1"]]);
	});

	it("an exact logical name wins over a label that starts with it", async () => {
		metadataCache.setEntityAttributes("account__all", [
			attribute("yominame", "Name Phonetic"),
			attribute("name", "Account Name"),
		]);
		const onChange = await showAttribute("");
		await search("name");
		await press("Enter");
		expect(onChange.mock.calls).toEqual([["name"]]);
	});

	it("deleting the text and leaving clears it; Escape, or typing on, doesn't", async () => {
		const onChange = await showAttribute("name");
		await search("");
		expect(onChange).not.toHaveBeenCalled();
		await press("Escape");
		await leave();
		expect([onChange.mock.calls.length, input().value]).toEqual([0, "Account Name (name)"]);
		await search("");
		await typeInto(input(), "zzz");
		await leave();
		expect([onChange.mock.calls.length, input().value]).toEqual([0, "Account Name (name)"]);
		await search("");
		await leave();
		expect(onChange.mock.calls).toEqual([[""]]);
	});

	it("a click in the text while typing keeps the text", async () => {
		await showAttribute("name");
		await search("acc");
		await click(input()); // the list was open: Fluent closes it
		expect(input().value).toBe("acc");
		await leave();
		expect(input().value).toBe("Account Name (name)");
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
		// The label; the stored value is under it in the list (#284)
		expect(input().value).toBe("None yet");
		await search("2");
		expect([input().value, options()]).toEqual(["2", ["Inactive - 2"]]);
		expect(onChange).not.toHaveBeenCalled();
		await press("ArrowDown");
		await press("Enter");
		expect(onChange.mock.calls).toEqual([[2]]);
		// After a pick too, which is when typing cleared the value
		await search("1");
		expect([input().value, options()]).toEqual(["1", ["Active - 1"]]);
		await press("Escape");
		expect([onChange.mock.calls.length, input().value]).toEqual([1, "Inactive"]);
		await click(document.querySelector(".fui-Combobox__clearIcon"));
		expect(onChange.mock.calls).toEqual([[2], [undefined]]);
	});

	it("a choice that was deactivated stays when the field is opened and left", async () => {
		const onChange = await show<number | undefined>(99, (value, change) =>
			createElement(OptionSetValuePicker, {
				entityLogicalName: "account",
				attributeLogicalName: "statuscode",
				value,
				onChange: change,
			}),
		);
		await click(input());
		await flush(3);
		await press("Tab");
		await leave();
		expect([onChange.mock.calls.length, input().value]).toEqual([0, "99"]);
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
		expect(input().value).toBe("Allow");
		await search("not");
		expect(options()).toEqual(["Do Not Allow - true"]);
		expect(onChange).not.toHaveBeenCalled();
		await press("ArrowDown");
		await press("Enter");
		expect(onChange.mock.calls).toEqual([[true]]);
		// The label that starts with the text, not the first one that has it ("Do Not Allow")
		await search("allow");
		expect(options()).toHaveLength(2);
		await press("Enter");
		expect(onChange.mock.calls).toEqual([[true], [false]]);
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
