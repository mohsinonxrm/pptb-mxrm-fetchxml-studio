/**
 * The condition editor's Operator and value fields (#284, owner decisions of 2026-12-17): the
 * operator reads as the model-driven app does ("Contains", or "Matches pattern" for a pattern), a
 * choice or lookup says where its label text is, and Money values are numbers with the organization's
 * currency symbol, From and To for a range.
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
} from "../../../../../../shared/testing/ui";
import { parseFetchXml } from "../../../../model/fetchxmlParser";
import { clearMetadataCache } from "../../../../api/dataverseMetadata";
import { metadataCache } from "../../../../state/cache";
import { resetDataverseSessionCache } from "../../../../api/sessionCache";
import type { AttributeMetadata } from "../../../../api/pptbClient";
import { ConditionEditor } from "./ConditionEditor";

afterEach(() => {
	cleanup();
	removeHost();
	clearMetadataCache();
	metadataCache.clear();
	resetDataverseSessionCache();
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
	attribute("revenue", "Money"),
	attribute("statuscode", "Status"),
	attribute("statuscodename", "Virtual", { IsValidForAdvancedFind: { Value: false } }),
	attribute("primarycontactid", "Lookup"),
];

async function show(condition: string, { symbol = "€" as string | null } = {}) {
	const queryData = vi.fn(async (...args: unknown[]) =>
		String(args[0]).startsWith("organizations")
			? { value: symbol ? [{ basecurrencyid: { currencysymbol: symbol } }] : [] }
			: new Promise(() => {}),
	);
	installHost({ dataverseAPI: { queryData } });
	metadataCache.setEntityAttributes("account__all", ATTRIBUTES);
	metadataCache.setEntityAttributes("account_revenue_detailed", [
		attribute("revenue", "Money", { MinValue: 0, MaxValue: 100000000000000 }),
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
	return { onUpdate, queryData };
}

/** A Field by its label: its control, hint and the text before the input */
const fieldOf = (label: string) => {
	const field = [...document.querySelectorAll<HTMLElement>(".fui-Field")].find(
		(f) => f.querySelector("label")?.textContent?.replaceAll("*", "").trim() === label,
	);
	return {
		input: field?.querySelector<HTMLInputElement>("input"),
		combobox: field?.querySelector<HTMLElement>('[role="combobox"]'),
		hint: field?.querySelector(".fui-Field__hint")?.textContent ?? undefined,
		before: field?.querySelector(".fui-Input__contentBefore")?.textContent ?? undefined,
	};
};

describe("the Operator field's words (#284)", () => {
	it("Contains after Equals makes the value %text%", async () => {
		const { onUpdate } = await show(
			'<condition attribute="name" operator="eq" value="Contoso" />',
		);
		await click(fieldOf("Operator").combobox);
		const contains = [...document.querySelectorAll<HTMLElement>('[role="option"]')].find(
			(o) => o.textContent === "Contains",
		);
		await click(contains);
		expect(onUpdate).toHaveBeenLastCalledWith(
			expect.objectContaining({ operator: "like", value: "%Contoso%" }),
		);
	});

	it("a value the parser read as a number is a pattern, and the list says so too", async () => {
		await show('<condition attribute="name" operator="like" value="1000" />');
		const operator = fieldOf("Operator").combobox as HTMLInputElement;
		expect(operator.textContent || operator.value).toBe("Matches pattern");
		await click(operator);
		const options = [...document.querySelectorAll('[role="option"]')].map((o) => o.textContent);
		expect(options).toContain("Matches pattern");
		expect(options).not.toContain("Contains");
	});

	it.each([
		['<condition attribute="name" operator="like" value="%Contoso%" />', "Contains"],
		['<condition attribute="name" operator="like" value="Con%" />', "Matches pattern"],
		['<condition attribute="name" operator="not-like" value="%a%" />', "Does not contain"],
		['<condition attribute="name" operator="in"><value>a</value></condition>', "In"],
	])("%s reads %s", async (condition, words) => {
		await show(condition);
		const operator = fieldOf("Operator").combobox;
		expect(operator?.textContent || (operator as HTMLInputElement)?.value).toBe(words);
	});
});

describe("where a choice's or lookup's label text is (#284, owner decision 1)", () => {
	it("names the …name attribute, and how to see it with Advanced Find only on", async () => {
		await show('<condition attribute="statuscode" operator="eq" value="1" />');
		expect(fieldOf("Operator").hint).toContain(
			"To match the label text, filter on statuscodename. It's listed when Advanced Find only is off, in the scope.",
		);
	});

	it("says nothing for text, or where there's no …name attribute", async () => {
		await show('<condition attribute="name" operator="eq" value="a" />');
		expect(fieldOf("Operator").hint ?? "").not.toContain("label text");
		cleanup();
		await show('<condition attribute="primarycontactid" operator="null" />');
		expect(fieldOf("Operator").hint ?? "").not.toContain("label text");
	});
});

describe("Money values (#284, owner decision 4)", () => {
	it("a number field with the organization's currency symbol, every digit kept", async () => {
		const { onUpdate, queryData } = await show(
			'<condition attribute="revenue" operator="gt" value="1000000" />',
		);
		const value = fieldOf("Value");
		expect(value.input?.type).toBe("number");
		expect(value.input?.value).toBe("1000000");
		expect(value.before).toBe("€");
		expect(queryData.mock.calls.map(([q]) => q)).toContain(
			"organizations?$select=organizationid&$expand=basecurrencyid($select=currencysymbol)",
		);
		await typeInto(value.input, "12345678901.23");
		expect(onUpdate).toHaveBeenLastCalledWith({ value: "12345678901.23" });
		await typeInto(value.input, "1e5");
		expect(onUpdate).toHaveBeenLastCalledWith({ value: "100000" });
	});

	it("shows a value from FetchXML as written, and keeps one outside the column's range", async () => {
		const { onUpdate } = await show(
			'<condition attribute="revenue" operator="gt" value="12345678901.23" />',
		);
		const value = fieldOf("Value").input!;
		expect(value.value).toBe("12345678901.23");
		await typeInto(value, "-5");
		await act(async () => value.dispatchEvent(new FocusEvent("blur")));
		expect(value.value).toBe("-5");
		expect(onUpdate).toHaveBeenLastCalledWith({ value: "-5" });
	});

	it("Between: From and To, each with the symbol, showing values from FetchXML", async () => {
		const { onUpdate } = await show(
			'<condition attribute="revenue" operator="between"><value>1000</value><value>5000.5</value></condition>',
		);
		const from = fieldOf("From");
		const to = fieldOf("To");
		expect([from.input?.value, to.input?.value]).toEqual(["1000", "5000.5"]);
		expect([from.before, to.before]).toEqual(["€", "€"]);
		await typeInto(to.input, "7500");
		// The first as parsed, the one typed as text
		expect(onUpdate).toHaveBeenLastCalledWith({ value: [1000, "7500"] });
	});

	it("isn't read for other attributes", async () => {
		const { queryData } = await show('<condition attribute="name" operator="eq" value="a" />');
		expect(queryData.mock.calls.some(([q]) => String(q).startsWith("organizations"))).toBe(
			false,
		);
	});

	it("no symbol when the currency can't be read", async () => {
		await show('<condition attribute="revenue" operator="gt" value="5" />', {
			symbol: null,
		});
		expect(fieldOf("Value").before).toBeFalsy();
		expect(fieldOf("Value").input?.type).toBe("number");
	});
});
