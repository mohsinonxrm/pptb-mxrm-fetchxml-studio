/**
 * The type cast reads (#239): one request per entity and cast, shared by the tree's icons, the large
 * text attribute advice (#97) and the Excel export (#184).
 */
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import {
	loadColumnDetails,
	loadFormattingMetadata,
	resetDataverseSessionCache,
} from "./pptbClient";
import { loadStringMaxLengths } from "./dataverseMetadata";
import { metadataCache } from "../state/cache";
import { installHost, removeHost } from "../../../shared/testing/ui";

interface Request {
	query: string;
	answer: (rows: unknown[]) => void;
	fail: (error: Error) => void;
}
let requests: Request[];

beforeEach(() => {
	metadataCache.clear();
	resetDataverseSessionCache();
	requests = [];
	installHost({
		dataverseAPI: {
			queryData: (query: unknown) =>
				new Promise((resolve, reject) => {
					requests.push({
						query: String(query),
						answer: (value) => resolve({ value }),
						fail: reject,
					});
				}),
		},
	});
});
afterEach(() => {
	removeHost();
	metadataCache.clear();
	resetDataverseSessionCache();
});

const NAME = { LogicalName: "name", MaxLength: 160, FormatName: { Value: "Text" } };
const EMAIL = { LogicalName: "emailaddress1", MaxLength: 100, FormatName: { Value: "Email" } };

describe("loadColumnDetails (#239)", () => {
	it("sends one request for the cast asked for, with its properties", async () => {
		const loading = [
			loadColumnDetails("account", "String"),
			loadColumnDetails("account", "Integer"),
			loadColumnDetails("account", "DateTime"),
		];
		const path = "EntityDefinitions(LogicalName='account')/Attributes/Microsoft.Dynamics.CRM.";
		expect(requests.map((r) => r.query)).toEqual([
			`${path}StringAttributeMetadata?$select=LogicalName,MaxLength,FormatName`,
			`${path}IntegerAttributeMetadata?$select=LogicalName,Format`,
			`${path}DateTimeAttributeMetadata?$select=LogicalName,Format,DateTimeBehavior`,
		]);
		requests.forEach((r) => r.answer([]));
		await Promise.all(loading);
	});

	it("shares an in-flight request, then answers from the cache", async () => {
		const first = loadColumnDetails("account", "String");
		const second = loadColumnDetails("account", "String");
		expect(requests).toHaveLength(1);
		requests[0].answer([NAME, EMAIL]);
		expect((await first).get("emailaddress1")).toEqual(EMAIL);
		expect(await second).toBe(await first);
		expect(await loadColumnDetails("account", "String")).toBe(await first);
		expect(requests).toHaveLength(1);
	});

	it("one failing cast doesn't affect the others, and is asked again next time", async () => {
		const text = loadColumnDetails("account", "String");
		const whole = loadColumnDetails("account", "Integer");
		const failed = expect(text).rejects.toThrow("no privilege");
		requests[0].fail(new Error("0x80040220: no privilege"));
		requests[1].answer([{ LogicalName: "numberofemployees", Format: "None" }]);
		await failed;
		expect((await whole).get("numberofemployees")?.Format).toBe("None");

		const again = loadColumnDetails("account", "String");
		expect(requests).toHaveLength(3);
		requests[2].answer([NAME]);
		expect((await again).size).toBe(1);
	});

	it("doesn't keep an answer from before a connection change", async () => {
		const old = loadColumnDetails("account", "String");
		metadataCache.clear();
		// The new connection sends its own request, not the old one's
		const current = loadColumnDetails("account", "String");
		expect(requests).toHaveLength(2);
		requests[0].answer([EMAIL]);
		await old;
		// The old answer (and its end) leaves the new request in flight, still shared
		expect(metadataCache.getColumnDetails("account", "String")).toBeUndefined();
		const shared = loadColumnDetails("account", "String");
		expect(requests).toHaveLength(2);
		requests[1].answer([NAME]);
		expect([...(await current).keys()]).toEqual(["name"]);
		expect(await shared).toBe(await current);
		expect(await loadColumnDetails("account", "String")).toBe(await current);
	});

	it("an old connection's failure leaves the new request alone", async () => {
		const failed = expect(loadColumnDetails("account", "String")).rejects.toThrow("gone");
		metadataCache.clear();
		const current = loadColumnDetails("account", "String");
		requests[0].fail(new Error("gone"));
		await failed;
		const shared = loadColumnDetails("account", "String");
		expect(requests).toHaveLength(2);
		requests[1].answer([NAME]);
		expect(await shared).toBe(await current);
	});

	it("takes an answer without value as no columns of that type", async () => {
		installHost({ dataverseAPI: { queryData: async () => ({}) } });
		expect((await loadColumnDetails("account", "DateTime")).size).toBe(0);
		expect((await loadStringMaxLengths("account")).size).toBe(0);
		expect((await loadFormattingMetadata("account")).size).toBe(0);
	});

	it("rejects without a host", async () => {
		removeHost();
		await expect(loadColumnDetails("account", "String")).rejects.toThrow("not available");
	});
});

describe("what shares the reads", () => {
	it("the length advice (#97) and the formats: one String request in total", async () => {
		const formats = loadColumnDetails("account", "String");
		const lengths = loadStringMaxLengths("account");
		expect(requests).toHaveLength(1);
		requests[0].answer([NAME, EMAIL, { LogicalName: "nolength", MaxLength: null }]);
		expect(await lengths).toEqual(
			new Map([
				["name", 160],
				["emailaddress1", 100],
			]),
		);
		expect((await formats).get("emailaddress1")?.FormatName?.Value).toBe("Email");
		await loadStringMaxLengths("account");
		expect(requests).toHaveLength(1);
	});

	it("the Excel export (#184) doesn't read the dates again, and gets their behaviour", async () => {
		const dates = loadColumnDetails("contact", "DateTime");
		requests[0].answer([
			{
				LogicalName: "birthdate",
				Format: "DateOnly",
				DateTimeBehavior: { Value: "DateOnly" },
			},
		]);
		await dates;
		const formatting = loadFormattingMetadata("contact");
		expect(
			requests.slice(1).map((r) => /CRM\.(\w+)AttributeMetadata/.exec(r.query)?.[1]),
		).toEqual(["Money", "Decimal", "Double"]);
		requests[1].answer([{ LogicalName: "creditlimit", Precision: 2, PrecisionSource: 2 }]);
		requests[2].answer([]);
		requests[3].answer([]);
		expect(await formatting).toEqual(
			new Map<string, unknown>([
				["birthdate", { Format: "DateOnly", DateTimeBehavior: { Value: "DateOnly" } }],
				["creditlimit", { Precision: 2, PrecisionSource: 2 }],
			]),
		);
	});
});
