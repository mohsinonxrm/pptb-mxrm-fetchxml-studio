import { describe, expect, it } from "vitest";
import { filterQueryOptions, type QueryOptionEntry } from "./queryOptionsFilter";

const entries: QueryOptionEntry[] = [
	{ key: "top", section: "Results", label: "Maximum rows (top)", terms: "limit" },
	{ key: "raw", section: "Results", label: "Sort option sets by value", advanced: true },
	{ key: "count", section: "Paging", label: "Page size (count)" },
	{ key: "cookie", section: "Paging", label: "Paging cookie", advanced: true },
	{ key: "late", section: "Performance", label: "Late materialize", advanced: true },
];
const keys = (view: { shown: QueryOptionEntry[] }) => view.shown.map((e) => e.key);
const withFlags = (key: string, flags: Partial<QueryOptionEntry>) =>
	entries.map((e) => (e.key === key ? { ...e, ...flags } : e));

describe("which query options show (#285)", () => {
	it("hides advanced options and counts them", () => {
		const view = filterQueryOptions(entries, "", false);
		expect(keys(view)).toEqual(["top", "count"]);
		expect(view.sections).toEqual(["Results", "Paging"]);
		expect(view.hiddenAdvanced).toBe(3);
	});

	it("shows them all with Show advanced", () => {
		const view = filterQueryOptions(entries, "", true);
		expect(keys(view)).toEqual(["top", "raw", "count", "cookie", "late"]);
		expect(view.sections).toEqual(["Results", "Paging", "Performance"]);
		expect(view.hiddenAdvanced).toBe(0);
	});

	it("never hides an advanced option that is set", () => {
		const view = filterQueryOptions(withFlags("late", { set: true }), "", false);
		expect(keys(view)).toEqual(["top", "count", "late"]);
		expect(view.hiddenAdvanced).toBe(2);
	});

	it("keeps one that was set while the editor was open", () => {
		const view = filterQueryOptions(withFlags("cookie", { kept: true }), "", false);
		expect(keys(view)).toEqual(["top", "count", "cookie"]);
		expect(view.hiddenAdvanced).toBe(2);
	});

	it("searches labels, sections and extra terms, advanced options included", () => {
		expect(keys(filterQueryOptions(entries, "COOKIE", false))).toEqual(["cookie"]);
		expect(keys(filterQueryOptions(entries, "  paging ", false))).toEqual(["count", "cookie"]);
		expect(keys(filterQueryOptions(entries, "limit", false))).toEqual(["top"]);
		expect(filterQueryOptions(entries, "cookie", false).hiddenAdvanced).toBe(0);
	});

	it("shows nothing when nothing matches", () => {
		const view = filterQueryOptions(entries, "nothing like it", true);
		expect(view.shown).toEqual([]);
		expect(view.sections).toEqual([]);
		expect(view.hiddenAdvanced).toBe(0);
	});
});
