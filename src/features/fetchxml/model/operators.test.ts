import { describe, expect, it } from "vitest";
import {
	ALL_OPERATORS,
	adaptValueForOperator,
	getOperatorsForAttribute,
	getOperatorsForAttributeType,
	keepsOperator,
	operatorNeedsTime,
	operatorRequiresValue,
	operatorValueShape,
	operatorLabel,
	type OperatorAttributeInfo,
	ORDER,
	DATE_ORDER,
} from "./operators";

describe("operatorRequiresValue", () => {
	it.each(["null", "not-null", "today", "eq-userid", "this-fiscal-year"] as const)(
		"%s needs no value",
		(op) => {
			expect(operatorRequiresValue(op)).toBe(false);
		},
	);

	it.each(["eq", "like", "in", "between", "last-x-days", "under"] as const)(
		"%s needs a value",
		(op) => {
			expect(operatorRequiresValue(op)).toBe(true);
		},
	);
});

describe("ALL_OPERATORS", () => {
	it("has no duplicate operator values", () => {
		const values = ALL_OPERATORS.map((o) => o.value);
		expect(new Set(values).size).toBe(values.length);
	});

	it("uses the documented spelling for the negated begins/ends-with operators", () => {
		const values = new Set(ALL_OPERATORS.map((o) => o.value));
		expect(values.has("not-begin-with")).toBe(true);
		expect(values.has("not-end-with")).toBe(true);
	});
});

describe("getOperatorsForAttributeType", () => {
	it("offers string operators for String attributes", () => {
		const ops = getOperatorsForAttributeType("String").map((o) => o.value);
		expect(ops).toContain("like");
		expect(ops).toContain("begins-with");
	});

	it("does not offer string operators for Integer attributes", () => {
		const ops = getOperatorsForAttributeType("Integer").map((o) => o.value);
		expect(ops).not.toContain("like");
		expect(ops).toContain("between");
	});
});

// #87: operators per attribute from the live operator × attribute-type matrix (2026-10-15)

describe("every documented operator is selectable (#87)", () => {
	it.each([
		"last-x-fiscal-years",
		"last-x-fiscal-periods",
		"next-x-fiscal-years",
		"next-x-fiscal-periods",
	])("%s", (op) => {
		expect(ALL_OPERATORS.map((o) => o.value)).toContain(op);
	});
});

describe("getOperatorsForAttribute (#87)", () => {
	const ops = (attr: Parameters<typeof getOperatorsForAttribute>[0], hierarchical?: boolean) =>
		getOperatorsForAttribute(attr, hierarchical).map((o) => o.value);

	it("contain-values only for multi-select choices (picklist: 0x80048415)", () => {
		expect(ops({ AttributeType: "Picklist" })).not.toContain("contain-values");
		const multi = ops({
			AttributeType: "Virtual",
			AttributeTypeName: { Value: "MultiSelectPicklistType" },
		});
		expect(multi).toEqual(
			expect.arrayContaining(["contain-values", "not-contain-values", "null", "not-null"]),
		);
		expect(multi).not.toContain("like");
	});

	it("user / team operators aren't offered for Customer lookups (0x8004034b)", () => {
		const customer = ops({ AttributeType: "Customer" });
		for (const op of ["eq-userid", "ne-userid", "eq-userteams", "eq-useroruserteams"])
			expect(customer).not.toContain(op);
		expect(ops({ AttributeType: "Owner" })).toContain("eq-userid");
	});

	it("hierarchy operators only for the primary key of a hierarchical entity", () => {
		expect(ops({ AttributeType: "Lookup" }, true)).not.toContain("under");
		expect(ops({ AttributeType: "Uniqueidentifier", IsPrimaryId: true }, true)).toContain(
			"under",
		);
		expect(ops({ AttributeType: "Uniqueidentifier", IsPrimaryId: true }, false)).not.toContain(
			"under",
		);
	});

	it("hour / minute operators are left out for date-only behaviour, not for a date-only format", () => {
		expect(
			ops({ AttributeType: "DateTime", DateTimeBehavior: { Value: "DateOnly" } }),
		).not.toContain("last-x-hours");
		expect(
			ops({ AttributeType: "DateTime", DateTimeBehavior: { Value: "UserLocal" } }),
		).toContain("olderthan-x-minutes");
		expect(
			ops({ AttributeType: "DateTime", DateTimeBehavior: { Value: "DateOnly" } }),
		).toContain("last-x-days");
	});

	it("strings get gt / ge / lt / le (documented)", () => {
		expect(ops({ AttributeType: "String" })).toEqual(
			expect.arrayContaining(["gt", "ge", "lt", "le"]),
		);
	});
});

describe("keepsOperator: a condition's operator when its attribute changes (#282)", () => {
	const type = (AttributeType: string, rest = {}) => ({ AttributeType, ...rest });
	it.each([
		["eq", type("String"), true],
		["eq", type("State"), true],
		["like", type("String"), true],
		["like", type("Money"), false],
		["gt", type("Money"), true],
		["last-x-days", type("DateTime"), true],
		["last-x-days", type("String"), false],
		["last-x-hours", type("DateTime", { DateTimeBehavior: { Value: "UserLocal" } }), true],
		["last-x-hours", type("DateTime", { DateTimeBehavior: { Value: "DateOnly" } }), false],
		["not-null", type("Lookup"), true],
		["under", type("Uniqueidentifier", { IsPrimaryId: true }), true],
		["under", type("Lookup"), false],
		// Deprecated, works as ne
		["neq", type("String"), true],
	] as const)("%s on %j: %s", (operator, attribute, kept) => {
		expect(keepsOperator(operator, attribute)).toBe(kept);
		// As the Operator list offers it
		const listed = operator === "neq" ? "ne" : operator;
		expect(getOperatorsForAttribute(attribute).some((o) => o.value === listed)).toBe(kept);
	});

	it("stays without an attribute, or while its type isn't known", () => {
		expect(keepsOperator("like", undefined)).toBe(true);
		expect(keepsOperator("like", {})).toBe(true);
		expect(keepsOperator(undefined, type("String"))).toBe(true);
	});

	it("knows which operators the date-only behaviour decides", () => {
		expect(operatorNeedsTime("last-x-hours")).toBe(true);
		expect(operatorNeedsTime("last-x-days")).toBe(false);
		expect(operatorNeedsTime(undefined)).toBe(false);
	});
});

describe("value shapes (#87)", () => {
	it.each([
		["last-x-days", "integer"],
		["olderthan-x-minutes", "integer"],
		["in-fiscal-period", "integer"],
		["next-x-fiscal-years", "integer"],
		["in-fiscal-year", "year"],
		["in-fiscal-period-and-year", "fiscalPeriodYear"],
		["between", "two"],
		["in", "multiple"],
		["eq", "single"],
		["today", "none"],
	])("%s takes %s", (op, shape) => expect(operatorValueShape(op)).toBe(shape));

	it("keeps the value only when the shape stays the same", () => {
		expect(adaptValueForOperator("eq", "ne", "x")).toBe("x");
		expect(adaptValueForOperator("on", "last-x-days", "2024-01-01")).toBeUndefined();
		expect(adaptValueForOperator("in", "eq", ["a", "b"])).toBeUndefined();
		expect(adaptValueForOperator("last-x-days", "next-x-weeks", 7)).toBe(7);
		expect(adaptValueForOperator("eq", "null", "x")).toBeUndefined();
	});
});

describe("getOperatorsForAttribute: attribute types shown with Advanced Find only off (#57)", () => {
	// Verified on the sandbox (2026-10-16) against hidden attributes of 15 entities
	const ops = (AttributeType: string, typeName: string) =>
		getOperatorsForAttribute({ AttributeType, AttributeTypeName: { Value: typeName } }).map(
			(o) => o.value,
		);

	it('Virtual "...name" label attributes: null, not-null, eq and every text operator (#284)', () => {
		// Verified live 2026-12-17 on statuscodename, statecodename, industrycodename, creditonholdname and
		// primarycontactidname: like, not-like, begins-with, not-begin-with, ends-with and not-end-with run
		expect(ops("Virtual", "VirtualType").sort()).toEqual([
			"begins-with",
			"ends-with",
			"eq",
			"like",
			"not-begin-with",
			"not-end-with",
			"not-like",
			"not-null",
			"null",
		]);
	});

	it.each([
		["Virtual", "ImageType"],
		["Virtual", "FileType"],
		["ManagedProperty", "ManagedPropertyType"],
		["EntityName", "EntityNameType"],
	])("%s (%s): null and not-null only (eq / like fail: 0x80040203)", (type, typeName) => {
		expect(ops(type, typeName).sort()).toEqual(["not-null", "null"]);
	});

	it("PartyList: none (every condition fails: 0x80040203)", () => {
		expect(ops("PartyList", "PartyListType")).toEqual([]);
	});

	it("multi-select choices (AttributeType Virtual) keep their own operators", () => {
		expect(ops("Virtual", "MultiSelectPicklistType")).toContain("contain-values");
		expect(ops("Virtual", "MultiSelectPicklistType")).not.toContain("like");
	});
});

describe("operator labels: the model-driven app's words (#231)", () => {
	const label = (value: string) => ALL_OPERATORS.find((op) => op.value === value)?.label;
	it("null and not-null read as the app reads them", () => {
		expect(label("null")).toBe("Does not contain data");
		expect(label("not-null")).toBe("Contains data");
	});
	it("uses the app's lowercase x, and Contains for like (#284)", () => {
		expect(label("last-x-days")).toBe("Last x days");
		expect(label("olderthan-x-hours")).toBe("Older than x hours");
		expect(label("like")).toBe("Contains");
		expect(label("not-like")).toBe("Does not contain");
		expect(label("ne")).toBe("Does not equal");
		expect(label("ge")).toBe("Is greater than or equal to");
	});
});

describe("the Operator list's order and words (#284, owner decisions of 2026-12-17)", () => {
	const order = (AttributeType: string, extra: Partial<OperatorAttributeInfo> = {}) =>
		getOperatorsForAttribute({ AttributeType, ...extra }, true).map((op) => op.label);

	it("text: the app's order, with In and Not in after Does not equal", () => {
		expect(order("String")).toEqual([
			"Equals",
			"Does not equal",
			"In",
			"Not in",
			"Contains",
			"Does not contain",
			"Begins with",
			"Does not begin with",
			"Ends with",
			"Does not end with",
			"Is greater than",
			"Is greater than or equal to",
			"Is less than",
			"Is less than or equal to",
			"Contains data",
			"Does not contain data",
		]);
	});

	it("numbers and currency: the comparisons, then Between and Not between", () => {
		const numbers = [
			"Equals",
			"Does not equal",
			"In",
			"Not in",
			"Is greater than",
			"Is greater than or equal to",
			"Is less than",
			"Is less than or equal to",
			"Between",
			"Not between",
			"Contains data",
			"Does not contain data",
		];
		expect(order("Money")).toEqual(numbers);
		expect(order("Decimal")).toEqual(numbers);
		expect(order("Integer")).toEqual([...numbers, "Equals user language"]);
	});

	it("owners: the user operators first, as the app lists them", () => {
		expect(order("Owner").slice(0, 8)).toEqual([
			"Equals current user",
			"Does not equal current user",
			"Equals current user or their reporting hierarchy",
			"Equals current user and their teams or their reporting hierarchy and their teams",
			"Equals current user's teams",
			"Equals current user or user's teams",
			"Equals",
			"Does not equal",
		]);
	});

	it("a primary key: the hierarchy operators after the user and business unit ones", () => {
		const key = order("Uniqueidentifier", { IsPrimaryId: true });
		expect(key.slice(-7)).toEqual([
			"Equals current business unit",
			"Does not equal current business unit",
			"Under",
			"Not under",
			"Equals or under",
			"Above",
			"Equals or above",
		]);
	});

	it("dates: On, On or after, On or before, the comparisons, then the app's list", () => {
		const dates = order("DateTime");
		expect(dates.slice(0, 14)).toEqual([
			"On",
			"On or after",
			"On or before",
			"Equals",
			"Does not equal",
			"Is greater than",
			"Is greater than or equal to",
			"Is less than",
			"Is less than or equal to",
			"Between",
			"Not between",
			"Yesterday",
			"Today",
			"Tomorrow",
		]);
		expect(dates.slice(-3)).toEqual([
			"In fiscal period and year",
			"In or after fiscal period",
			"In or before fiscal period",
		]);
		// Every date operator is listed, once
		expect(new Set(dates).size).toBe(dates.length);
	});

	it("every operator has a place: dates in the date order, the rest in the other", () => {
		for (const op of ALL_OPERATORS) {
			if (op.applicableTypes.includes("DateTime"))
				expect(DATE_ORDER, op.value).toContain(op.value);
			if (op.applicableTypes.some((t) => t !== "DateTime"))
				expect(ORDER, op.value).toContain(op.value);
		}
	});

	it("without metadata: every operator, in the same order", () => {
		const all = getOperatorsForAttribute(undefined).map((op) => op.value);
		expect(all.slice(0, 4)).toEqual(["eq", "ne", "in", "not-in"]);
		expect(all.indexOf("gt")).toBeLessThan(all.indexOf("lt"));
		expect(new Set(all).size).toBe(ALL_OPERATORS.length);
	});
});

describe("operatorLabel (#284, owner decision 2)", () => {
	it("like reads Contains for %text%, or nothing yet, and Matches pattern otherwise", () => {
		expect(operatorLabel("like")).toBe("Contains");
		expect(operatorLabel("like", { value: "%Contoso%" })).toBe("Contains");
		expect(operatorLabel("like", { value: "Con%" })).toBe("Matches pattern");
		expect(operatorLabel("like", { value: "Con_oso" })).toBe("Matches pattern");
		expect(operatorLabel("not-like", { value: "%a%" })).toBe("Does not contain");
		expect(operatorLabel("not-like", { value: "a%b" })).toBe("Does not match pattern");
		// The parser reads value="1000" as a number: an exact match, not Contains
		expect(operatorLabel("like", { value: 1000 })).toBe("Matches pattern");
	});

	it("Contains data on a date reads (any time), as in the app; neq reads as ne", () => {
		expect(operatorLabel("not-null", { attributeType: "DateTime" })).toBe(
			"Contains data (any time)",
		);
		expect(operatorLabel("not-null", { attributeType: "String" })).toBe("Contains data");
		expect(operatorLabel("neq")).toBe("Does not equal");
		expect(operatorLabel("fxs-unknown")).toBe("fxs-unknown");
	});
});
