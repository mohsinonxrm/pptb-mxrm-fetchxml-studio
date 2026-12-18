import { describe, expect, it } from "vitest";
import {
	collectTakenAliases,
	isValidAlias,
	sanitizeAlias,
	generateUniqueAlias,
} from "./aliasUtils";
import { parseFetchXml } from "./fetchxmlParser";

describe("isValidAlias", () => {
	it("accepts empty (no alias)", () => {
		expect(isValidAlias("")).toBe(true);
	});

	it.each(["a", "_a", "Account_1", "_", "A1b2"])("accepts %s", (alias) => {
		expect(isValidAlias(alias)).toBe(true);
	});

	it.each(["1a", "a-b", "a b", "a.b", "ä", "a$"])("rejects %s", (alias) => {
		expect(isValidAlias(alias)).toBe(false);
	});
});

describe("sanitizeAlias", () => {
	it("strips invalid characters", () => {
		expect(sanitizeAlias("my-alias.name")).toBe("myaliasname");
	});

	it("prefixes a leading digit with an underscore", () => {
		expect(sanitizeAlias("1st")).toBe("_1st");
	});

	it("returns empty string when nothing valid remains", () => {
		expect(sanitizeAlias("-.$")).toBe("");
	});

	it("leaves valid aliases unchanged", () => {
		expect(sanitizeAlias("BR")).toBe("BR");
	});
});

describe("collectTakenAliases", () => {
	const taken = (links: string) =>
		collectTakenAliases(
			parseFetchXml(`<fetch><entity name="account">${links}</entity></fetch>`).fetchNode!,
		);

	it("has the root entity's name: entityname with it means the root entity (#451)", () => {
		expect(taken("")).toEqual(new Set(["account"]));
		expect(generateUniqueAlias("account", taken(""))).toBe("account_a1");
	});

	it("has link-entity aliases at any depth, also inside filters (#94), and unaliased names", () => {
		expect(
			taken(
				`<filter><link-entity name="task" from="regardingobjectid" to="accountid" link-type="any" alias="t" /></filter>
				<link-entity name="contact" from="contactid" to="primarycontactid" alias="pc">
					<link-entity name="systemuser" from="systemuserid" to="owninguser" />
				</link-entity>`,
			),
		).toEqual(new Set(["account", "t", "pc", "systemuser"]));
	});
});

describe("generateUniqueAlias", () => {
	it("uses the base name when free, otherwise adds a suffix", () => {
		expect(generateUniqueAlias("systemuser", new Set())).toBe("systemuser");
		expect(generateUniqueAlias("systemuser", new Set(["systemuser"]))).toBe("systemuser_a1");
		expect(generateUniqueAlias("systemuser", new Set(["systemuser", "systemuser_a1"]))).toBe(
			"systemuser_b1",
		);
	});
});
