/**
 * The Entity field of a condition and of a root order in a self-join (#401): a joined link-entity
 * with the root entity's name. Verified live: entityname with the root's name means the root entity
 * for an attribute order, and Dataverse rejects it on a condition while such a link-entity is joined.
 * So an unaliased self-join isn't offered (it could only write the root's name), an aliased one is
 * (it writes its alias), and an existing root-name entityname shows as the root.
 */
import { createElement } from "react";
import { afterEach, describe, expect, it } from "vitest";
import {
	cleanup,
	click,
	installHost,
	removeHost,
	render,
} from "../../../../../../shared/testing/ui";
import { parseFetchXml } from "../../../../model/fetchxmlParser";
import { ConditionEditor } from "./ConditionEditor";
import { OrderEditor } from "./OrderEditor";

afterEach(() => {
	cleanup();
	removeHost();
});

const PARENT = (alias = "") =>
	`<link-entity name="account" from="accountid" to="parentaccountid" link-type="outer"${alias}><attribute name="name" /></link-entity>`;
const CONTACT = `<link-entity name="contact" from="contactid" to="primarycontactid" link-type="outer" alias="c"><attribute name="fullname" /></link-entity>`;
const parse = (inner: string, fetchAttrs = "") =>
	parseFetchXml(
		`<fetch${fetchAttrs}><entity name="account"><attribute name="name" />${inner}</entity></fetch>`,
	).fetchNode!;

const entityField = () =>
	[...document.querySelectorAll<HTMLElement>('[role="combobox"]')].find((c) =>
		c.closest(".fui-Field")?.querySelector("label")?.textContent?.startsWith("Entity"),
	);
/** The Entity field's options, opened as a person would */
const entityOptions = async () => {
	await click(entityField());
	return [...document.querySelectorAll<HTMLElement>('[role="option"]')].map((o) => ({
		text: o.textContent?.trim(),
		selected: o.getAttribute("aria-selected") === "true",
	}));
};

const showCondition = (inner: string, entityname?: string) => {
	installHost();
	const cond = `<filter><condition${entityname ? ` entityname="${entityname}"` : ""} attribute="name" operator="not-null" /></filter>`;
	const fetch = parse(`${cond}${inner}`);
	return render(
		createElement(ConditionEditor, {
			node: fetch.entity.filters[0].conditions[0],
			entityName: "account",
			fetchQuery: fetch,
			findings: [],
			onUpdate: () => {},
		}),
	);
};

const showOrder = (inner: string, order: string, fetchAttrs = "") => {
	installHost();
	const fetch = parse(`${inner}${order}`, fetchAttrs);
	return render(
		createElement(OrderEditor, {
			node: fetch.entity.orders[0],
			container: fetch.entity,
			isRootEntity: true,
			fetchQuery: fetch,
			findings: [],
			fetchFindings: [],
			onUpdate: () => {},
		}),
	);
};

describe("condition: Entity in a self-join (#401)", () => {
	it("doesn't offer an unaliased self-join", async () => {
		await showCondition(`${PARENT()}${CONTACT}`);
		const texts = (await entityOptions()).map((o) => o.text);
		expect(texts).toContain("c (contact)");
		expect(texts.some((t) => t === "account")).toBe(false);
	});
	it("offers an aliased self-join by its alias", async () => {
		await showCondition(PARENT(` alias="p"`));
		expect((await entityOptions()).map((o) => o.text)).toContain("p (account)");
	});
	it("shows an existing entityname with the root's name as the root entity", async () => {
		await showCondition(`${PARENT()}${CONTACT}`, "account");
		const selected = (await entityOptions()).filter((o) => o.selected);
		expect(selected).toHaveLength(1);
		expect(selected[0].text).toContain("The root entity");
	});
	it("the root's name is the root, even when a link-entity has it as its alias (live K)", async () => {
		const contact = CONTACT.replace(`alias="c"`, `alias="account"`);
		await showCondition(`${contact}${PARENT(` alias="p"`)}`, "account");
		const options = await entityOptions();
		expect(options.filter((o) => o.selected).map((o) => o.text)).toEqual([
			expect.stringContaining("The root entity"),
		]);
		// A link-entity aliased with the root's name can't be named: entityname would mean the root
		expect(options.map((o) => o.text)).not.toContain("account (contact)");
		expect(options.map((o) => o.text)).toContain("p (account)");
	});
});

describe("order: Entity in a self-join (#401)", () => {
	it("doesn't offer an unaliased self-join for an attribute order", async () => {
		await showOrder(`${PARENT()}${CONTACT}`, `<order attribute="name" />`);
		const texts = (await entityOptions()).map((o) => o.text);
		expect(texts).toEqual(["Root: account", "c (contact)"]);
	});
	it("shows entityname with the root's name as Root, even with only the self-join joined", async () => {
		await showOrder(PARENT(), `<order attribute="name" entityname="account" />`);
		expect(entityField()?.textContent).toContain("Root: account");
		const options = await entityOptions();
		expect(options).toEqual([{ text: "Root: account", selected: true }]);
	});
	it("doesn't offer a link-entity aliased with the root's name for an attribute order (live O)", async () => {
		await showOrder(
			CONTACT.replace(`alias="c"`, `alias="account"`),
			`<order attribute="accountnumber" entityname="account" />`,
		);
		expect(await entityOptions()).toEqual([{ text: "Root: account", selected: true }]);
	});
	it("offers an aliased self-join by its alias", async () => {
		await showOrder(PARENT(` alias="p"`), `<order attribute="name" entityname="p" />`);
		const options = await entityOptions();
		expect(options).toContainEqual({ text: "p (account)", selected: true });
	});
	it("in an aggregate query, offers the unaliased self-join: its alias is found there (verified live)", async () => {
		await showOrder(
			`<attribute name="accountid" alias="n" aggregate="count" />${PARENT().replace(
				`<attribute name="name" />`,
				`<attribute name="name" alias="pname" groupby="true" />`,
			)}`,
			`<order alias="pname" entityname="account" />`,
			` aggregate="true"`,
		);
		const options = await entityOptions();
		expect(options).toContainEqual({ text: "account (account)", selected: true });
	});
});
