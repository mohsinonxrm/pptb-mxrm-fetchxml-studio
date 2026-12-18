/**
 * What the Properties header calls a node and the nodes above it (#284): display names, or logical
 * names by Settings › Tree labels (#442).
 */
import { describe, expect, it } from "vitest";
import { parseFetchXml } from "./fetchxmlParser";
import type { FetchNode } from "./nodes";
import { nodeCrumb, nodePath, nodeTitle, type NodeNames } from "./nodeTitle";
import type { TreeRowNode } from "./treeLabels";

const fetch = parseFetchXml(`<fetch><entity name="account">
	<all-attributes />
	<attribute name="name" />
	<attribute name="name" alias="a1" />
	<order attribute="revenue" descending="true" />
	<filter type="or">
		<condition attribute="statecode" operator="eq" value="0" />
		<condition entityname="pc" attribute="fullname" operator="not-null" />
		<condition attribute="" operator="eq" />
	</filter>
	<link-entity name="contact" from="contactid" to="primarycontactid" alias="pc">
		<attribute name="fullname" />
	</link-entity>
	<link-entity name="systemuser" from="systemuserid" to="owninguser" />
	<link-entity name="team" from="teamid" to="owningteam" alias="team" />
</entity></fetch>`).fetchNode as FetchNode;

const DISPLAY: Record<string, string> = {
	account: "Account",
	contact: "Contact",
	"account.name": "Account Name",
	"account.revenue": "Annual Revenue",
	"account.statecode": "Status",
	"contact.fullname": "Full Name",
};
const names = (labels?: "logical"): NodeNames => ({
	entity: (e) => DISPLAY[e],
	attribute: (e, a) => DISPLAY[`${e}.${a}`],
	labels,
});
const { entity } = fetch;
const filter = entity.filters[0];
const [status, linked, blank] = filter.conditions;
const [contact, user] = entity.links;

describe("nodeTitle (#284)", () => {
	it("names the kind and the node, as design D does", () => {
		const titles = (
			[
				fetch,
				entity,
				entity.allAttributes!,
				entity.attributes[0],
				entity.attributes[1],
				entity.orders[0],
				filter,
				status,
				linked,
				blank,
				contact,
				user,
				entity.links[2],
				contact.attributes[0],
			] as TreeRowNode[]
		).map((node) => nodeTitle(fetch, node, names()));
		expect(titles).toEqual([
			"Query options",
			"Entity · Account",
			"All attributes",
			"Attribute · Account Name",
			// As the tree reads them: the alias, and a link-entity's entityname
			"Attribute · Account Name (as a1)",
			"Sort · Annual Revenue",
			"Filter (or)",
			"Condition · Status",
			// entityname: the link-entity's attribute
			"Condition · pc.Full Name",
			"Condition · (no attribute)",
			"Link-entity · Contact (pc)",
			// No display name known: the logical name
			"Link-entity · systemuser",
			// An alias that's its name adds nothing
			"Link-entity · team",
			"Attribute · Full Name",
		]);
	});

	it("reads logical names with Tree labels on logical names", () => {
		expect(nodeTitle(fetch, status, names("logical"))).toBe("Condition · statecode");
		expect(nodeTitle(fetch, contact, names("logical"))).toBe("Link-entity · contact (pc)");
	});
});

describe("nodePath (#284)", () => {
	it("goes from the query down to the node", () => {
		expect(nodePath(fetch, status.id, names()).map((p) => p.label)).toEqual([
			"Query",
			"Account",
			"Filter (or)",
			"Status",
		]);
		expect(nodePath(fetch, contact.attributes[0].id, names()).map((p) => p.label)).toEqual([
			"Query",
			"Account",
			"Contact (pc)",
			"Full Name",
		]);
		expect(nodePath(fetch, "missing", names())).toEqual([]);
	});

	it("names a blank link-entity (no entity)", () => {
		const blankLink = { ...contact, name: "", alias: undefined } as TreeRowNode;
		expect(nodeCrumb(fetch, blankLink, names())).toBe("(no entity)");
	});
});
