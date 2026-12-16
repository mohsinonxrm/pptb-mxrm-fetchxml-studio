import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { metadataCache } from "./cache";
import type { EntityMetadata, PublisherWithSolutions } from "../api/pptbClient";

// #66: everything in the metadata cache belongs to one connection

const entity = (name: string) =>
	({ LogicalName: name, EntitySetName: `${name}s` }) as EntityMetadata;

beforeEach(() => {
	vi.spyOn(console, "log").mockImplementation(() => {});
});

afterEach(() => {
	metadataCache.clear();
	vi.restoreAllMocks();
});

describe("metadataCache.clear", () => {
	it("clears every cached list, including the scope lists and solution components", () => {
		metadataCache.setEntityMetadata("account", entity("account"));
		metadataCache.setAllEntities([entity("account")]);
		metadataCache.setAllEntityMetadata([entity("account")]);
		metadataCache.setPublishers([]);
		metadataCache.setPublishersWithSolutions([{} as PublisherWithSolutions]);
		metadataCache.setSolutions(["p"], []);
		metadataCache.setFilteredEntities(["s"], [entity("account")]);
		metadataCache.setSolutionComponents("s", ["account"]);

		metadataCache.clear();

		expect(metadataCache.getEntityMetadata("account")).toBeUndefined();
		expect(metadataCache.getAllEntities()).toBeUndefined();
		expect(metadataCache.getAllEntityMetadata()).toBeUndefined();
		expect(metadataCache.getPublishers()).toBeUndefined();
		expect(metadataCache.getPublishersWithSolutions()).toBeUndefined();
		expect(metadataCache.getSolutions(["p"])).toBeUndefined();
		expect(metadataCache.getFilteredEntities(["s"])).toBeUndefined();
		expect(metadataCache.getSolutionComponents("s")).toBeUndefined();
	});

	it("drops in-flight request promises", () => {
		metadataCache.setAllEntityMetadataPromise(new Promise(() => {}));
		metadataCache.setAttributesPromise("account__all", new Promise(() => {}));
		metadataCache.clear();
		expect(metadataCache.getAllEntityMetadataPromise()).toBeUndefined();
		expect(metadataCache.getAttributesPromise("account__all")).toBeUndefined();
	});
});

describe("metadataCache column details (#97, #239)", () => {
	const fullname = new Map([["fullname", { LogicalName: "fullname", MaxLength: 160 }]]);

	it("has its own cache per cast, separate from the attributes, cleared with the rest", () => {
		metadataCache.setColumnDetails("contact", "String", fullname);
		metadataCache.setColumnDetailsPromise("account", "String", new Promise(() => {}));
		expect(metadataCache.getColumnDetails("contact", "String")).toBe(fullname);
		expect(metadataCache.getColumnDetails("contact", "Integer")).toBeUndefined();
		expect(metadataCache.getEntityAttributes("contact")).toBeUndefined();
		expect(metadataCache.getEntityAttributes("contact/String")).toBeUndefined();

		metadataCache.clear();
		expect(metadataCache.getColumnDetails("contact", "String")).toBeUndefined();
		expect(metadataCache.getColumnDetailsPromise("account", "String")).toBeUndefined();
	});

	it("clearEntity forgets the entity's details in every cast, and no other entity's", () => {
		metadataCache.setColumnDetails("contact", "String", fullname);
		metadataCache.setColumnDetails("contact", "DateTime", new Map());
		metadataCache.setColumnDetails("contactrole", "String", fullname);
		metadataCache.clearEntity("contact");
		expect(metadataCache.getColumnDetails("contact", "String")).toBeUndefined();
		expect(metadataCache.getColumnDetails("contact", "DateTime")).toBeUndefined();
		expect(metadataCache.getColumnDetails("contactrole", "String")).toBe(fullname);
	});
});

describe("metadataCache.generationGuard", () => {
	it("tells a request started before a clear that its answer is stale", () => {
		const isCurrent = metadataCache.generationGuard();
		expect(isCurrent()).toBe(true);
		metadataCache.clear();
		expect(isCurrent()).toBe(false);
		expect(metadataCache.generationGuard()()).toBe(true);
	});
});
