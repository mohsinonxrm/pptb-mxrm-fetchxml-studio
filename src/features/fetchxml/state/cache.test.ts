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

describe("metadataCache String MaxLength (#97)", () => {
	it("has its own cache, separate from the attributes, cleared with the rest", () => {
		metadataCache.setStringMaxLengths("contact", new Map([["fullname", 160]]));
		metadataCache.setStringMaxLengthsPromise("account", new Promise(() => {}));
		expect(metadataCache.getStringMaxLengths("contact")?.get("fullname")).toBe(160);
		expect(metadataCache.getEntityAttributes("contact")).toBeUndefined();
		expect(metadataCache.getEntityAttributes("contact__stringlengths")).toBeUndefined();

		metadataCache.clear();
		expect(metadataCache.getStringMaxLengths("contact")).toBeUndefined();
		expect(metadataCache.getStringMaxLengthsPromise("account")).toBeUndefined();
	});

	it("clearEntity forgets the entity's MaxLength values", () => {
		metadataCache.setStringMaxLengths("contact", new Map([["fullname", 160]]));
		metadataCache.clearEntity("contact");
		expect(metadataCache.getStringMaxLengths("contact")).toBeUndefined();
	});
});

describe("metadataCache.knownEntity (#449)", () => {
	const AFTER_TTL = 6 * 60 * 1000;
	afterEach(() => void vi.useRealTimers());

	it("still knows an entity once its entry is stale, while the loaders' getter asks for a reload", () => {
		vi.useFakeTimers();
		metadataCache.setEntityMetadata("account", entity("account"));
		metadataCache.setAllEntityMetadata([entity("contact")]);
		metadataCache.setAllEntities([entity("team")]);
		metadataCache.setEntityAttributes("account__all", []);
		vi.advanceTimersByTime(AFTER_TTL);
		expect(metadataCache.getEntityMetadata("account")).toBeUndefined();
		expect(metadataCache.getAllEntityMetadata()).toBeUndefined();
		for (const name of ["account", "contact", "team"])
			expect(metadataCache.knownEntity(name)?.LogicalName).toBe(name);
		expect(metadataCache.knownEntityAttributes("account__all")).toEqual([]);
		expect(metadataCache.knownEntity("nope")).toBeUndefined();
	});

	it("forgets everything on clear, so a new connection never shows the old one's names", () => {
		metadataCache.setEntityMetadata("account", entity("account"));
		metadataCache.setAllEntities([entity("team")]);
		metadataCache.setEntityAttributes("account__all", []);
		metadataCache.clear();
		expect(metadataCache.knownEntity("account")).toBeUndefined();
		expect(metadataCache.knownEntity("team")).toBeUndefined();
		expect(metadataCache.knownEntityAttributes("account__all")).toBeUndefined();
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
