/**
 * Every list in Properties, the Filter by… popover (the same editors) and the shared pickers opens
 * below or above its field, never beside it, and searchable fields don't spell-check logical names
 * (#453). jsdom can't measure where a list opens, so this checks each one is set up to: the place
 * itself was checked in PPTB.
 */
import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { LIST_POSITIONING } from "./listPositioning";

const EDITORS = "src/features/fetchxml/ui/LeftPane/PropertiesPanel/editors";
const FILES = [
	"src/shared/components/AttributePicker.tsx",
	"src/shared/components/BooleanValuePicker.tsx",
	"src/shared/components/OptionSetValuePicker.tsx",
	"src/shared/components/RelationshipPicker.tsx",
	...readdirSync(EDITORS)
		.filter((f) => f.endsWith(".tsx"))
		.map((f) => join(EDITORS, f)),
];

/** Each <Combobox …> or <Dropdown …> opening tag in a file, with its props */
const tags = (source: string) =>
	[...source.matchAll(/<(Combobox|Dropdown)\b([^>]*?)>/gs)].map(([, tag, props]) => ({
		tag,
		props,
	}));

describe("where lists open (#453)", () => {
	it("below, or above when there's no room, never beside the field", () => {
		expect(LIST_POSITIONING).toMatchObject({
			position: "below",
			fallbackPositions: ["above-start"],
		});
	});

	it.each(FILES)("%s: every list uses it, and searchable fields don't spell-check", (file) => {
		for (const { tag, props } of tags(readFileSync(file, "utf8"))) {
			expect(props, `${tag} in ${file}`).toContain("positioning={LIST_POSITIONING}");
			if (tag === "Combobox")
				expect(props, `${tag} in ${file}`).toContain("spellCheck={false}");
		}
	});

	it("the entity picker wraps long names and doesn't spell-check", () => {
		const source = readFileSync("src/features/fetchxml/ui/LeftPane/EntityPicker.tsx", "utf8");
		expect(source).toContain('overflowWrap: "anywhere"');
		expect(source).toContain("spellCheck={false}");
	});
});
