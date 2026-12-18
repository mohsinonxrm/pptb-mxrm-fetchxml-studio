/**
 * Every list in Properties, the Filter by… popover (the same editors) and the shared pickers opens
 * below or above its field, never beside it, and searchable fields don't spell-check (#453). jsdom
 * can't measure where a list opens, so this checks each one is set up to: the place itself was checked
 * in PPTB.
 */
import { readFileSync, readdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { LIST_POSITIONING } from "./listPositioning";

const HERE = dirname(fileURLToPath(import.meta.url));
const SRC = join(HERE, "..", "..");
const EDITORS = join(SRC, "features/fetchxml/ui/LeftPane/PropertiesPanel/editors");
const FILES = [
	...[
		"AttributePicker",
		"BooleanValuePicker",
		"OptionSetValuePicker",
		"RelationshipPicker",
		"DateTimeInputPicker",
		"MultiValuePicker",
	].map((name) => join(HERE, `${name}.tsx`)),
	...readdirSync(EDITORS)
		.filter((f) => f.endsWith(".tsx"))
		.map((f) => join(EDITORS, f)),
];
const LISTS = ["Combobox", "Dropdown", "TimePicker", "TagPicker"];

/** Each list's opening tag, with all its props: braces are counted, so an arrow's ">" doesn't end it */
function tags(source: string) {
	const found: { tag: string; props: string }[] = [];
	const open = new RegExp(`<(${LISTS.join("|")})\\b`, "g");
	for (const match of source.matchAll(open)) {
		let depth = 0;
		let i = match.index! + match[0].length;
		for (; i < source.length; i++) {
			const c = source[i];
			if (c === "{") depth++;
			else if (c === "}") depth--;
			else if (c === ">" && depth === 0) break;
		}
		found.push({ tag: match[1], props: source.slice(match.index! + match[0].length, i) });
	}
	return found;
}

describe("where lists open (#453)", () => {
	it("below, or above when there's more room, never beside the field", () => {
		expect(LIST_POSITIONING).toMatchObject({
			position: "below",
			fallbackPositions: ["above-start"],
		});
	});

	it("reads a whole tag, whatever order its props are in", () => {
		const [tag] = tags(
			"<Dropdown onOptionSelect={(_, d) => set(d)} positioning={LIST_POSITIONING}>",
		);
		expect(tag.props).toContain("positioning={LIST_POSITIONING}");
	});

	it.each(FILES)("%s: every list uses it, and searchable fields don't spell-check", (file) => {
		const found = tags(readFileSync(file, "utf8"));
		for (const { tag, props } of found) {
			expect(props, `${tag} in ${file}`).toContain("positioning={LIST_POSITIONING}");
			if (tag === "Combobox")
				expect(props, `${tag} in ${file}`).toContain("spellCheck={false}");
		}
	});

	it("the entity picker wraps long names and doesn't spell-check", () => {
		const source = readFileSync(
			join(SRC, "features/fetchxml/ui/LeftPane/EntityPicker.tsx"),
			"utf8",
		);
		expect(source).toContain('overflowWrap: "anywhere"');
		expect(source).toContain("spellCheck={false}");
	});
});
