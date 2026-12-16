/** The Color icon style: multicolor where Fluent has a Color version, filled otherwise (#230, #239) */
import { createElement } from "react";
import { afterEach, describe, expect, it } from "vitest";
import * as fluentIcons from "@fluentui/react-icons";
import { TreeNodeIcon } from "./TreeNodeIcon";
import { ATTRIBUTE_TYPE_ICONS, NODE_ICONS, type TreeIconName } from "../../model/treeIcons";
import { cleanup, render } from "../../../../shared/testing/ui";

afterEach(() => cleanup());

const FORMAT_ICONS: TreeIconName[] = [
	"Mail",
	"Call",
	"Globe",
	"DataTrending",
	"Timer",
	"GlobeClock",
	"LocalLanguage",
	"CalendarLtr",
];
const NAMES = [
	...new Set<TreeIconName>([
		...Object.values(NODE_ICONS).map((n) => n.icon),
		...Object.values(ATTRIBUTE_TYPE_ICONS),
		...FORMAT_ICONS,
	]),
];

describe("the Color icon style", () => {
	it("is multicolor for exactly the icons the installed package has in color", async () => {
		await render(
			createElement(
				"div",
				null,
				NAMES.map((icon) =>
					createElement(TreeNodeIcon, {
						key: icon,
						role: "column",
						icon,
						iconStyle: "color",
					}),
				),
			),
		);
		const multicolor = NAMES.filter(
			(n) => document.querySelector(`[data-icon="${n}"]`)?.tagName === "SPAN",
		);
		// Date only borrows Calendar's: CalendarLtr has none
		const expected = NAMES.filter(
			(n) => `${n === "CalendarLtr" ? "Calendar" : n}20Color` in fluentIcons,
		);
		expect(multicolor).toEqual(expected);
		expect(multicolor.filter((n) => FORMAT_ICONS.includes(n))).toEqual([
			"Mail",
			"Globe",
			"DataTrending",
			"CalendarLtr",
		]);
		expect("CalendarLtr20Color" in fluentIcons).toBe(false);
	});
});
