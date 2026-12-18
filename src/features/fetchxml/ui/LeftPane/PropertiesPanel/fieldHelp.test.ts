/**
 * A field's help (#284, owner decision of 2026-12-17): one short sentence is a hint under the field;
 * the ⓘ stays only for a Learn more link; longer help stays in the popover.
 */
import { createElement } from "react";
import { afterEach, describe, expect, it } from "vitest";
import { Input } from "@fluentui/react-components";
import { cleanup, render } from "../../../../../shared/testing/ui";
import { Info, InfoCheckbox, InfoField } from "./fields";

afterEach(() => cleanup());

const field = async (info: ReturnType<typeof createElement>, hint?: string) => {
	await render(
		createElement(InfoField, { label: "Alias", info, hint, children: createElement(Input) }),
	);
	return {
		hint: document.querySelector(".fui-Field__hint")?.textContent ?? undefined,
		info: !!document.querySelector(
			".fui-InfoLabel__infoButton, button[aria-label*='information']",
		),
	};
};

describe("field help (#284)", () => {
	it("one short sentence is a hint, and the ⓘ stays for its Learn more link", async () => {
		expect(
			await field(
				createElement(Info, { text: "Renames the result column.", href: "https://x" }),
			),
		).toEqual({
			hint: "Renames the result column.",
			info: true,
		});
		cleanup();
		expect(await field(createElement(Info, { text: "Renames the result column." }))).toEqual({
			hint: "Renames the result column.",
			info: false,
		});
	});

	it("longer help, or two sentences, stays in the popover", async () => {
		expect(
			await field(
				createElement(Info, {
					text: "Renames the result column. Sorts on this attribute then use the alias.",
				}),
			),
		).toEqual({ hint: undefined, info: true });
		cleanup();
		expect(await field(createElement(Info, { text: "x".repeat(101) }))).toEqual({
			hint: undefined,
			info: true,
		});
	});

	it("a hint the field has besides comes after it", async () => {
		expect(
			(await field(createElement(Info, { text: "The function." }), "Limited to count here."))
				.hint,
		).toBe("The function. Limited to count here.");
	});

	it("checkboxes too", async () => {
		await render(
			createElement(InfoCheckbox, {
				label: "Distinct",
				info: createElement(Info, { text: "Leaves out duplicate rows from the results." }),
				checked: false,
				onChange: () => {},
			}),
		);
		expect(document.querySelector(".fui-Field__hint")?.textContent).toBe(
			"Leaves out duplicate rows from the results.",
		);
	});
});
