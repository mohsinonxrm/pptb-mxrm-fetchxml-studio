/**
 * Focus for a node the tree's menu added (#282): which field, and when. It waits for menus to close,
 * for focus to come back and for a loading field, and never takes focus from someone who went on to
 * something else.
 */
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { firstFieldOf, focusWhenReady } from "./focusFirstField";

const frames = async (n: number) => {
	for (let i = 0; i < n; i++)
		await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
};
/** Until it holds: a busy CI machine draws fewer frames */
const until = async (predicate: () => boolean) => {
	for (let i = 0; i < 300 && !predicate(); i++) await frames(1);
	expect(predicate()).toBe(true);
};
const el = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;

beforeEach(() => {
	document.body.innerHTML = `
		<button id="trigger">More actions</button>
		<input id="elsewhere" />
		<div data-properties-of="n1">
			<button>Info</button>
			<input id="entity" />
			<div data-first-field=""><button>Info</button><input id="attribute" role="combobox" /></div>
		</div>`;
	el("trigger").focus();
});
afterEach(() => {
	document.body.innerHTML = "";
});

/** The Attribute field, loading or ready */
const setLoading = (loading: boolean) => {
	const field = el<HTMLInputElement>("attribute");
	field.disabled = loading;
	if (loading) field.setAttribute("aria-busy", "true");
	else field.removeAttribute("aria-busy");
};

describe("firstFieldOf", () => {
	it("is the marked field, not the one above it or a field's info button", () => {
		expect(firstFieldOf("n1")).toBe(el("attribute"));
		expect(firstFieldOf("n2")).toBeNull();
	});

	it("without a mark, or with a marked field that can't be used, is the first enabled one", () => {
		el<HTMLInputElement>("attribute").disabled = true;
		expect(firstFieldOf("n1")).toBe(el("entity"));
		el("attribute").parentElement!.removeAttribute("data-first-field");
		expect(firstFieldOf("n1")).toBe(el("entity"));
	});

	it("waits while the marked field loads", () => {
		setLoading(true);
		expect(firstFieldOf("n1")).toBe("loading");
	});
});

describe("focusWhenReady", () => {
	const find = () => firstFieldOf("n1");

	it("focuses the field once everything has settled", async () => {
		focusWhenReady(find);
		expect(document.activeElement).toBe(el("trigger"));
		await until(() => document.activeElement === el("attribute"));
	});

	it("waits for an open menu, then for focus to come back to its trigger, and still gets it", async () => {
		const menu = document.createElement("div");
		menu.setAttribute("role", "menu");
		menu.tabIndex = -1;
		document.body.append(menu);
		menu.focus();
		focusWhenReady(find);
		await frames(12);
		expect(document.activeElement).toBe(menu);
		menu.remove();
		// useFocusReturn's two frames
		await frames(2);
		el("trigger").focus();
		await until(() => document.activeElement === el("attribute"));
	});

	it("waits for a loading field", async () => {
		setLoading(true);
		focusWhenReady(find);
		await frames(15);
		expect(document.activeElement).toBe(el("trigger"));
		setLoading(false);
		await until(() => document.activeElement === el("attribute"));
	});

	it("waits for an editor that comes later, and for the drawer it's in to focus its Close button", async () => {
		const editor = document.querySelector("[data-properties-of]")!;
		const drawer = document.createElement("div");
		drawer.innerHTML = "<button id='close'>Close</button>";
		editor.remove();
		focusWhenReady(find);
		await frames(12);
		expect(document.activeElement).toBe(el("trigger"));
		// The drawer opens with the field still loading, and takes focus a moment later
		drawer.append(editor);
		document.body.append(drawer);
		setLoading(true);
		await frames(1);
		el("close").focus();
		await frames(10);
		setLoading(false);
		await until(() => document.activeElement === el("attribute"));
	});

	it("gives up when the user presses the pointer somewhere", async () => {
		focusWhenReady(find);
		el("elsewhere").dispatchEvent(new Event("pointerdown", { bubbles: true }));
		el("elsewhere").focus();
		await frames(15);
		expect(document.activeElement).toBe(el("elsewhere"));
	});

	it("gives up when the user is in another field by the time the menu has closed", async () => {
		focusWhenReady(find);
		el("elsewhere").focus();
		await frames(15);
		expect(document.activeElement).toBe(el("elsewhere"));
	});

	it("gives up when focus goes to another field while this one loads", async () => {
		setLoading(true);
		focusWhenReady(find);
		await frames(8);
		el("elsewhere").focus();
		await frames(3);
		setLoading(false);
		await frames(15);
		expect(document.activeElement).toBe(el("elsewhere"));
	});

	it("gives up when the user goes to another menu, and stays given up once it closes (late data)", async () => {
		setLoading(true);
		focusWhenReady(find);
		await frames(8);
		const menu = document.createElement("div");
		menu.setAttribute("role", "menu");
		document.body.append(menu);
		await frames(4);
		menu.remove();
		el("trigger").focus();
		await frames(8);
		setLoading(false);
		await frames(15);
		expect(document.activeElement).toBe(el("trigger"));
	});

	it("gives up on a key press, but not on the choosing key held down, or a modifier", async () => {
		const key = (init: KeyboardEventInit) =>
			el("trigger").dispatchEvent(new KeyboardEvent("keydown", { bubbles: true, ...init }));
		focusWhenReady(find);
		key({ key: "Enter", repeat: true });
		key({ key: "Control" });
		await until(() => document.activeElement === el("attribute"));

		el("trigger").focus();
		focusWhenReady(find);
		key({ key: "ArrowDown" });
		await frames(15);
		expect(document.activeElement).toBe(el("trigger"));
	});

	it("gives up when the target goes: the selection moved on", async () => {
		setLoading(true);
		focusWhenReady(find);
		await frames(8);
		const editor = document.querySelector("[data-properties-of]")!;
		editor.remove();
		await frames(3);
		setTimeout(() => document.body.append(editor), 0);
		await frames(3);
		setLoading(false);
		await frames(15);
		expect(document.activeElement).toBe(el("trigger"));
	});

	it("can be stopped", async () => {
		focusWhenReady(find)();
		await frames(12);
		expect(document.activeElement).toBe(el("trigger"));
	});
});
