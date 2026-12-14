/**
 * Save view (#189, rules from #69 and #142): overwriting names the environment and the view and
 * says there's no undo; a personal view shared read-only can't be overwritten and offers
 * "Save a copy…", which switches to a new personal view named after it.
 */
import { createElement } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
	button,
	cleanup,
	click,
	dialogText,
	deferred,
	expectDisabledWithReason,
	typeInto,
	flush,
	installHost,
	isDisabled,
	removeHost,
	render,
	toasts,
} from "../../../../shared/testing/ui";

const ME = "11111111-1111-1111-1111-111111111111";
const OTHER = "22222222-2222-2222-2222-222222222222";
const VIEW = "33333333-3333-3333-3333-333333333333";

const writeAccess = vi.fn(async (_id: string) => false as boolean | undefined);
const userQueryUpdate = vi.fn(async (_id: string, _data: unknown) => undefined as void);

vi.mock("../../api/pptbClient", async (importOriginal) => ({
	...(await importOriginal<typeof import("../../api/pptbClient")>()),
	whoAmI: vi.fn(async () => ({ UserId: ME, BusinessUnitId: "bu", OrganizationId: "org" })),
	checkSavedQueryPrivileges: vi.fn(async () => ({ canWrite: true, canPublish: true })),
	checkUserQueryPrivileges: vi.fn(async () => ({ canWrite: true })),
	checkUserQueryWriteAccess: (id: string) => writeAccess(id),
	validateFetchXmlExpression: vi.fn(async () => ({ ValidationResults: { Messages: [] } })),
	getUnmanagedSolutions: vi.fn(async () => []),
	getDefaultPublicView: vi.fn(async () => null),
	// Undefined: couldn't be read, so Save goes by what the dialog showed (#409)
	isActiveDefaultView: vi.fn(async () => undefined),
	getSolutionLabel: vi.fn(async () => null),
	validateSavedQuery: vi.fn(async () => undefined),
	updateSavedQuery: vi.fn(async () => undefined),
	updateUserQuery: (id: string, data: unknown) => userQueryUpdate(id, data),
	clearOtherDefaultPublicViews: vi.fn(async () => [
		{ id: "44444444-4444-4444-4444-444444444444", name: "Old default", error: "Access denied" },
	]),
}));

const { SaveViewDialog } = await import("./SaveViewDialog");
const { checkUserQueryPrivileges } = await import("../../api/pptbClient");

const FETCH = "<fetch><entity name='contact'><attribute name='fullname'/></entity></fetch>";
const LAYOUT =
	"<grid name='resultset' object='2' jump='fullname' select='1' icon='1' preview='1'><row name='result' id='contactid'><cell name='fullname' width='300'/></row></grid>";

const props = (loadedView: Parameters<typeof SaveViewDialog>[0]["loadedView"]) => ({
	open: true,
	onClose: () => {},
	onSaveComplete: () => {},
	mode: "save" as const,
	shouldPublish: false,
	fetchXml: FETCH,
	layoutXml: LAYOUT,
	entityLogicalName: "contact",
	entityDisplayName: "Contact",
	objectTypeCode: 2,
	primaryIdAttribute: "contactid",
	loadedView,
});

beforeEach(() => {
	vi.spyOn(console, "warn").mockImplementation(() => {});
	writeAccess.mockReset();
	userQueryUpdate.mockReset();
});

afterEach(() => {
	cleanup();
	removeHost();
	vi.restoreAllMocks();
});

describe("Save view: a personal view shared read-only (#142)", () => {
	it("can't be overwritten, says who shared it, and offers Save a copy…", async () => {
		installHost();
		writeAccess.mockResolvedValue(false);
		await render(
			createElement(
				SaveViewDialog,
				props({
					id: VIEW,
					type: "personal",
					name: "Amy's contacts",
					ownerId: OTHER,
					ownerName: "Amy Alberts",
				}),
			),
		);
		await flush();
		const text = dialogText();
		expect(text).toContain("Can't overwrite this view");
		expect(text).toContain(
			'Amy Alberts shared "Amy\'s contacts" with you without write access.',
		);
		expectDisabledWithReason(
			button("Save"),
			"This view can't be overwritten. Save a copy instead",
		);
		expect(writeAccess).toHaveBeenCalledWith(VIEW);

		await click(button("Save a copy…"));
		const copy = dialogText();
		expect(copy).not.toContain("Can't overwrite this view");
		expect(copy).toContain("A new personal view");
		expect(
			document.querySelector<HTMLInputElement>('[role="dialog"] input[type="text"]')?.value,
		).toBe("Amy's contacts (copy)");
		expect(isDisabled(button("Save"))).toBe(false);
	});

	it("a shared view with write access can be overwritten", async () => {
		installHost();
		writeAccess.mockResolvedValue(true);
		await render(
			createElement(
				SaveViewDialog,
				props({
					id: VIEW,
					type: "personal",
					name: "Team contacts",
					ownerId: OTHER,
					ownerName: "Amy Alberts",
				}),
			),
		);
		await flush();
		expect(dialogText()).not.toContain("Can't overwrite this view");
		expect(isDisabled(button("Save"))).toBe(false);
	});
});

describe("Save view: overwriting your own view (#69)", () => {
	it("names the environment and the view, and says there's no undo", async () => {
		installHost({ connection: { name: "CRM279420" } });
		await render(
			createElement(
				SaveViewDialog,
				props({ id: VIEW, type: "personal", name: "My contacts", ownerId: ME }),
			),
		);
		await flush();
		const text = dialogText();
		expect(text).toContain("CRM279420");
		expect(text).toContain('The personal view "My contacts" (overwritten)');
		expect(text).toContain("There's no undo: the view's current definition is replaced.");
		expect(isDisabled(button("Save"))).toBe(false);
	});
});

describe("Save view: a default view that couldn't be cleared (#307, #277)", () => {
	it("is a warning toast that stays, not a host notification; the view is reported unpublished", async () => {
		const host = installHost({ connection: { name: "CRM279420" } });
		// The view is the default when the dialog opens and when Save writes (#409)
		const { getDefaultPublicView, isActiveDefaultView } = await import("../../api/pptbClient");
		vi.mocked(getDefaultPublicView).mockResolvedValueOnce({
			id: VIEW,
			name: "Active contacts",
		});
		vi.mocked(isActiveDefaultView).mockResolvedValueOnce(true);
		const onSaveComplete = vi.fn();
		await render(
			createElement(SaveViewDialog, {
				...props({
					id: VIEW,
					type: "system",
					name: "Active contacts",
					queryType: 0,
					isCustomizable: true,
					isManaged: false,
					isDefault: true,
				}),
				onSaveComplete,
			}),
		);
		await flush();
		await click(button(/^Save/));
		await flush(10);
		expect(onSaveComplete).toHaveBeenCalledWith(
			VIEW,
			"system",
			"Active contacts",
			expect.objectContaining({ published: false }),
		);
		expect(toasts()).toEqual([
			expect.stringMatching(/^Another view is still a default view\. Dismiss.*Old default/),
		]);
		expect(host.notifications).toEqual([]);
	});
});

describe("Save view: the buttons say why, and keep focus while saving (#279)", () => {
	it("Save asks for a name", async () => {
		installHost();
		await render(
			createElement(
				SaveViewDialog,
				props({ id: VIEW, type: "personal", name: "My contacts", ownerId: ME }),
			),
		);
		await flush();
		await typeInto(
			document.querySelector<HTMLInputElement>('[role="dialog"] input[type="text"]'),
			"  ",
		);
		expectDisabledWithReason(button("Save"), "Enter a name");
	});

	it("while saving: Save reads Saving… and keeps focus; Cancel says to wait", async () => {
		installHost();
		const saving = deferred<void>();
		userQueryUpdate.mockImplementation(() => saving.promise);
		await render(
			createElement(
				SaveViewDialog,
				props({ id: VIEW, type: "personal", name: "My contacts", ownerId: ME }),
			),
		);
		await flush();
		const save = button("Save");
		save?.focus();
		await click(save);
		await flush();
		const busy = button("Saving…");
		expect(busy).toBe(save);
		expect(document.activeElement).toBe(busy);
		expectDisabledWithReason(busy, "Wait for the save to finish");
		expectDisabledWithReason(button("Cancel"), "Wait for the save to finish");
		expectDisabledWithReason(
			document.querySelector<HTMLElement>('[role="dialog"] button[aria-label="Close"]'),
			"Wait for the save to finish",
		);
		saving.resolve();
		await flush();
	});
});

describe("Save view while your permissions are checked (#279 review)", () => {
	it("Save says it's checking, not that you lack the permission", async () => {
		installHost();
		const check = deferred<{ canWrite: boolean }>();
		vi.mocked(checkUserQueryPrivileges).mockImplementationOnce(() => check.promise);
		await render(
			createElement(SaveViewDialog, {
				...props(null),
				mode: "saveAs" as const,
			}),
		);
		await flush();
		await typeInto(
			document.querySelector<HTMLInputElement>('[role="dialog"] input[type="text"]'),
			"FXS TEST view",
		);
		expectDisabledWithReason(button("Save"), "Checking your permissions…");
		expect(dialogText()).not.toContain("You don't have permission");
		check.resolve({ canWrite: true });
		await flush();
		expect(isDisabled(button("Save"))).toBe(false);
	});
});

describe("Save view: replacing the default public view (#371)", () => {
	const DEFAULT = { id: VIEW, name: "Active contacts" };
	const systemView = (extra: Record<string, unknown> = {}) => ({
		id: VIEW,
		type: "system" as const,
		name: "Active contacts",
		queryType: 0,
		isCustomizable: true,
		isManaged: false,
		isDefault: true,
		...extra,
	});
	const hint = () => dialogText();

	beforeEach(async () => {
		const { getDefaultPublicView } = await import("../../api/pptbClient");
		vi.mocked(getDefaultPublicView).mockResolvedValue(DEFAULT);
	});

	it("Save as a new system view from the default view says it replaces it", async () => {
		installHost();
		await render(
			createElement(SaveViewDialog, { ...props(systemView()), mode: "saveAs" as const }),
		);
		await flush();
		await click(
			[...document.querySelectorAll<HTMLInputElement>('input[type="radio"]')].find(
				(r) => r.value === "system",
			),
		);
		await flush(5);
		expect(hint()).toContain(
			'Replaces "Active contacts" as the default public view for Contact.',
		);
	});

	it("overwriting another public view still says it replaces the default", async () => {
		installHost();
		const other = "55555555-5555-5555-5555-555555555555";
		await render(
			createElement(
				SaveViewDialog,
				props(systemView({ id: other, name: "Inactive contacts", isDefault: false })),
			),
		);
		await flush(5);
		expect(hint()).toContain(
			'Replaces "Active contacts" as the default public view for Contact.',
		);
	});

	it("overwriting a view that became the default after it was loaded doesn't say it replaces itself", async () => {
		installHost();
		// Loaded before someone made it the default: its isDefault is stale
		await render(createElement(SaveViewDialog, props(systemView({ isDefault: false }))));
		await flush(5);
		expect(hint()).not.toContain("Replaces");
	});

	it("overwriting the default view itself says it's the default, not that it replaces itself", async () => {
		installHost();
		await render(createElement(SaveViewDialog, props(systemView())));
		await flush(5);
		expect(hint()).toContain("This is the default view.");
		expect(hint()).not.toContain("Replaces");
	});
	it("Save a copy of the default view as a system view says it replaces it (review)", async () => {
		installHost();
		// A default view that can't be customized: Save offers only a copy (#93)
		await render(createElement(SaveViewDialog, props(systemView({ isCustomizable: false }))));
		await flush(5);
		await click(button("Save a copy…"));
		await click(
			[...document.querySelectorAll<HTMLInputElement>('input[type="radio"]')].find(
				(r) => r.value === "system",
			),
		);
		await flush(5);
		expect(hint()).toContain(
			'Replaces "Active contacts" as the default public view for Contact.',
		);
	});
});

describe("Save view: the default view changed since the view was loaded (#409)", () => {
	const OTHER_DEFAULT = {
		id: "66666666-6666-6666-6666-666666666666",
		name: "My active contacts",
	};
	const systemView = (extra: Record<string, unknown> = {}) => ({
		id: VIEW,
		type: "system" as const,
		name: "Active contacts",
		queryType: 0,
		isCustomizable: true,
		isManaged: false,
		isDefault: true,
		...extra,
	});
	const checkbox = () =>
		[...document.querySelectorAll<HTMLInputElement>('input[type="checkbox"]')].find((c) =>
			c.closest(".fui-Checkbox")?.textContent?.includes("Set as default view"),
		);
	let api: typeof import("../../api/pptbClient");

	beforeEach(async () => {
		api = await import("../../api/pptbClient");
		vi.mocked(api.getDefaultPublicView).mockReset();
		vi.mocked(api.isActiveDefaultView).mockReset();
		vi.mocked(api.clearOtherDefaultPublicViews).mockReset();
		vi.mocked(api.clearOtherDefaultPublicViews).mockResolvedValue([]);
		vi.mocked(api.updateSavedQuery).mockClear();
	});

	const save = async (onSaveComplete = vi.fn()) => {
		await render(createElement(SaveViewDialog, { ...props(systemView()), onSaveComplete }));
		await flush(5);
		return onSaveComplete;
	};

	it("a view loaded as the default, that isn't any more, isn't shown as the default", async () => {
		installHost();
		vi.mocked(api.getDefaultPublicView).mockResolvedValue(OTHER_DEFAULT);
		await save();
		expect(dialogText()).not.toContain("This is the default view.");
		expect(dialogText()).toContain(
			'Replaces "My active contacts" as the default public view for Contact.',
		);
		expect(checkbox()?.disabled).toBe(false);
		// Not ticked from the stale value: Save would make it the default again and clear the real one
		expect(checkbox()?.checked).toBe(false);
	});

	it("overwriting it leaves the other default alone, and doesn't report it as the default", async () => {
		installHost();
		vi.mocked(api.getDefaultPublicView).mockResolvedValue(OTHER_DEFAULT);
		vi.mocked(api.isActiveDefaultView).mockResolvedValue(false);
		const onSaveComplete = await save();
		await click(button(/^Save/));
		await flush(10);
		expect(api.clearOtherDefaultPublicViews).not.toHaveBeenCalled();
		expect(api.updateSavedQuery).toHaveBeenCalledWith(
			VIEW,
			expect.not.objectContaining({ isdefault: expect.anything() }),
		);
		expect(onSaveComplete).toHaveBeenCalledWith(
			VIEW,
			"system",
			"Active contacts",
			expect.objectContaining({ isDefault: false }),
		);
	});

	it("checks again at Save: a default changed while the dialog was open isn't cleared", async () => {
		installHost();
		// The default when the dialog opened, not any more when Save writes
		vi.mocked(api.getDefaultPublicView).mockResolvedValue({
			id: VIEW,
			name: "Active contacts",
		});
		vi.mocked(api.isActiveDefaultView).mockResolvedValueOnce(true).mockResolvedValueOnce(false);
		const onSaveComplete = await save();
		expect(dialogText()).toContain("This is the default view.");
		expect(checkbox()?.checked).toBe(true);
		expect(checkbox()?.disabled).toBe(true);
		await click(button(/^Save/));
		await flush(10);
		expect(api.isActiveDefaultView).toHaveBeenCalledTimes(2);
		expect(api.isActiveDefaultView).toHaveBeenLastCalledWith(VIEW);
		expect(api.clearOtherDefaultPublicViews).not.toHaveBeenCalled();
		expect(onSaveComplete).toHaveBeenCalledWith(
			VIEW,
			"system",
			"Active contacts",
			expect.objectContaining({ isDefault: false }),
		);
	});

	it("still the default at Save: other defaults are cleared, as before (#307)", async () => {
		installHost();
		vi.mocked(api.getDefaultPublicView).mockResolvedValue({
			id: VIEW,
			name: "Active contacts",
		});
		vi.mocked(api.isActiveDefaultView).mockResolvedValue(true);
		const onSaveComplete = await save();
		await click(button(/^Save/));
		await flush(10);
		expect(api.clearOtherDefaultPublicViews).toHaveBeenCalledWith("contact", VIEW);
		expect(onSaveComplete).toHaveBeenCalledWith(
			VIEW,
			"system",
			"Active contacts",
			expect.objectContaining({ isDefault: true }),
		);
	});

	it("when neither read works, Save goes by the loaded view, as before", async () => {
		installHost();
		vi.mocked(api.getDefaultPublicView).mockResolvedValue(undefined);
		vi.mocked(api.isActiveDefaultView).mockResolvedValue(undefined);
		await save();
		expect(dialogText()).toContain("This is the default view.");
		await click(button(/^Save/));
		await flush(10);
		expect(api.clearOtherDefaultPublicViews).toHaveBeenCalledWith("contact", VIEW);
	});

	it("the same id with braces or in upper case is the same view", async () => {
		installHost();
		vi.mocked(api.getDefaultPublicView).mockResolvedValue({
			id: `{${VIEW.toUpperCase()}}`,
			name: "Active contacts",
		});
		await save();
		expect(dialogText()).toContain("This is the default view.");
		expect(dialogText()).not.toContain("Replaces");
	});

	it("reopened for another entity, the previous entity's default isn't shown while it reads", async () => {
		installHost();
		vi.mocked(api.getDefaultPublicView).mockResolvedValueOnce(OTHER_DEFAULT);
		const other = "77777777-7777-7777-7777-777777777777";
		const view = systemView({ id: other, name: "Inactive contacts", isDefault: false });
		await render(createElement(SaveViewDialog, props(view)));
		await flush(5);
		expect(dialogText()).toContain('Replaces "My active contacts"');
		await render(createElement(SaveViewDialog, { ...props(view), open: false }));
		await flush(5);
		const pending = deferred<{ id: string; name: string } | null | undefined>();
		vi.mocked(api.getDefaultPublicView).mockReturnValueOnce(pending.promise);
		await render(
			createElement(SaveViewDialog, {
				...props(view),
				entityLogicalName: "account",
				entityDisplayName: "Account",
			}),
		);
		await flush(5);
		expect(dialogText()).not.toContain("My active contacts");
		pending.resolve({ id: "88888888-8888-8888-8888-888888888888", name: "Active accounts" });
		await flush(5);
		expect(dialogText()).toContain(
			'Replaces "Active accounts" as the default public view for Account.',
		);
	});

	it("two defaults left by older versions: the loaded one shows as the default, and Save keeps it the only one (review)", async () => {
		installHost();
		// The entity-wide read happens to name the other default; the view's own record says it's one too
		vi.mocked(api.getDefaultPublicView).mockResolvedValue(OTHER_DEFAULT);
		vi.mocked(api.isActiveDefaultView).mockResolvedValue(true);
		const onSaveComplete = await save();
		expect(dialogText()).toContain("This is the default view.");
		expect(dialogText()).not.toContain("Replaces");
		expect(checkbox()?.checked).toBe(true);
		await click(button(/^Save/));
		await flush(10);
		expect(api.clearOtherDefaultPublicViews).toHaveBeenCalledWith("contact", VIEW);
		expect(onSaveComplete).toHaveBeenCalledWith(
			VIEW,
			"system",
			"Active contacts",
			expect.objectContaining({ isDefault: true }),
		);
	});

	it("ticking Set as default view on another public view makes it the default and clears the old one (review)", async () => {
		installHost();
		vi.mocked(api.getDefaultPublicView).mockResolvedValue(OTHER_DEFAULT);
		vi.mocked(api.isActiveDefaultView).mockResolvedValue(false);
		const onSaveComplete = vi.fn();
		await render(
			createElement(SaveViewDialog, {
				...props(systemView({ isDefault: false })),
				onSaveComplete,
			}),
		);
		await flush(5);
		expect(checkbox()?.checked).toBe(false);
		await click(checkbox());
		await click(button(/^Save/));
		await flush(10);
		expect(api.updateSavedQuery).toHaveBeenCalledWith(
			VIEW,
			expect.objectContaining({ isdefault: true }),
		);
		expect(api.clearOtherDefaultPublicViews).toHaveBeenCalledWith("contact", VIEW);
		expect(onSaveComplete).toHaveBeenCalledWith(
			VIEW,
			"system",
			"Active contacts",
			expect.objectContaining({ isDefault: true }),
		);
	});

	it("a tick made before the reads return is dropped when the view turns out to be the default (review)", async () => {
		installHost();
		const opening = deferred<boolean | undefined>();
		vi.mocked(api.getDefaultPublicView).mockResolvedValue(OTHER_DEFAULT);
		vi.mocked(api.isActiveDefaultView)
			.mockReturnValueOnce(opening.promise)
			.mockResolvedValueOnce(false);
		await render(createElement(SaveViewDialog, props(systemView({ isDefault: false }))));
		await flush(5);
		await click(checkbox());
		expect(checkbox()?.checked).toBe(true);
		opening.resolve(true);
		await flush(5);
		expect(checkbox()?.disabled).toBe(true);
		// No longer the default when Save writes: the dropped tick doesn't make it one
		await click(button(/^Save/));
		await flush(10);
		expect(api.updateSavedQuery).toHaveBeenCalledWith(
			VIEW,
			expect.not.objectContaining({ isdefault: expect.anything() }),
		);
		expect(api.clearOtherDefaultPublicViews).not.toHaveBeenCalled();
	});

	it("Save as and personal views don't read the view's default record", async () => {
		installHost();
		vi.mocked(api.getDefaultPublicView).mockResolvedValue(OTHER_DEFAULT);
		await render(
			createElement(SaveViewDialog, { ...props(systemView()), mode: "saveAs" as const }),
		);
		await flush(5);
		cleanup();
		writeAccess.mockResolvedValue(true);
		await render(
			createElement(
				SaveViewDialog,
				props({ id: VIEW, type: "personal", name: "My contacts", ownerId: ME }),
			),
		);
		await flush(5);
		await click(button(/^Save/));
		await flush(10);
		expect(api.isActiveDefaultView).not.toHaveBeenCalled();
	});
});
