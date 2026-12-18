# FetchXML Studio for Power Platform ToolBox

A powerful, modern FetchXML query builder and data explorer for [Power Platform ToolBox](https://github.com/PowerPlatformToolBox/desktop-app). Inspired by the XrmToolBox FetchXML Builder, reimagined with React 18, Fluent UI v9, and seamless Dataverse integration.

![Version](https://raw.githubusercontent.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/refs/tags/v1.8.0-beta.2/assets/badges/version.svg)
![CI](https://github.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/actions/workflows/ci.yml/badge.svg?branch=dev)
![Power Platform ToolBox 1.2.8 or later](https://raw.githubusercontent.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/refs/tags/v1.8.0-beta.2/assets/badges/pptb.svg)
![@pptb/types 1.2.8](https://raw.githubusercontent.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/refs/tags/v1.8.0-beta.2/assets/badges/pptb-types.svg)
![React 18](https://raw.githubusercontent.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/refs/tags/v1.8.0-beta.2/assets/badges/react.svg)
![TypeScript 5.9](https://raw.githubusercontent.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/refs/tags/v1.8.0-beta.2/assets/badges/typescript.svg)
![Fluent UI v9](https://raw.githubusercontent.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/refs/tags/v1.8.0-beta.2/assets/badges/fluent-ui.svg)
![License AGPL-3.0-only](https://raw.githubusercontent.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/refs/tags/v1.8.0-beta.2/assets/badges/license.svg)

![FetchXML Studio in Power Platform ToolBox: the query tree and properties on the left, the results grid on the right](https://raw.githubusercontent.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/refs/heads/main/assets/screenshots/results-light.png)

## ✨ Features

### 🔧 Visual Query Builder
- **The tree's root is the entity picker** — The root node shows the entity ("Account", with its logical name `account` beside it when the tree is wide enough). Its **Change entity…** button, or the picker in its properties, changes the entity: the query starts over for the new entity. When it has attributes, sorts, filters or link-entities, FetchXML Studio asks first, and a toast then offers **Undo**; an empty root changes at once. On first run the top of the tree is the picker itself; each entity is listed by display name, then logical name and entity set, and typing matches any of them. Properties show the entity's display name, logical name and entity set
- **Tree-based hierarchy** — Build FetchXML queries visually with entities, attributes, filters, orders, and link-entities. The root entity opens whenever a query is loaded (at launch, Open view, Parse to tree or Change entity), so its nodes show straight away; one you collapse stays collapsed, also across Undo and Redo
  - **Icons by node type and column type** — Color shows what a node does: entities blue, attributes teal, criteria orange, sort grape, the query in the brand color. The icon shows what it is; attributes show their Dataverse column type (text, number, currency, date, choice, lookup, owner, key for the primary key…), and calculated, rollup and formula columns get a badge. Some formats have their own icon: email, phone, URL and ticker symbol text, duration, time zone and language whole numbers, and date-only dates. The type's icon shows first and is refined once the format is read; only the formats the query needs are read (those of its attributes' types, and of whole numbers used in conditions), at most three cached requests per entity, and if a read fails the type's icon stays. **Settings › Tree icons** switches between tinted icons (default) and Fluent's multicolor Color icons
  - **Selected node** — The node shown in the properties panel is highlighted (selected background and indicator bar, `aria-selected`; in Windows high contrast, the system highlight colours). Click a row or press Enter to select it, which leaves its branch open or closed as it is; the chevron opens and closes a branch, and arrow keys move between rows and expand or collapse branches
  - **One menu on every row** — Right-click a row, press **Shift+F10** or the menu key, or use its **More actions** (…) button: the same menu each time, starting with what can be added ("Add to Account", "Add to this filter"). An entity or link-entity offers All attributes, Select attributes…, Blank attribute, Order by, Filter and Link-entity; once it has a filter, **Condition (in the existing filter)** takes the place of Filter. A filter offers Condition, Sub-filter and Link-entity (any/not any/all). From an attribute, a sort or a condition you can add another one beside it, and from a condition a sub-filter too. The root entity also has **Change entity…**
  - **Start from an attribute** — An attribute's menu has **Filter on this attribute**, which adds a condition on it (Equals) and puts the cursor in **Value**, and **Order by this attribute**. The condition goes into the entity's "All of these (and)" filter; if it only has an "Any of these (or)" filter, that one and the condition go into a new "and" filter, so the results narrow. In an aggregate query the sort uses the attribute's alias. An item that can't act says why, such as "The query is already sorted by this attribute"
  - **Duplicate and copy a node** — **Duplicate** (`Ctrl+D`) puts a copy of a condition, a filter or a link-entity, with everything in it, right after it; in an aggregate query also of an attribute. A copied link-entity gets its own alias, and so do the attributes in it that have one; what's inside the copy and uses those aliases follows them. When a filter or a sort uses a link-entity's name instead of its alias, Duplicate asks for the alias first, as Dataverse would reject the query. **Copy FetchXML for this node** (`Ctrl+C`) copies any node below the query itself, as it's written in the query
  - **Move nodes** — Point at a row, move to it with the keyboard or select it, and a gripper shows at its left. **Drag** it: a line shows where the node lands, or an outline the filter it goes into, with the place in words by the pointer; where it can't go, the pointer says why. Waiting over a closed filter opens it, and the tree scrolls near its edges. **Click** the gripper for **Move up**, **Move down**, **Move to top**, **Move to bottom** and **Move to filter**, which lists the entity's other filters. With the **keyboard**, `Alt+Up` and `Alt+Down` move the focused row one place, and `Space` picks it up: the arrow keys step through the places it can go, `Enter` drops it, `Escape` puts it back, and screen readers hear each place. Attributes, sorts and link-entities change places among themselves under their entity; conditions and sub-filters also move to another filter of the same entity, also from "and" to "or". A link-entity doesn't move past one it compares with, and nothing moves into the filter of the results grid's column filters. Moving an attribute changes the FetchXML only: the grid's column order is set in **Edit columns**. A drop has **Undo** in a toast; `Alt+Up` / `Alt+Down` within a second of each other are one undo step
  - **Ready to fill in** — What you add is selected, and the cursor goes to its first field in Properties (the Properties drawer or peek opens when that's where they are). A **Filter** or **Sub-filter** comes with one blank condition inside, so the next thing you do is choose its attribute; **Undo** takes both back in one step. Conditions, attributes, sorts and link-entities start blank, and the tree and **Advisories** say what to choose ("Choose an attribute…"). Choosing a relationship fills in a link-entity's entity, attributes and alias. A condition's operator starts as **Equals**, and choosing or changing the attribute keeps the operator while the new attribute's type has it, so the value is usually all that's left
  - **Delete, with Undo** — **Delete** is last in the menu. It deletes at once, also when there are items inside, and a toast says what went (`Deleted "All of these (and)" and 6 items inside it`) with **Undo**. Adds and Select attributes offer **Undo** in a toast too; a toast goes as soon as something else changes the query
  - **Tree toolbar** — Above the tree, always in this order: **Add**, **Delete**, **Undo**, **Redo** and **More**. **Add** lists what the selected node's menu can add, and **Delete** deletes it as its menu's Delete does. When they can't act, they stay focusable and say why: nothing can be added to the query or to All attributes, and the root entity can't be deleted ("Use Change entity… instead"). **More** holds **Expand all**, **Collapse all** (which leaves the query open and its root entity showing, closed) and **Change entity…**, which opens the root row's picker. If the tree itself can't be shown, the commands that need it say so. In a narrow pane, **Redo** moves into **More** first, then **Undo**, then **Delete**, then **Add**
  - **Undo and redo** — **Undo** and **Redo** in the tree toolbar take back the last change to the query and put it back: adding, deleting or editing a node, Select attributes, Change entity, Parse to tree, and the results grid's sorts, column filters and column changes. Their tooltips name the step ("Undo: Delete filter (Ctrl+Z)"); with nothing to undo they say "Nothing to undo". **Ctrl+Z** undoes and **Ctrl+Y** or **Ctrl+Shift+Z** redo from the tree, the grid or a button; text fields and the FetchXML editor keep their own undo, and the keys wait while a modal dialog, a menu or a dropdown's list is open (they work beside the Properties drawer). Typing in one field is one step; an undone node comes back selected; column widths and Retrieve all records aren't undone. Up to 100 steps are kept; **New**, **Open view** and a new connection start a fresh history. Screen readers hear what changed ("Undone: Delete filter"), also from a toast's **Undo**.
  - **Readable rows** — Rows read as words, with display names: "Account Name", "Sort: Account Name ascending", "All of these (and)", "Status equals Active", "Annual Revenue is greater than 1,000,000", "Created On last 3 days", "Contact (pc) · outer join". Conditions use the model-driven app's operator words; choice, status and two-option values show their labels, numbers are written in your locale with every digit ("Employees equals 5,000"; a whole number column with a format, such as a duration, time zone or language code, stays as written, and so does any whole number until its format is known), between reads "between 1 and 5", a condition on a link-entity's attribute keeps its alias ("pc.Created On today"), and a lookup shows the record's name when the query carries it (`uiname`, as saved views write it), otherwise the first 8 characters of its ID, with the full value in a tooltip; a hierarchy operator's record ID is cut the same way. No Dataverse request is made just for a record's name, and changing a condition's value or attribute drops the saved name, so it never names the wrong record. When the tree is 340 px or wider, each row's logical form follows its label in smaller, quieter text (`statecode eq = 0`, `name`, `filter`, `pc (outer)`; a link-entity without an alias names its lookup, `contact via primarycontactid (outer)`); screen readers hear it once, as the row's description, at any width. Labels stay on one line and end in "…" when the pane is too narrow (the caption goes first; badges and icons always show), so rows keep their height; pointing at such a row, or moving to it with the keyboard, shows all of its text beside it. Until an entity's metadata has loaded, rows show logical names. **Settings › Tree labels** can put the logical form first instead (`statecode eq = 0`, `filter (and)`, `order name ascending`, `contact (pc, outer)`), with the readable one after it at that width; choices then show their values. Rows with nothing inside have no chevron. A link-entity that can return attributes but has none says "(no attributes)".
- **Scope chip** — One button in the builder pane's bar, above the tree, always shows where entities come from (`Contoso › Sales Core v1.2.0`, `All entities`, or **Choose scope** when nothing is picked) and opens the scope popover: **Show entities from** (Publisher → solution, Solution only, All entities), **Publishers**, **Solutions** (two lines: name, then unique name and version; grouped Unmanaged / Managed) and **Advanced Find only**. Changes apply right away. The selection is remembered for each environment, and a tip points at the chip the first time there's no scope. When the pane is narrow, the chip's text is cut off (its tooltip gives the whole scope); with less than 160 px, it becomes an icon that opens the same popover, and its tooltip names the scope. Settings has no scope options. The same design is used in Dataverse Request Studio and Command Bar Studio
- **Query options** — The query node's Properties have **Find an option**, a search that also finds advanced options (by label or FetchXML name, such as `useraworderby`), and **Show advanced**. Sections: **Results**, **Paging**, **Data source**, **Performance** and **Time zone**. Advanced options (sort option sets by value, page number, paging cookie, late materialize, query hints, aggregate row limit, no lock and UTC offset) are hidden until **Show advanced** is on, which lasts for the session; one that is set always shows, with "Advanced option, shown because it's set.", and a count says how many are hidden. **Retrieve all records** is in **Paging**, with its caution as a hint; while **Maximum rows (top)** is set it's off and disabled with the reason, and comes back on when top is cleared
- **Properties header** — Properties open with the selected node's name as their heading ("Condition · Annual Revenue", "Filter (and)", "Query options"), with its icon, the number of errors it has (each is also said at its field), and a **More actions** (…) menu with the node's own commands from its tree row's menu (Duplicate, Copy FetchXML for this node, Change entity… on the root entity, and Delete; the adds stay on the row). Under it, the path to the node ("Query › Account › Filter (and) › Annual Revenue"): select a part to go to that node. Attributes and conditions read as in the tree ("Account Name (as a1)", "pc.Full Name"), with logical names when **Settings › Tree labels** is set to them. In a narrow window the Properties drawer's title names the node, and the path is under it
- **Property panel for every node** — Fetch options, entity, attributes, all-attributes, sorts, filters, conditions and link-entities each have an editor covering the full FetchXML reference. Every field explains itself: a short sentence as a hint under it, a longer one in an info popover, and a link to Microsoft Learn in the popover. Pickers list each attribute, choice and Yes/No value on two lines: the name, then its logical name or stored value; a chosen choice reads as its label ("Active"). Radio buttons are listed one under another. Lists in Properties and **Filter by…** open below their field, or above it when there's more room there, never beside it. If an entity's columns or details can't be loaded (a missing privilege, throttling, the network), the editor says so with Dataverse's reason and **Retry**, and keeps working with free text; the relationship picker does the same.
  - **Docs-driven helpers** — Like / begins-with / ends-with values have a wildcard helper: Contains, Begins with, Ends with or a custom pattern, plus "Match literally", which escapes `%`, `_` and `[`. Hierarchy operators (under, above…) pick a record by name, with a Record ID fallback. Undocumented settings (UTC offset, condition aggregate) are labelled as such.
  - **Operators in the app's order** — The **Operator** list follows the model-driven app's filter editor for each type (text: Equals, Does not equal, Contains, Begins with…; numbers and currency: Equals… Is less than or equal to; dates: On, On or after, On or before, Yesterday…; an owner: the current-user operators first), and the operators the app doesn't have sit beside their relatives: **In** and **Not in** after Does not equal, **Between** and **Not between** after the comparisons, the hierarchy operators after the user and business unit ones. `like` reads **Contains** for `%text%` and **Matches pattern** for any other pattern, in Properties, the tree and the column filter tags. A choice, Yes/No or lookup attribute says where its label text is ("To match the label text, filter on statuscodename"), since text operators only work there; label attributes take every text operator
  - **Money values** — A currency attribute's value is a number field with the organization's base currency symbol, and keeps every digit as typed. **Between** and **Not between** have a **From** and a **To** field, for numbers, currency and dates. A condition still compares in each record's own currency
  - **Metadata-driven** — Attribute pickers, operators, value pickers, aggregate functions, date grouping, sortable attributes and compare-to-attribute choices follow each attribute's metadata, so the panel only offers what Dataverse accepts.
  - **Dates as Dataverse reads them** — A picked date is written as `2024-03-14` for Date Only columns and the **on / on or before / on or after** operators (which then take a date only), as the wall clock for Time Zone Independent columns, and as the wall clock with your Dataverse time zone's offset for other date and time columns (`2024-03-14T09:00:00+09:00`). The time picker says which time zone it uses: your Dataverse Personal Options time zone, not the computer's. Offsets follow that time zone's current daylight-saving rule. Values loaded from FetchXML stay as written until you pick a new one.
  - **Shows problems where they are** — Rule errors and warnings appear on the field they're about and as an icon at the end of their tree row, after its badges, that stays put when the row's commands show: a red circle for an error, a yellow triangle for a warning (in Windows high contrast, the same shapes in the system text colour). The message is in the icon's tooltip and its screen reader name ("Error: …"); when a node has several, the worst icon shows and every message is listed. Advice stays in the Advisories tab. Settings Dataverse ignores are listed with a **Remove** button.
  - **Tree badges** — Aggregate, Distinct, Retained and Hints on the query; Group by, date grouping and aggregate functions on attributes; Union and Quick find on filters.
  - **Safe mode changes** — Turning off aggregate, or switching a link-entity to a type that returns no attributes, lists what has to change and asks first.
- **Full FetchXML support** — Aggregate queries, grouping, distinct, top/count, paging, and advanced hints
- **Nested filters** — Create complex AND/OR filter groups with unlimited nesting
- **Link-entity relationships** — Browse and add 1:N, N:1, and N:N relationships with inner/outer joins. Each option shows the related entity, then "via {lookup} · {schema name}", and search matches any part; N:N relationships join through their intersect entity, as documented; intersect entities (such as `systemuserroles` or `teammembership`) can be joined to each side of their N:N relationship

### 📊 Results Grid
- **Virtualized DataGrid** — Handle large result sets with smooth scrolling (powered by react-window)
- **When a query doesn't run** — The Results tab says "The query didn't run" with Dataverse's message, **Try again** and **Copy details**. Its messages (a failed run, an export, paging) sit in the tab, under its command bar
- **Copy results** — Right-click a cell to copy its value, its raw value (GUID, number, ISO date or option value), the row, the selected rows or the column. **Ctrl+C** copies the selected rows, or the focused cell. The command bar's **Copy** menu copies the selected or all loaded rows, as shown or as raw values. Rows copy as tab-separated values with a header row, so they paste into Excel as cells. In copied rows, text that a spreadsheet would run as a formula (starting with `=`, `+`, `-` or `@`) gets a leading apostrophe, so it pastes as text; a single cell or a column is copied exactly. A toast at the bottom of the window says what was copied, as for every Copy in the tool.
- **Total record count** — With *Return total record count*, the info bar shows "Rows: 50 of 1,234 total", or "5,000+ total" when Dataverse caps the count. **Count all {entity} records** then gets the entity's unfiltered total (`RetrieveTotalRecordCount`, a snapshot that ignores the query's filters)
- **Row count on the Results tab** — After a run, the tab shows how many rows are loaded ("48,213", in your locale), and a screen reader hears "Results, 48,213 rows". It counts the loaded rows, so it grows as pages load; quick search in the grid doesn't change it
- **Paging and Retrieve All** — Scrolling to the end loads the next page; **Retrieve All** loads every page, up to 100,000 rows, with **Stop** to keep what's loaded so far. Throttled pages during Retrieve All wait about 4.5 minutes in all before giving up, and the status line shows the wait. Deletes of 4 records or more, workflows, Activate / Deactivate and Close on many records wait the same way; the Delete and Run workflow dialogs show the wait. Pages use the documented paging cookie and the query's own `count` and starting `page`. Queries Dataverse returns no cookie for (sorted by a link-entity attribute, or distinct) page by page number, with a note. Views follow `@odata.nextLink`. Every page, the first included, is retried after Dataverse's service protection limits and requested again with a smaller `count` when it's over the ToolBox's response size limit. A failed page shows how many rows loaded, with **Retry**
- **Rich cell rendering** — Power Apps-style display for lookups, option sets, dates, currency, and more
- **Column header menu** — Click a header for **Sort** (A to Z, smallest to largest or oldest to newest, by type), **Filter by…** and **Clear filter**. Shift+click a header still adds it to a multi-column sort. In a self-join (a link-entity without an alias that has the root entity's name, such as account to its parent account), **Sort** and **Filter by…** on the link-entity's columns are disabled and ask for an alias ("Give this link-entity an alias to sort by its columns"): with the root entity's name, `entityname` means the root entity, so Dataverse would sort the root instead, and rejects the condition.
- **Column filters** — **Filter by…** adds a `<condition>` to the query and runs it again, so the filter covers every record, not just the loaded ones. Operators and value pickers follow the attribute's metadata, as in the property panel. Column filters are kept in their own `<filter type="and">` inside the root filter, apart from the conditions you built. An `or` root filter is wrapped so the column filters narrow the results; it's unwrapped again when the last column filter goes. What you add to that filter in the tree goes beside it and stays when the column filters are cleared; changing it to "or" makes it an ordinary filter. Link-entity columns use `entityname`, which filters after the join. Active filters show as removable tags above the grid, and filtered columns show a filter icon
- **Density** — The **Density** menu in the results command bar switches the grid and the query tree between **Medium**, **Small** and **Extra small** (Fluent `DataGrid size` / `Tree size`). It's saved with your display settings
- **Quick search** — The search box above the grid filters the loaded rows as you type: any column, values as shown, with matches highlighted. The info bar shows how many loaded rows match. Rows it hides are deselected, and scrolling doesn't load more pages while searching
- **Multi-column sorting** — Shift+click headers for multi-column sort. Each click writes a valid `<order>`: by alias in aggregate queries, with `entityname` for link-entity columns, and not at all for attribute types Dataverse can't sort (multi-select option sets) or for a self-join's columns until its link-entity has an alias. The sort arrows read `entityname` as Dataverse does: the root entity's name means the root entity; otherwise a link-entity's alias, then a link-entity's name. An aggregate sort's alias is looked up on the link-entity with that alias or name, even the root entity's name. A link-entity aliased with the root entity's name is sorted from inside it
- **Edit / Add columns** — Remove, reorder and add columns from the root entity or related entities (N:1 and 1:N); the tree and FetchXML change to match. Removing a column removes its attribute (aliased or not, root or link-entity), any sort on its alias, and an outer link-entity left empty, with the sort on that column. A filter on a related entity's column, or a comparison to it, keeps its link-entity, so the rows stay filtered. At least one column must remain (a query without attributes returns every attribute). Add columns isn't available in aggregate queries
- **Link-entities without an alias** — Their columns show in the grid: Dataverse names them `{name}{N}.attribute`, and the grid uses the same names
- **Row selection** — Select single or multiple records for bulk operations. Record actions use the table's primary key, which Dataverse returns automatically for regular queries; for aggregate and distinct queries (which return no record IDs) record actions are unavailable, and each one says why when you point at it or tab to it
- **Resizable & reorderable columns** — Customize your view with drag-and-drop columns
- **Formatted values** — Display OData formatted values or raw values (configurable)
- **Works with every entity** — Queries run against the entity set name from Dataverse metadata, so entities with irregular names (for example `feedback`, `msdyn_conversationdata`) run correctly. The Power Platform ToolBox host's own name guess is wrong for about 4% of entities.

### 📝 FetchXML Editor
- **Monaco editor** — Full-featured XML editor with XML syntax highlighting and line numbers
- **Bi-directional editing** — Edit XML directly and parse back to the visual builder
- **Intellisense from the reference** — Element, attribute and value suggestions follow the FetchXML reference (every documented attribute, including `aggregatelimit`, `datasource`, `options`, `rowaggregate`, order `entityname` and the quick find overrides). Undocumented attributes are suggested only where Dataverse was verified to accept them, and say so. Value suggestions work for hyphenated attributes such as `link-type`
- **Power Automate–safe values** — Apostrophes stay literal in the generated FetchXML (attribute values use double quotes), so expressions such as `@{body('x')}` paste into Power Automate unchanged; `"`, `&`, `<` and `>` are escaped everywhere, including names, aliases and `from` / `to`
- **Editor mode actions run what you see** — In editor mode, **Run**, **Save** and **Send to tool** first load your FetchXML into the tree, so results, saved views and sent queries always match the editor. Run is available as soon as the editor has content, even before an entity is chosen. Save needs the entity's details to build the view: while they haven't loaded, it's disabled with the reason, and after loading new FetchXML into the tree it opens once they arrive, so a view is never saved without its columns. If the tree would change anything, a confirmation lists the changes first, and the editor then shows the cleaned FetchXML that ran. Invalid FetchXML is reported in the FetchXML tab, which opens to show it, and nothing runs. The editor shows each problem once: Validate, Parse to tree and these actions update the same message instead of adding another, and it stays until it's fixed or dismissed.
- **What you build is what runs** — The generated FetchXML contains exactly what is in the tree; nothing is injected, so what you copy, save as a view, or send to another tool matches what executes
- **Copy to clipboard** — One-click copy of generated FetchXML, available in both read-only and editor modes
- **Format** — In editor mode, **Format** (or **Shift+Alt+F**) re-indents the FetchXML: values, quotes, comments and attribute order stay as written. It's one step of the editor's own undo (**Ctrl+Z**). FetchXML that isn't well-formed stays as it is; **Format** says which line, **Shift+Alt+F** just leaves it.
- **Alias validation** — Invalid alias characters are sanitized in real time in the property editors; Parse to Tree corrects invalid aliases, lists each correction, and updates every reference to a corrected alias (condition and order `entityname`, `valueof`, aggregate order aliases) so the query keeps working. The root entity's name can't be typed as a link-entity's alias, as Dataverse reads it as the root entity; the field says so and the query keeps the alias it had
- **Accurate validation** — Everything in the FetchXML reference is supported, plus undocumented behaviour verified to work (e.g. `link-type="natural"`). Every rule is checked against a live Dataverse environment:
  - **errors** block execution — only for FetchXML Dataverse is known to reject. That goes for **Run**, `Ctrl+Enter` and column filters in the results, in the tree as in editor mode. From the tree, Results says what's wrong first, with a link to its row in the tree, and a link to **Advisories** when there's more;
  - **warnings** offer **Run anyway** — only where it can't be determined in the client (e.g. a link-entity without `from`/`to`, which is valid only for system many-to-many relationships);
  - **notes** never block (e.g. `xmlns:*` from other tools, which Dataverse ignores).
- **Query-level checks** — Validate and Run catch the mistakes Dataverse rejects, each verified on a live environment:
  - aggregate queries where an attribute has no Group by / aggregate or no alias;
  - an aggregate order using an alias from another entity;
  - `aggregatelimit` combined with an order;
  - duplicate aliases;
  - an invalid union hint;
  - misuse of `rowaggregate`;
  - `top` together with `count`, `page` or `returntotalrecordcount`, and `page` below 1;
  - comparing to another attribute (`valueof`) with an operator other than eq, ne, gt, ge, lt or le, or through a link-entity without an alias;
  - a link-entity inside a filter whose type isn't any / not any / all / not all;
  - attributes, all-attributes or orders in an exists, in, any, not any, all or not all link-entity;
  - a condition whose `entityname` is the root entity's name whenever a link-entity with the same name is joined (a self-join, with or without an alias): "Ambiguous reference" (0x80041108).

  Settings Dataverse accepts but ignores (such as `aggregatelimit` on a non-aggregate query, `aggregate` on a condition, which FetchXML can't use to filter on aggregate values, or `visible` on a link-entity) are shown as notes only.
- **Boolean spellings** — `"1"`/`"0"` and other spellings Dataverse accepts are read correctly (e.g. `usertimezone="1"`, `descending="1"`, `enableprefiltering="1"`), so Parse to Tree never flips or drops them.
- **Lossless Parse to Tree** — Every attribute in the FetchXML reference is kept, including `datasource`, `aggregatelimit`, `useraworderby`, query hints (`options`), `latematerialize`, `<order alias>`, `distinct` counts, `rowaggregate` and quick find flags. So are unknown, namespaced and legacy attributes (e.g. `xmlns:generator` from SQL 4 CDS, `version`/`mapping` from Advanced Find, `uiname`/`uitype` from saved views, on conditions and on each `<value>`). Values are kept exactly as written: every decimal digit, spaces in `<value>` text, and line breaks or tabs in attribute values. Every FetchXML example in the Microsoft Learn FetchXML articles round-trips without loss.
- **No silent changes** — If Parse to Tree must correct something Dataverse would reject (for example an invalid alias), a confirmation dialog lists every change first
- **LayoutXML preview** — See the column layout configuration

### 💡 Query Advisor (Advisories tab)
- **One list of everything worth knowing about the query** — The **Advisories** tab (between Results and Code) shows the total on the tab, colored by the worst finding (red with an error icon for will reject, yellow with a warning icon for might reject, blue for advice), and lists every finding: what Dataverse **will reject**, what it **might reject**, and **performance advice**, with filters for each. Each row has a title, an explanation, a **Microsoft Learn** link and its location; select the location to show that node in the tree. **Advice never blocks Run.** The tree, the properties panel and Validate keep showing their findings, and Validate's messages have **View all in Advisories**.
- **Documented anti-patterns and limits, before the query runs** — leading wildcards (including ends-with), returning all attributes, orders on link-entity attributes, distinct without an order, simple paging past 50,000 records, aggregate queries without a filter, legacy `no-lock`, and the hard limits (15 link-entities, 500 conditions, the URL length) — each citing [query anti-patterns](https://learn.microsoft.com/power-apps/developer/data-platform/query-antipatterns) or the FetchXML article it comes from.
- **Checks that use metadata** (loaded when the tab is first opened; skipped, never guessed, while it isn't loaded):
  - **Order on a choice attribute** (choice, status, status reason, Yes/No): Dataverse sorts by the label in the user's language, which is slower. Not reported with "Sort option sets by value" (`useraworderby`).
  - **Condition on a large text attribute**: multiline text, or text with a maximum length over 850 characters, which is too long to index — whatever the operator.
  - **Condition on a calculated or formula attribute**: calculated for every record, so the query is slow and may be throttled. Rollup attributes are stored and aren't reported.
  - **Paging without a unique order**: a paged query (`count` / `page`, or results that are paged through scrolling or Retrieve All) whose orders don't include the primary key, so records can repeat or go missing between pages ([order rows › ordering and paging](https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/order-rows#ordering-and-paging)). The quick fix **Add {primary key} as the last order** adds the order in the tree. When link-entities have orders, Dataverse applies them after the entity's orders, so the fix isn't offered and the advice explains why. With no order at all, Dataverse orders by the primary key itself, so there's nothing to report.
- **Check with Dataverse** — On demand only, the tab sends the FetchXML you're looking at (the editor's text in editor mode) to Dataverse's [ValidateFetchXmlExpression](https://learn.microsoft.com/power-apps/developer/data-platform/webapi/reference/validatefetchxmlexpression). Findings Dataverse also reports get **Dataverse agrees**; anything only Dataverse reports gets a **From Dataverse** row quoting its message. The result stays until the next check. Once the query changes, its findings are hidden and not counted until you check again, since they could describe a query Dataverse never saw; the status line still says when it was checked. It reads only; nothing is saved. It needs a connection. Values with an apostrophe, `&`, `#`, `%` or `+` are sent intact.

### 📥 Load & Save Views
- **Load system/personal views** — Browse and load existing Dataverse views of every query type. Personal views shared with you show "Shared by {owner}", and system views show their type or "Default view"
- **Optimized view execution** — An unmodified loaded view runs by its ID (SavedQuery/UserQuery). Quick find views run as FetchXML with the test value you enter for `{0}`; the query keeps `{0}`
- **Save to Dataverse** — Save your queries as new personal or system views, or update existing ones. **Save** in the app bar follows model-driven apps:
  - For a personal view you can write, **Save** saves your changes to it, even after you've edited the query; **Save as new view…** is in its menu.
  - For a system view, **Save** saves a new view; if you can write system views and the view is customizable, the menu has **Save changes to system view "{view}"…**, which confirms first and publishes.
  - For a personal view shared with you read-only, or without the privilege, **Save** saves a new view.
  - While FetchXML Studio is still checking your privileges, Save offers a new view only; if a check fails, the overwrite is still offered, with a note that Dataverse decides when you save.
  - Before overwriting a shared personal view, your write access is checked; without it you get **Save a copy…**.
  - Overwriting a managed system view warns first.
  - Public system views can be **set as the default view**; the option names the default it replaces, also when you save a new view from the default view itself. The entity's previous default view is cleared, since Dataverse keeps the old default otherwise (saving a view that's already the default clears any other default too); if one can't be cleared, a warning names it. After saving, a toast names the view, and says when a system view isn't published yet.
  - The description is pre-filled.
- **Solution-aware** — Add views to solutions during save

### 📤 Export & Data Operations
- **Local Excel export** — Native `.xlsx` generation via ExcelJS with proper data types (numbers, dates, currencies, booleans). Money keeps each record's currency symbol and decimals; date-times are in your Dataverse time zone, as in the grid (raw values in UTC, labelled "(UTC)"), Date Only columns are dates, and Time Zone Independent columns keep their stored time
- **Dataverse Excel export** — Server-side export via the `ExportToExcel` action (requires a saved view)
- **When an export fails** — The Results tab says why, with **Try again** for the same export when trying again can help. The message stays until you dismiss it or export again
- **Native save dialog** — When running inside PPTB, both export paths use `fileSystem.saveFile` for a native OS save-file dialog; falls back to browser blob download in standalone/dev mode
- **Formatted value options** — Export formatted values, raw values, or both side-by-side columns
- **Record deletion** — Delete selected records with confirmation dialog
- **Bulk delete jobs** — Submit async `BulkDelete` jobs to Dataverse with job-tracking URL; any number of selected records (the query for selected records is built in the tool, with no URL length limit)
- **Delete all deletes what you see** — with no selection, Delete all and Bulk delete (job) submit the query that produced the results on screen (a quick find view's test value included); after editing the query in the left pane, run it again first (**Delete all** says why when you point at it). Adding, removing or sorting columns in the grid doesn't count as a change. When the query found no records, Delete all is off.
- **Batch delete** — Parallel per-record delete for small sets (up to 100 records) with progress and ETA
- **Run workflows** — Execute on-demand workflows on selected records with batch execution and progress tracking
- **Close records** — For opportunity, case, quote, order and invoice, a **Close** menu replaces Deactivate:
  - Opportunity: Close as won / lost. Case: Resolve case, Cancel case. Quote: Win quote, Close quote. Order: Fulfill order, Cancel order. Invoice: Mark as paid, Cancel invoice.
  - Each dialog offers the target state's status reasons from metadata. Close quote preselects Lost instead of the default Revised; naming a competitor on a lost opportunity suggests Out-Sold.
  - It asks for the close activity's fields: actual revenue, close date, competitor, resolution, billable time and description, as each message takes them. The same values go to every selected record, in batches with progress and per-record errors. Activate reopens closed opportunities, cases, orders and invoices.

### 📋 Bulk Attribute Selection
- **Select Attributes dialog** — Multi-select attributes from a sortable, resizable grid (display name, logical name, type). Long names end with an ellipsis and show in full on hover. Search by display or logical name, filter by type, show selected only, and see how many are selected. Opens from the entity and link-entity Add menus
- **Smart updates** — Adds new selections and removes deselected attributes while preserving existing order and properties
- **Search & filter** — Real-time filtering across logical name, display name, and data type columns

### 🔀 Code Generation
- **Code tab** — Ready-to-use code from the current query in seven languages, on a row of language tabs in this order: C# QueryExpression, C# FetchExpression, Web API, Xrm.WebApi, Power Automate, pac CLI, SQL (TDS). Languages that don't fit move into **More**, and **Copy** stays at the end of the row (**Copy all** on Power Automate). It opens on C# QueryExpression, or on C# FetchExpression when you aren't connected; the language you pick stays while you switch tabs, until the tool restarts. When Dataverse can't convert the query, the tab says so with **Try again** and **Copy details**
- **C# QueryExpression** — Full SDK object graph (`QueryExpression`, `ColumnSet`, `FilterExpression`, `ConditionExpression`, `LinkEntity`, `OrderExpression`) via the Dataverse `FetchXmlToQueryExpression` API; supports aggregate queries with `XrmAggregateType` and `XrmDateTimeGrouping`, any/all filters on related rows, paging, query hints and retained data. Values keep the type Dataverse reports (`"00123"` stays a string, decimals get `m`). Converted only while the tab is selected, after typing pauses
- **C# FetchExpression** — Simple `new FetchExpression(@"...")` wrapper using a verbatim string literal
- **Xrm.WebApi** — `Xrm.WebApi.retrieveMultipleRecords` call for model-driven apps and PCF components
- **pac CLI** — `pac env fetch --xml '...'` for the Power Platform CLI, as a bash / zsh line and a PowerShell line. The XML is single-quoted, so the shell never expands values such as `$100` or `$(...)`
- **Power Automate** — Field-by-field form mirroring the Dataverse "List rows" connector UI: each field labelled as the connector labels it, with its hint and its own Copy; table name resolved from `EntityDefinitions` metadata (not a heuristic); Row count is taken only from `top` (`count` is a page size)
- **Web API** — Full OData URL with request headers (including `Prefer: odata.include-annotations="*"` for formatted values and paging cookies), the documented paging-cookie steps, a cURL snippet and a PowerShell `Invoke-RestMethod` example; entity set name resolved from metadata
- **SQL (TDS)** — Dataverse-generated T-SQL via `FetchXMLToSQL`. A note says it's a preview, since the API isn't documented, with a link to [Use SQL to query data](https://learn.microsoft.com/power-apps/developer/data-platform/dataverse-sql-query); also converted only while selected

### 🎨 User Experience
- **Errors stay contained** — If one panel fails to render, only that panel shows an error, with **Try again** and **Copy details**; the rest of the tool keeps working. If the whole tool fails, **Restart with this query** brings it back with your query, or copy the FetchXML first
- **Dark/Light themes** — Every surface (tree, properties, editors, results grid, panels and dialogs) uses the Fluent UI v9 light or dark theme and follows the Power Platform ToolBox theme live: changing it in ToolBox settings, including **System**, and changing the OS theme while ToolBox is on System, update the tool without a reload
- **Lazy metadata loading** — Loads only what's needed, when it's needed
- **Intelligent caching** — In-memory cache prevents duplicate API calls per session
- **Resizable panes** — Drag the line between the query builder and the output, or between the query tree and the properties, to resize them. Each is a splitter you can also tab to: the arrow keys move it (Shift for bigger steps), Home and End go to its limits, and Enter or a double-click puts it back. The sizes you settle on are remembered between sessions; the builder starts 380 px wide (300 px in a window under 1000 px) with a 240 px tree, and a remembered width that doesn't fit a smaller window is narrowed to fit without being forgotten
- **Collapse the builder pane** — **Collapse the builder pane** (beside the scope chip) gives the output the whole width and leaves a thin rail on the left. The rail's **Query tree** and **Properties** buttons open that part over the output, without docking it: Escape, a click on the output or the same button again closes it, and **Pin the builder pane open** docks the pane again, as **Expand the builder pane** on the rail does. Focus follows: Collapse moves it to Expand, a part opened from the rail takes it (the selected tree item, or the first property), and closing it returns it to the rail button. The pane always starts docked
- **Properties in a drawer on a narrow window** — When the window is under 1000 px wide, or the builder pane under 320 px, the properties move out of the pane so the tree keeps its room. A bar under the tree names the selected node ("Condition · revenue") with **Edit properties**, which opens the properties in a drawer over the output, under its tabs. **Close** (or Escape) returns you to **Edit properties**
- **Bars that fit any width** — The app bar, the right pane's tabs and the bars in the tabs never wrap or get cut off. When the window or pane is narrow, tabs that don't fit move into **More**, and commands into **More commands** (…), in the same order. The open tab, **Run** and **Settings** always stay. So do the FetchXML editor's toolbar (Copy, Validate and Parse to tree stay longest; the **Editor mode** switch always stays), LayoutXML's Copy, the **Code** tab's language tabs (no longer wrapping onto a second line; **Copy** always stays), the **Advisories** toolbar (**Check with Dataverse** always stays, the filters are one group of choices, and the one you chose stays on the bar longest) and the **Edit columns** and **Add columns** drawers. The results command bar works the same way: Open, Delete, Copy link and the rest stay as long as there's room, in that order of importance, and **Stop** (while Retrieve all records runs) always stays. A command that can't be used right now stays where it is and says why when you point at it or tab to it (for example "Choose an entity first" or "Select only one row to open it"). A command you don't have the privilege for isn't shown, as in model-driven apps
- **Everything that can't be used says why** — Outside the bars too, a button or menu item that can't be used right now stays where it is, can be tabbed to, and says why in its tooltip: the tree menu's items (**Delete** on the root entity, attributes and sorts on a link-entity whose type returns none), **Copy FetchXML** with no query, **Copy › Selected rows** with none selected, the confirm buttons of the record dialogs ("Type account to confirm", "Enter a job name", "Choose a workflow"), **Save** in Save view ("Enter a name"), the Advisories fix, and the column drawers' **Add**, **Apply** and **Move up** / **Move down**. A field that can't be used says why: the entity picker's list ("Loading…", "Choose a scope to list entities", "No entities found", "Not connected"), **Group by** and **Aggregate**, **Match literally** with a custom pattern, the time without a date, and the scope choices your privileges don't allow. While a query runs, the results commands that change records, and Export, wait for it ("Wait for the query to finish"). In the record dialogs focus starts on **Cancel**, stays on the dialog's button while the job runs, and moves to **Close** when it ends; Save view keeps focus on **Save** ("Saving…") while it saves
- **Headings and names for screen readers** — The panes, drawers and popovers have headings you can jump between: **Properties** is a heading, and each editor's sections (Run options, Query, Attribute…) are headings under it; so are the **Settings** sections and the titles of the scope popover and the column filter, which also name them. The **Settings** switch and dropdown are named by their labels. The FetchXML, LayoutXML and Code editors have names ("FetchXML editor", "LayoutXML, read-only", "Code: C# QueryExpression, read-only"). The scope chip is an outline button, so **Run** is the one primary button on the screen. Closing Settings, Edit columns, the scope chip, Open view or a record dialog puts focus back on the button that opened it
- **The same words as Dataverse and Microsoft** — Every label, menu item, tooltip, title and message is in sentence case and uses the "…" character, and the nouns are **Entity** and **Attribute**, as in the other Power Platform ToolBox tools by the same author. Condition operators use the model-driven app filter editor's words (**Does not equal**, **Contains data**, **Is greater than**, **On or before**, **Last x days**, **Equals current user**), so they read the same as in your apps. Progress reads the same everywhere: "Loading workflows…", "Deleting records…", then `Batch 2 of 5` and `6 of 12 (6 succeeded, 0 failed)`. Results commands say **Copy link**, and **Export to Excel** offers **Excel from Dataverse (every record)** and **Excel in the browser**. The **Code** tab's Power Automate fields use the List rows action's names (**Select columns**, **Filter rows**, **Sort by**, **Row count**, **Fetch Xml Query**)
- **Screen readers** — The tool says what happens without moving focus: "Running the query…", then "50 rows loaded, more available. Ran in 160 ms." (or "3 rows, all loaded."); while **Retrieve all records** runs, how many rows are loaded, at most every ten seconds as pages arrive, then "5,000 rows, all loaded." (after **Stop** or at the row limit, its message says so instead); "Undone: Delete filter" after **Undo**. Messages read themselves when they appear or change, errors and warnings straight away and information when you pause; **Stop**'s message waits for a pause too, since you asked for it. A message reads its title as a sentence ("The query didn't run. …"). Messages on the **Results**, **Advisories** and **Code** tabs are read once, not again each time you come back to the tab; the ones in **Properties** don't read themselves, so selecting nodes stays quiet. A key that can't act says why, as its button would (`Ctrl+Enter` without a quick find value: "Enter a quick find value first"; `Ctrl+S` without a query: "Choose an entity first"). The announcements work while a dialog is open too
- **Copy FetchXML** — the FetchXML tab's **Copy** puts the query on the clipboard
- **Display settings** — Choose display names or logical names for the column headers (**Logical names in column headers**) and for the query tree (**Tree labels**); choose formatted, raw, or both value modes in the grid and exports
- **Entity source** — In the scope chip: *Publisher → solution* (full filter), *Solution only*, or *All entities* (no filter). Options your privileges don't allow are off. Persisted across sessions. With a solution scope, the picker lists the solutions' entities as soon as both the solutions and the entity list have loaded, even right after FXS opens.
- **Advanced Find only** (in the scope chip) — When on (default), entities, attributes and relationships are limited to the ones Advanced Find shows (`IsValidForAdvancedFind`), in every entity scope. Turn it off to build queries Advanced Find can't: system and customization entities (saved views, forms, plug-in steps, solution components), intersect entities (team membership, user roles), and hidden attributes and relationships. Attributes that can't be read (`IsValidForRead = false`) are never listed. Hidden label attributes (such as `statuscodename`) can be filtered and sorted. Toggling is instant: metadata is fetched once and filtered locally. Attributes already in a query keep their operators and value inputs either way.

### ⌨️ Keyboard shortcuts

Press **Ctrl+/**, or open **More** (…) › **Keyboard shortcuts**, for this list in the tool. The keys wait while a modal dialog or a menu is open, so they never act behind it; they work beside the Properties drawer. `Ctrl+Enter` on a button or menu item presses that control instead, and in the editor's Find box it stays Find's. `Ctrl+F6` goes back to where you were in each area, or else to its first stop (Run, the selected tree node, the selected output tab); the Properties drawer counts as the builder, and leaving a peek closes it. `Delete` on a tree row deletes it at once, with **Undo** in a toast, and focus moves to the next row at the same level, else its parent. `Shift+F10` or the menu key opens a tree row's or results cell's menu. Closing any dialog or drawer puts focus back on what opened it. On a Mac, `Ctrl` is `⌘`, `Alt` is `Option`, and `Delete` is `Fn+Delete` (the key labelled delete sends Backspace, which doesn't delete a node).

| Action | Keys | Where |
| --- | --- | --- |
| Run query | `Ctrl+Enter` | Everywhere, including text fields and the editor |
| Save view | `Ctrl+S` | Everywhere, including text fields and the editor |
| Keyboard shortcuts | `Ctrl+/` | Outside text fields and the editor |
| Undo | `Ctrl+Z` | Outside text fields and the editor, which keep their own undo |
| Redo | `Ctrl+Y` or `Ctrl+Shift+Z` | Outside text fields and the editor |
| Go to the next area | `Ctrl+F6` | Everywhere, including text fields and the editor. Order: app bar, builder, output |
| Go to the previous area | `Ctrl+Shift+F6` | Everywhere, including text fields and the editor |
| Go to the newest notification | `F2` | Everywhere, including text fields and the editor (FetchXML has no rename, so the editor's `F2` is free) |
| Remove the node | `Delete` | Handled where focus is: a focused tree row |
| Open the row or cell menu | `Shift+F10` or `Menu` | Handled where focus is: tree row, results cell |
| Close the top-most popup or drawer | `Escape` | Handled where focus is. It does not stop Retrieve all |
| Format FetchXML | `Shift+Alt+F` | Handled where focus is: the FetchXML editor |
| Move the node up | `Alt+Up` | Handled where focus is: a focused tree row, among the nodes of its kind |
| Move the node down | `Alt+Down` | Handled where focus is: a focused tree row, among the nodes of its kind |
| Pick up the node, to move it with the arrow keys | `Space` | Handled where focus is: a focused tree row. `Enter` drops it, `Escape` cancels |
| Duplicate the node | `Ctrl+D` | Handled where focus is: a focused tree row, where its menu has Duplicate |
| Copy | `Ctrl+C` | Handled where focus is: the results grid, or a focused tree row (its FetchXML). Selected text is copied as text |

Power Platform ToolBox owns some keys (reload, zoom, settings, tool feedback and the Edit menu's cut, copy, paste and select all), so the tool doesn't use them. Its Edit menu also lists Undo and Redo: choosing them from the menu doesn't undo the query, so use the tool's **Undo** and **Redo**, or `Ctrl+Z` / `Ctrl+Y` outside a text field.

### 🔗 Tool-to-Tool (T2T) Integration
- **Send to Tool button** — Launch another PPTB tool directly from FetchXML Studio, pre-loading it with the current FetchXML query and active Dataverse connection (one-way handoff).
- **Automatic tool discovery** — Targets are discovered via the PPTB capability registry — installed tools that declare the `fetchxml` capability. The Send to Tool control always renders as a dropdown listing the discovered tools (even a single match). No configuration needed.
- **Active connection forwarding** — The active Dataverse connection is forwarded automatically so the target tool opens against the same environment.
- **Inbound prefill** — FetchXML Studio also accepts incoming T2T invocations from other tools (see [Callee Contract](#-callee-contract-pptbconfigjson) below).

### 🔒 Privilege-Aware
- **Export privilege check** — Only shows Dataverse export option if user has access
- **Delete privilege check** — Validates entity-specific delete permissions before enabling delete actions, using the privilege name from the entity's metadata (e.g. `prvDeleteQuery` for saved views)
- **Bulk delete privilege check** — Validates `prvBulkDelete` before surfacing bulk delete
- **Status and close privilege check** — Activate, Deactivate and Close need Write on the entity (named from its metadata); close messages also need Create on activities (`prvCreateActivity`) for the close activity they create
- **Workflow privilege check** — Validates `prvReadWorkflow` + `prvWorkflowExecution` before showing workflow picker
- **View save privilege check** — Validates `prvWriteQuery` / `prvWriteCustomization` / `prvPublishCustomization` / `prvWriteUserQuery` before save operations

## ✏️ What this tool changes

FetchXML Studio only reads from Dataverse until you start one of the operations below. Each one asks for confirmation first, and the confirmation names the target: the environment (connection name, URL and type, with Production highlighted), the entity, and how many records (or which view). For the record operations, on a Production connection, for more than 100 records, or when the total isn't known (Bulk Delete with no rows selected), you type the entity logical name before the button enables. Each confirmation that changes or removes existing records or views also says how to undo it, or that it can't be undone: deleting, running a workflow and overwriting a view can't be undone from the tool (an overwritten managed view comes back when you remove its unmanaged layer); Activate and Deactivate undo each other, where the entity's status reason transitions allow it; Activate reopens closed opportunities, cases, orders and invoices (their close activities stay), while won or closed quotes can't be reactivated from the tool. They all run as the connected user, or as the user PPTB is impersonating, so Dataverse applies that user's security roles.

| Operation | When | What it does in Dataverse |
|---|---|---|
| **Delete records** | Results → **Delete** with 1–100 rows selected | Deletes the selected records. 1–3 records are deleted one request each; 4–100 are deleted in a batch, with progress. Needs the entity's Delete privilege. |
| **Bulk Delete** | Results → **Delete** with more than 100 rows selected, or with **no rows selected**, or **Bulk Delete** | Submits an asynchronous Bulk Delete job (`BulkDelete`). It runs on the server, and you can track it under Settings → Data Management → Bulk Record Deletion. Its name defaults to the entity and the time you open the dialog. With no rows selected, the job deletes **every record the query on screen matches**, not just the rows loaded in the grid; it's unavailable until the query has run, and again after you edit the query in the left pane until you run it again. Needs the Bulk Delete privilege (`prvBulkDelete`). Without it, **Delete** is unavailable for more than 100 selected rows, and says why; select 100 or fewer instead. |
| **Activate / Deactivate** | Results → **Activate** or **Deactivate** with rows selected | Sets each selected record's status and status reason with an update (`PATCH {EntitySetName}(id)` with `statecode` and `statuscode`), in batches with progress. The options come from the entity's metadata: entities with two states and one status reason each (such as account and contact) go to the state's default status reason; others let you pick the status reason, grouped by state, limited to the allowed transitions when the entity enforces status reason transitions. For opportunity, case, quote, order and invoice, **Close** takes Deactivate's place (below); Activate reopens a closed opportunity, case, order or invoice the same way, and is off for quotes and contracts. Off for entities with no Status attribute. Needs the entity's Write privilege: without it, Activate, Deactivate and Close aren't shown. |
| **Close as won / Close as lost** (opportunity) | Results → **Close** with opportunities selected | Runs `WinOpportunity` or `LoseOpportunity` once per selected record, in batches with progress. Each one creates an Opportunity Close activity (`opportunityclose`) for that opportunity, with the status reason, close date, and the optional actual revenue (left empty, each opportunity keeps its own), competitor (lost) and description you enter. Needs Write on opportunity and Create on activities; without Create on activities, Close as won and Close as lost aren't offered. |
| **Resolve case** | Results → **Close** with cases selected | Runs `CloseIncident` once per selected case, in batches with progress. Each one creates a Case Resolution activity (`incidentresolution`) for that case, with the resolution, resolution type, billable time and remarks you enter. Needs Write on case and Create on activities; without Create on activities, Resolve case isn't offered. |
| **Cancel case** | Results → **Close** → **Cancel case** | Sets the case to Cancelled with an update (`PATCH` of `statecode` and `statuscode`), like Deactivate. No activity is created. Merged isn't offered. Needs Write on case. |
| **Win quote / Close quote** | Results → **Close** with quotes selected | Runs `WinQuote` or `CloseQuote` (status reason Lost, Canceled or Revised) once per selected quote, in batches with progress. Each one creates a Quote Close activity (`quoteclose`) for that quote, with the close date and description. Only active quotes can be won or closed. Winning doesn't create an order. Needs Write on quote and Create on activities. |
| **Fulfill order / Cancel order** | Results → **Close** with orders selected | Runs `FulfillSalesOrder` (bound to the `salesorders` collection) or `CancelSalesOrder` once per selected order, in batches with progress. Each one creates an Order Close activity (`orderclose`) for that order, with the status reason, close date and description. Needs Write on order and Create on activities. |
| **Mark as paid / Cancel invoice** | Results → **Close** with invoices selected | Sets the invoice to Paid (Complete or Partial) or Canceled with an update (`PATCH` of `statecode` and `statuscode`), like Deactivate. Invoices have no close message, and no activity is created. Needs Write on invoice. |
| **Run workflow** | Results → **Run workflow** on selected rows | Starts the chosen on-demand workflow (`ExecuteWorkflow`) once per selected record, with progress. The menu lists the on-demand workflows of the results' entity, loaded again for each run. Background workflows go in batches; if a batch stops early, records whose workflow already started (a new system job) aren't sent again, and if that can't be read, none of that batch is sent again and each says to check its system jobs. Real-time workflows leave no system job to check, so they're sent one request per record. What the workflow does is up to the workflow. |
| **Save view (personal)** | **Save as…** / **Save**, Personal view | Creates or updates a `userquery` record (your personal view). |
| **Save view (system)** | **Save as…** / **Save**, System view | Checks the query with `ValidateSavedQuery`, then creates or updates a `savedquery` record, adds a new view to the unmanaged solution you choose (`AddSolutionComponent`, optional) and publishes it (`PublishXml`). If adding to the solution or publishing fails, the view is already saved: the dialog says which step failed and retries only that step, so saving again never creates a second view. The dialog can't be closed while it saves. Overwriting a view that isn't customizable is blocked. |

Nothing else writes to Dataverse:
- **Excel from Dataverse (every record)** asks Dataverse to build an Excel file (`ExportToExcel`) and changes no data.
- **Excel in the browser** writes an `.xlsx` file to the location you choose.
- **Display settings** (logical names, value format, entity source, Advanced Find only) and the **publisher and solution** you last picked for each environment are stored by Power Platform ToolBox on your machine, not in Dataverse.

## 🖼️ Interface Overview

- **Left:** the **Query builder**: the scope chip, the query tree, whose root is the entity picker (right-click a node, or use its **More actions** (…) button, to add attributes, filters, conditions, orders and link-entities, or to delete it; the tree toolbar above it has **Add**, **Delete**, **Undo**, **Redo** and **More**) and the properties of the selected node (in a drawer when the window is narrow). Drag or tab to the lines between them to resize, or collapse the pane to a rail to give the output the whole width.
- **Top:** the app bar, across both panes. On the left, the view's name (**New query** when it isn't a view), with **Unsaved changes** when the query, its columns or their widths differ from the view as it was loaded or last saved, as in a model-driven app. Then the query's commands: **Run** (or **Ctrl+Enter**) runs the query, then **New**, **Save**, **Send to tool**, **Return FetchXML** (when another tool opened FetchXML Studio), **More** (…) with **Copy FetchXML** and **Keyboard shortcuts**, and **Settings**. **Save** (or **Ctrl+S**) saves the view. When the window is narrow, commands that don't fit move into **More**; **Run** and **Settings** always stay. **New** starts over (an empty tree, out of editor mode, no quick find value); with unsaved changes it asks first: **Save and start new**, **Discard changes** or **Cancel** (Save and start new starts over only after that save, as Open view's Save and open opens the view only after its own; if it doesn't happen, a later Save doesn't start over or open it).
- **Right:** tabs for the FetchXML, the LayoutXML, the **Results** grid, **Advisories** and generated **Code**.
- The tool follows the ToolBox's light or dark theme.

![The FetchXML tab with the query in the editor, in the dark theme](https://raw.githubusercontent.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/refs/heads/main/assets/screenshots/fetchxml-dark.png)

![The Advisories tab listing suggestions for the query](https://raw.githubusercontent.com/mohsinonxrm/pptb-mxrm-fetchxml-studio/refs/heads/main/assets/screenshots/advisories-light.png)

## 🚀 Getting Started

### Prerequisites
- [Power Platform ToolBox](https://github.com/PowerPlatformToolBox/desktop-app) desktop application, **version 1.2.8 or later**. FetchXML Studio 1.7 and later target PPTB 1.2.8 (`minAPI` 1.2.8); 1.5 and 1.6 target 1.2.7; 1.4.x, which is no longer supported, works with 1.2.2 or later
- Connection to a Dataverse environment

### Installation
FetchXML Studio is available as a tool in Power Platform ToolBox. In Power Platform ToolBox, open **Tools Marketplace**, search for *FetchXML Studio* and install it. The package is published on npm as `@mohsinonxrm/pptb-fetchxml-studio` ([npm](https://www.npmjs.com/package/@mohsinonxrm/pptb-fetchxml-studio)).

### Quick start
1. In Power Platform ToolBox, open **Installed Tools** and select **FetchXML Studio**. Choose a Dataverse connection when it asks.
2. In **Entity**, pick the table to query, for example *Account*. The query tree shows a **Fetch query** node with that entity under it.
3. Add columns: right-click the entity node (or use its **More actions** (…) button) and choose **All attributes** or **Select attributes…**. Add an **Order by** the same way. To filter, add a **Filter**: it comes with a condition, ready for its attribute, operator and value in the properties panel below the tree. For more conditions, choose **Condition** from the filter's own menu.
4. Select **Run** in the app bar, or press **Ctrl+Enter**. The rows appear on the **Results** tab; scroll to load more. To load every page, select the **Fetch query** node, turn on **Retrieve all records** and select **Run** again.
5. Optional: open a saved view with **Open view** in the app bar, edit the FetchXML on the **FetchXML** tab (turn on **Editor mode**, then **Parse to tree**), or copy generated code from the **Code** tab.

Nothing is written to Dataverse until you choose one of the operations under **What this tool changes**, and each one asks first.

## 🛠️ Development

See [CONTRIBUTING.md](CONTRIBUTING.md) for prerequisites, the PR workflow and what a PR needs before it can merge.

### Setup

```bash
# Clone the repository
git clone https://github.com/mohsinonxrm/pptb-mxrm-fetchxml-studio.git
cd pptb-mxrm-fetchxml-studio

# Install the exact dependency versions from package-lock.json
npm ci

# Start development server
npm run dev

# Run the real UI in a browser against a live Dataverse org (needs `az login`; see dev/README.md)
npm run dev:harness
```

### Building

```bash
# Production build
npm run build

# Preview production build
npm run preview

# Validate package manifest against PPTB registry rules
npm run validate
```

**Releases.** CI (`.github/workflows/ci.yml`) runs a runtime `npm audit` (no high or critical findings), typecheck, lint, tests, PPTB validation, the build and a package-contents check on every pull request. CI and the release build also check that the version, `package-lock.json`, the CHANGELOG section, the README badge and the bundled icon agree. Dependabot proposes grouped weekly updates into `dev`, holding back versions until they've been published for 14 days. The release workflow runs the same checks in a job without publishing rights, then publishes the package it built from a separate job that installs no project dependencies; Node, npm and the actions are pinned. `main` holds the current stable release. A minor release stabilizes on a `release/X.Y` branch, so `dev` is never frozen. A `vX.Y.Z-beta.N` tag there publishes to npm `beta` as a GitHub pre-release, and after a smoke test and a 7-day soak, the `vX.Y.Z` tag on `main` publishes to npm `latest`, both with provenance. Fixes go to the oldest supported branch and merge forward. The previous minor gets critical fixes for 30 days ([SECURITY.md](SECURITY.md)); see [RELEASING.md](RELEASING.md).

**Asset paths.** The build uses relative asset URLs (`base: "./"` in `vite.config.ts`), so the tool loads both in PPTB Desktop, which serves it at the root of its own origin, and in the PPTB VS Code extension, which serves `dist/` from a sub-path. exceljs, used only by the local Excel export, is loaded on first use.

**README badges.** The badges above are SVG files in `assets/badges/`, generated from `package.json` by `npm run badges`. Power Platform ToolBox shows this README in its own window, which only loads images from GitHub, so they're linked from `raw.githubusercontent.com` rather than `img.shields.io`. Each version links the badges at its own release tag, so its npm and ToolBox pages show its own version ([RELEASING.md](RELEASING.md#readme-images)).

**Tool icon.** `package.json` points `icon` at `icons/icon.svg` under `dist/`, where Power Platform ToolBox looks for it. The build bundles `icons/icon-insider.svg` (a two-tone gold corner) for prerelease versions such as `1.4.2-beta.7`, and `icons/icon.svg` for releases.

**Dependencies.** `package-lock.json` is committed and pins every dependency with an integrity hash. Use `npm ci` for a clean install. After changing dependencies, run `npm install` and commit the updated lockfile.

### Testing

```bash
# Unit tests (Vitest + jsdom): parser, serializer, rules, round-trip over the Microsoft Learn examples
npm test

# Watch mode
npm run test:watch

# Type check and lint
npm run typecheck
npm run lint

# Formatting (Prettier)
npm run format:check
```

- **Component tests** (`*.test.ts` next to a component) render it in a `FluentProvider` with React's `act` and a stubbed ToolBox host, using the helpers in `src/shared/testing/ui.ts` (`render`, `click`, `typeInto`, `installHost`, `scopeField`, …). There's no Testing Library: React and the DOM only. Fluent dialogs and menus render in portals, so the helpers search `document`. jsdom has no layout, so `stubOverflowWidths` gives Fluent's Overflow widths and fires its ResizeObserver to test what overflows.
- **Golden code snippets:** `codeGenerators.golden.test.ts` runs every Microsoft Learn example through C# FetchExpression, JavaScript, pac CLI, Web API and the Power Automate spec, and compares the output with its snapshot. After an intended change, run `npx vitest run -u src/features/fetchxml/engine/codeGenerators.golden.test.ts` and review the snapshot diff in the PR.
- **App flow tests:** `src/app/appFlows.test.ts` renders the whole tool against an in-memory Dataverse (`src/shared/testing/fakeDataverse.ts`) through `renderApp` (`src/shared/testing/app.ts`). Each test reads the screen, the Dataverse calls and the host notifications: running a launched query, paging and Retrieve all, Stop, a rejected query, a view opened from another tool (and a missing one), a saved view paged through `@odata.nextLink`, and deleting a selected row. The fake answers as the Web API does: FetchXML pages carry the double-encoded paging cookie and must send it back, and saved views page with an absolute `@odata.nextLink`. `app.expectClean()` fails a flow that left an unknown request, a wrong paging cookie or an unreleased close hold. Test files that render the app also mock `@monaco-editor/react`.

### Debug Logging

Enable debug logging in the browser console:

```javascript
// Enable specific category
enableDebug("metadataAPI");       // API calls and responses
enableDebug("treeExpansion");     // Tree node operations
enableDebug("relationshipPicker"); // Relationship loading
enableDebug("linkEntityEditor");  // Link-entity configuration
enableDebug("propertiesPanel");   // Property editor routing

// Enable all
enableAllDebug();

// Disable
disableDebug("metadataAPI");
disableAllDebug();
```

## 📦 Tech Stack

| Technology | Version | Purpose |
|------------|---------|--------|
| **React** | 18.3 | UI framework |
| **TypeScript** | 5.9 | Type-safe development |
| **Vite** | 7 | Build tooling and HMR |
| **Fluent UI v9** | 9.74 | Microsoft design system (Tree, DataGrid, Tabs, Drawer, etc.) |
| **Monaco Editor** | 0.54 | VS Code XML editor for FetchXML authoring |
| **react-window** | 2 | Virtualized list rendering for large datasets |
| **ExcelJS** | 4.4 | Native `.xlsx` generation with typed cells |
| **@pptb/types** | 1.2.8 | Power Platform ToolBox host API types (`window.dataverseAPI`, `window.toolboxAPI`) |
| **Vitest** | 5 | Unit tests (jsdom) |

## 📁 Project Structure

```
src/
├── app/
│   ├── AppShell.tsx              # Main layout with resizable split panes
│   └── hooks/                    # AppShell's state and effects, one hook each (#301)
├── features/fetchxml/
│   ├── api/
│   │   ├── pptbClient.ts         # window.dataverseAPI wrapper (all Dataverse ops)
│   │   ├── dataverseMetadata.ts  # Lazy metadata loading with cache + dedup
│   │   ├── excelExport.ts        # Local ExcelJS export with native types
│   │   ├── formattedValues.ts    # OData @FormattedValue annotation helpers
│   │   └── invocation.ts         # T2T caller API (isT2TSupported, sendFetchXmlToTool)
│   ├── model/
│   │   ├── nodes.ts              # FetchXML node TypeScript definitions
│   │   ├── fetchxml.ts           # FetchXML XML generation
│   │   ├── fetchxmlParser.ts     # FetchXML XML → node tree parser (severity-classified findings)
│   │   ├── fetchxmlRules.ts      # Query-level rules shared by the parser and editors
│   │   ├── attributeCapabilities.ts # What each attribute type supports (sort, group by, aggregates, valueof)
│   │   ├── aggregateToggle.ts    # What turning off an aggregate query changes
│   │   ├── fetchxmlIntellisense.ts # Intellisense / autocomplete helpers
│   │   ├── layoutxml.ts          # LayoutXML generation
│   │   ├── operators.ts          # Operator definitions by attribute type
│   │   ├── displaySettings.ts    # Display settings types and defaults
│   │   ├── treeUtils.ts          # Tree traversal utilities
│   │   └── __fixtures__/         # FetchXML examples from Microsoft Learn (MIT) for round-trip tests
│   ├── engine/
│   │   ├── queryExpressionTypes.ts   # QE JSON schema interfaces (number | string enums)
│   │   ├── queryExpressionCodegen.ts # C# SDK code emitter (resolveEnum, unwrapODataValue)
│   │   └── fetchxmlCodeGenerators.ts # Sync generators: FetchExpr, JS, pac, PA, WebAPI
│   ├── state/
│   │   ├── builderStore.tsx      # React context: the provider, its actions and the undo API
│   │   ├── builderReducer.ts     # The builder state and its reducer
│   │   ├── builderHistory.ts     # Undo/redo: which actions are steps, labels, restoring (#192)
│   │   ├── history.ts            # The generic undo history (snapshots, merging, transactions)
│   │   └── cache.ts              # Per-session in-memory metadata cache
│   └── ui/
│       ├── LeftPane/             # Tree view + context-aware properties panel
│       │   └── PropertiesPanel/
│       │       ├── editors/      # One editor per node type
│       │       ├── fields.tsx    # InfoField, InfoCheckbox, NumberField, LeftoverSetting
│       │       ├── docLinks.ts   # Microsoft Learn links used by the info popovers
│       │       ├── ruleFindings.ts # Rule findings → field validation
│       │       └── useEditorMetadata.ts # Attribute / entity metadata hooks
│       ├── RightPane/            # Monaco editor, LayoutXML viewer, results grid,
│       │                         # code generation panel, Power Automate pane
│       ├── Toolbar/              # Scope bar and chip, save button,
│       │                         # send-to-tool button

│       ├── Dialogs/              # Save view, select attributes, delete, bulk
│       │                         # delete, workflow picker, solution picker
│       └── Settings/             # Settings drawer (display preferences)
└── shared/
    ├── components/               # Reusable value pickers (option set, boolean,
    │   │                         # date, numeric, multi-value, relationship, etc.)
    │   └── commandBar/           # OverflowToolbar + OverflowTabList: Fluent Toolbar /
    │                             # TabList in Overflow with a More menu (#232)
    ├── contexts/                 # ThemeContext
    ├── hooks/                    # usePptbContext, useLazyMetadata, useAccessMode,
    │                             # usePublisherFilter, useSolutionFilter
    └── utils/                    # Debug logging utilities
```

## 🔧 FetchXML Features Support

| Feature | Status |
|---------|--------|
| Basic queries | ✅ |
| Attributes (select columns) | ✅ |
| All-attributes | ✅ |
| Filters (and/or) | ✅ |
| Nested filters | ✅ |
| All condition operators (offered per attribute from the documented data types and a live operator × attribute-type matrix; value inputs match each operator: whole numbers for "x" operators, period + year for fiscal period operators) | ✅ |
| Link-entity (joins) | ✅ |
| Inner/outer joins | ✅ |
| N:N relationships (through the intersect entity) | ✅ |
| Orders (sorting) | ✅ |
| Multi-column sort | ✅ |
| Aggregate queries | ✅ |
| Groupby | ✅ |
| Distinct | ✅ |
| Top/Count | ✅ |
| Paging with cookies (`fetchxmlpagingcookie`), page-number paging when Dataverse returns no cookie, views via `@odata.nextLink` | ✅ |
| Value-of conditions | ✅ |
| Entity name on conditions | ✅ |
| Filter link-entity (any/all) | ✅ |
| Query hints | ✅ |
| Order by alias (aggregate) | ✅ |
| Quick find, union hint | ✅ |
| Row aggregate (hierarchy child count) | ✅ |
| Long-term retention (`datasource`) | ✅ |
| Validation against Dataverse rules | ✅ |

## 🔗 Callee Contract (`pptb.config.json`)

FetchXML Studio declares a PPTB [Inter-Tool Invocation](https://github.com/PowerPlatformToolBox/desktop-app) callee contract in `pptb.config.json` at the repository root, and declares the `fetchxml` capability so callers can discover it. Any other PPTB tool can launch FetchXML Studio and pre-populate it by passing a prefill payload that matches the following schema:

```json
{
  "fetchXml": "<fetch><entity name=\"account\">...</entity></fetch>"
}
```

| Field | Type | Required | Description |
|---|---|---|---|
| `fetchXml` | `string` | One of these three | Full serialized FetchXML query string. The root entity is parsed from this. |
| `viewRef` | `object` | One of these three | EntityReference to an existing view. The view opens as **Open view** opens it: its FetchXML, its column layout, execution by ID while unchanged, and **Save** offering to overwrite it. If it doesn't exist, you can't read it, or Dataverse returns an error, a message above the tree says so; it stays until a query starts or you press **New**. A query that can't be parsed is reported the same way. |
| `entityLogicalName` | `string` | One of these three | Root entity logical name (e.g. `"account"`). Starts a fresh query on that entity. **Ignored when `fetchXml` is present** — the root entity is then derived from the FetchXML, since a mismatched value would break this metadata-driven tool's lookups. |
| `viewRef.id` | `string` (uuid) | Required if viewRef | GUID of the view record |
| `viewRef.entityLogicalName` | `"savedquery"` \| `"userquery"` | Required if viewRef | Dataverse entity logical name — `savedquery` = system/public view, `userquery` = personal view |

Resolution priority at runtime: **`fetchXml` → `viewRef` → `entityLogicalName`**. With no prefill (a standalone launch) the tool opens empty.

### Returning a query to the caller

When FetchXML Studio is launched by another tool, a **Return FetchXML** command appears in the app bar. Clicking it returns the current query to the caller:

```json
{ "fetchXml": "<fetch>...</fetch>" }
```

The caller receives this as the resolved value of `launchTool(...)`. This is distinct from the host-injected "Return to [Caller]" banner, which simply navigates back and resolves the caller's promise with `null` (no data).

If the tool that opened FetchXML Studio has been closed, the FetchXML can't go back to it. Power Platform ToolBox ignores the return without an error and leaves FetchXML Studio open, so after a moment FetchXML Studio says the FetchXML couldn't be returned, with **Copy FetchXML**. While **Retrieve all records** runs, FetchXML Studio asks ToolBox to confirm before closing it, so ToolBox shows its own prompt after a return, and FetchXML Studio doesn't add a message of its own.

### Sending a query from another PPTB tool

To launch FetchXML Studio from your own PPTB tool with a pre-loaded query:

```typescript
const result = await window.toolboxAPI.invocation.launchTool(
  "@mohsinonxrm/pptb-fetchxml-studio",
  { fetchXml: "<fetch><entity name=\"account\"><attribute name=\"name\"/></entity></fetch>" },
  { primaryConnectionId: connection?.id ?? null },
);

// If the user clicks "Return FetchXML", result is { fetchXml }.
// If they close the window or click the host's back banner, result is null.
const editedFetchXml = (result as { fetchXml?: string } | null)?.fetchXml;
```

### Sending a query to another tool (Send to Tool)

FetchXML Studio discovers send targets automatically — no configuration needed. It calls the host capability registry (`toolboxAPI.invocation.findToolsByCapability("fetchxml")`) to find installed tools that declare the `fetchxml` capability in their own `pptb.config.json`, and lists them in the **Send to tool** menu, with each tool's id under its name. The command is hidden when no other `fetchxml`-capable tools are installed, or on hosts that don't support capability discovery.

The launch is one-way (`noReturn: true`) — FetchXML Studio hands the current query off and does not wait for data back. Any tool that wants to appear here only needs to declare:

```json
{ "invocation": { "version": "1.0.0", "capabilities": ["fetchxml"], "prefill": { "properties": { "fetchXml": { "type": "string" } } } } }
```

---

## 🤝 Contributing

Contributions are welcome. Please read [CONTRIBUTING.md](CONTRIBUTING.md) first. In short:

1. Branch from `dev` (`feat/<issue>-<slug>`, `fix/<issue>-<slug>`…).
2. Run `npm run typecheck`, `npm run lint`, `npm test`, `npm run validate` and `npm run build`.
3. Add your change under `## [Unreleased]` in `CHANGELOG.md` (don't change the version).
4. Open a pull request into `dev` that links the issue (`Closes #123`).

UI changes are agreed in the issue (prototype or screenshots) before they're built. Commits follow [Conventional Commits](https://www.conventionalcommits.org/) (`feat:`, `fix:`, `docs:`, `test:`, `refactor:`, `chore:`).

## 📋 Roadmap

- [ ] Import/export query definitions (JSON)
- [ ] Quick query templates
- [ ] Query history
- [ ] Query performance insights
- [ ] Syntax validation in Monaco

## 🤖 AI assistance

Parts of this tool were written with Claude Code (Anthropic) and are reviewed, tested in Power Platform ToolBox against a Dataverse sandbox, and maintained by Mohsin On xRM.

## 📄 License

Licensed under the GNU Affero General Public License v3.0 (AGPL-3.0-only). See [LICENSE](LICENSE) for details.

## 🙏 Acknowledgments

- [XrmToolBox FetchXML Builder](https://github.com/rappen/FetchXMLBuilder) - Original inspiration
- [Power Platform ToolBox](https://github.com/PowerPlatformToolBox/desktop-app) - Host platform
- [Fluent UI](https://react.fluentui.dev/) - UI component library
- [Monaco Editor](https://microsoft.github.io/monaco-editor/) - Code editor

---

Built with ❤️ for the Power Platform community
