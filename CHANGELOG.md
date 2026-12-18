# Changelog

All notable changes to FetchXML Studio will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [1.8.0-beta.3] - 2026-12-18

### ✨ Added

- **The Properties header (#284).** The selected node's name is the heading of Properties ("Condition · Annual Revenue", "Filter (and)", "Query options"), with its icon, its error count and a **More actions** (…) menu with the node's own commands from its tree row (Duplicate, Copy FetchXML for this node, Change entity… on the root entity, and Delete). Each error is also said at its field: a condition missing its value now says so under **Value**. Under it, the path ("Query › Account › Filter (and) › Annual Revenue"); select a part to go to that node. In a narrow window the drawer's title, and the bar that opens it, name the node the same way, by display names (design D).
- **Money values in Properties (#284).** A currency attribute's value is a number field with the organization's base currency symbol (read once per connection), and keeps every digit as typed. **Between** and **Not between** were two empty boxes on a currency attribute; they're now a **From** and a **To** field, for numbers, currency and dates, and show values loaded from FetchXML with decimals, which they also left empty. Picking **Contains** after Equals turns the value into `%text%` (owner decision, 2026-12-17).
- **Text operators on label attributes (#284).** `statuscodename`, `industrycodename` and the other label attributes take **Does not contain**, **Begins with**, **Ends with** and their negatives, not only Contains (verified live). A choice, Yes/No or lookup attribute's **Operator** field says which one holds its label text, and when **Advanced Find only** hides it.

### 🔧 Changed

- **Query options have a search and Show advanced (#285).** The query node's Properties have **Find an option**, which finds any option by its label or FetchXML name (advanced ones included), and **Show advanced**, which lasts for the session. Advanced options (sort option sets by value, page number, paging cookie, late materialize, query hints, aggregate row limit, no lock and UTC offset) are hidden until it's on; one that is set always shows, saying so. The sections are now **Results**, **Paging**, **Data source**, **Performance** and **Time zone**, and the Performance accordion is gone. **Retrieve all records** moves into **Paging** with one hint that keeps the caution about large entities; its info icon and first-use popover are gone. While **Maximum rows (top)** is set it's off and disabled with "Not available with Maximum rows (top).", and it comes back on when top is cleared (owner decisions, 2026-12-18). **Data source** is now **Read from**, and the aggregate row limit says it's only for aggregate queries instead of being hidden.
- **Properties read more simply (#284).** A field's help of one short sentence is a hint under the field; longer help stays in its info popover, which also keeps the Learn more link (owner decision, 2026-12-17). Attribute, choice and Yes/No lists show two lines, the name and then the logical name or stored value, and a chosen choice reads "Active", not "Active - 1". Radio buttons are one under another, and each picker is named by its field's label for screen readers. The column filter popover in the results grid shows the same hints.
- **The Operator list follows the model-driven app (#284).** Each type lists its operators in the app's order, and the ones the app doesn't have sit beside their relatives: In and Not in after Does not equal, Between and Not between after the comparisons, the hierarchy operators after the user and business unit ones. Their labels lose "(list)", "(range)" and "(hierarchy)". `like` reads **Contains** for `%text%` and **Matches pattern** otherwise, also in the tree ("Account Name contains Contoso") and the column filter tags; Contains data on a date reads "(any time)" (owner decisions, 2026-12-17).

### 🔧 Fixed

- **Save needs the entity's details (#407).** In editor mode, when the editor's FetchXML already matched the tree, Save opened its dialog even while the root entity's details hadn't loaded, so a view could be saved with an empty column layout, which also replaced an existing view's columns. Save is now disabled while they're missing, with the reason "The entity's details haven't loaded" (the tree already disabled it, but said "Choose an entity first"); pressed just before that shows, it says so instead of waiting. When the editor's FetchXML is new, Save stays available: it loads the FetchXML into the tree and opens once the details arrive, as before.
- **No React warning from the tree's rows (#439).** Showing a row's commands logged "Received `true` for a non-boolean attribute `visible`" and an unknown event handler warning for `onVisibilityChange` in development builds and tests. Nothing changes for users.
- **Lists open below their field (#453).** In Properties and **Filter by…**, a long list that fitted neither above nor below its field opened beside it, covering what was next to it: the Relationship and Operator lists, the time list of a date value, and the values of In on a choice, for example. These lists now open below their field, or above it when there's more room there, as tall as the room. The entity picker's long logical names wrap instead of scrolling the list sideways, and logical names typed into the searchable fields no longer get a spelling underline.
- **Decimals keep their digits in the tree and in number fields (#284).** A value such as `12345678901.23` read as `12,345,678,901.2299995422` in the tree and its tooltip, and the same in a Decimal or Float value field; the FetchXML was always right. They now read as written.

### 🏗️ Technical

- **`TreeRowLayout` (#439)** renders Fluent's actions slot through its render function, so the slot's `visible` and `onVisibilityChange` state props don't reach the DOM (Fluent 9.16.8 spreads them onto the `div`).

## [1.8.0-beta.2] - 2026-12-17

### ✨ Added

- **Move nodes in the query tree (#213).** A gripper on the row: drag it, or click it for **Move up**, **Move down**, **Move to top**, **Move to bottom** and **Move to filter**. From the keyboard, **Alt+Up** and **Alt+Down** move the focused row one place, and **Space** picks it up to move with the arrow keys, **Enter** to drop, **Escape** to cancel. Nodes change places among their own kind; conditions and sub-filters also move to another filter of the same entity, from "and" to "or" too. While you drag, a line or an outline shows where the node lands, with the place in words, and where it can't go you see why. Each move is one undo step, with **Undo** in a toast. The grid's column order doesn't change with the attributes': that's **Edit columns** (owner decisions, 2026-12-16).
- **Tree labels: display names or logical names (#442).** A new choice in **Settings › Display** for what each row in the query tree shows first: "Status equals Active", as now, or the logical `statecode eq = 0`. The other form follows it, quieter, when the tree is 340 px or wider, and is always in the row's description for screen readers. With logical names, filters read "filter (and)", sorts "order name ascending" and link-entities "contact (pc, outer)"; record IDs show in full; a choice shows its value in both forms, as its label isn't loaded; and the menus and messages name nodes the same way.
- **The full text of a tree row that's cut off (#454).** When the pane is too narrow for a row and it ends in "…", pointing at it, or moving to it with the keyboard, shows all of it beside the row, with its logical form. A row that fits has none, except for a record ID its label shortens, as before.
- **Filter on this attribute and Order by this attribute (#282).** In an attribute's menu. The first adds a condition on it to the entity's "All of these (and)" filter and puts the cursor in **Value**; an "Any of these (or)" filter goes with the condition into a new "and" filter, so the results narrow instead of widening. The second adds a sort by it, by its alias in an aggregate query, and says so when the query is already sorted by it (owner decisions, 2026-12-15 and 2026-12-16).
- **Duplicate a node (#282).** **Duplicate** in the menu, or **Ctrl+D** on the row, copies a condition, a filter or a link-entity with everything in it, and in an aggregate query an attribute. Link-entities and attributes in the copy get aliases of their own, which the conditions and sorts inside it follow.
- **Copy FetchXML for this node (#282).** In every node's menu, or **Ctrl+C** on its row: the node as it's written in the query. Selected text is still copied as text.
- **Add from attributes, sorts and conditions (#282).** Their rows had no Add; now an attribute's menu has **Add attribute**, a sort's **Add order**, and a condition's **Add condition** and **Sub-filter**, each into the entity, link-entity or filter that holds the row. An entity or link-entity that already has a filter offers **Condition (in the existing filter)** instead of a Filter item that can't be used.
- **A new filter comes with its first condition (#305).** **Filter** and **Sub-filter** also add one blank condition inside, open the branch, select the condition and put the cursor in its **Attribute** field. It's one undo step, named for what you added ("Undo: Add filter"), and and/or stays on the filter (owner decision, 2026-12-15).
- **Undo in a toast after a change in the tree (#282).** Adding says what was added and to what (`Added condition to "All of these (and)"`), and Select attributes says it changed them; each offers **Undo** for that change. The toast goes as soon as something else changes the query, and a new one replaces it, so its **Undo** is always about the last change; screen readers hear "Undone: Add filter", as from the Undo button. The **Change entity** toast (#280) works the same way now.

### 🔧 Changed

- **"Use logical names" is now "Logical names in column headers" (#442),** as that's what it changes: the headers of the results grid and of **Excel in the browser**, and the column filters' tags. What you have set is kept.
- **New link-entities, attributes and sorts start blank (#455),** as conditions do. They used to start on names that don't exist (`new_entity`, `id_field`, `new_attribute`), which went into the FetchXML, and Dataverse was asked about them. Now the tree shows "(no entity)" or "(no attribute)", and the tree, Properties and Advisories say what to choose. Choosing a relationship fills in the link-entity's entity, attributes and alias; one whose entity you type gets its alias when you leave the field. The tree and Advisories also warn about a link-entity without **From** or **To**, as Properties did. Parse to tree keeps a sort by nothing, to fill in, instead of dropping it.
- **Run in the tree stops on what Dataverse would reject (#462).** A condition without an attribute, say, was sent, and Results showed Dataverse's "0x80041120: Unknown Condition Operator". Now the query isn't sent: Results says what's wrong in FetchXML Studio's words, with **Show it in the tree**, and "2 more problems" opens **Advisories**. The message goes once you change the query. Ctrl+Enter and column filters in the results stop the same way; warnings don't stop a run (owner decisions, 2026-12-15 and 2026-12-16).
- **Clicking a tree row only selects it (#463).** It also opened or closed the row's branch, so clicking a filter to see its properties hid its conditions. The chevron and the arrow keys open and close branches; a click on the row, or Enter, leaves them as they are (owner decision, 2026-12-16).
- **One menu for every tree row (#282).** Right-click, Shift+F10, the menu key and a new **More actions** button on the row open the same menu, and the tree toolbar's **Add** lists its adds. It replaces the row's separate **Add…** and **Delete** buttons. Headings say where an item is added ("Add to Account", "Add to this filter"), and **Delete** is last, in the danger colour, with its key. The root entity's menu also has **Change entity…**, beside its button on the row (#280), and its Delete says why it can't be used. The menu stays open when the pointer leaves the row, and opening it from the button doesn't select the row, so deleting another row keeps your selection and its Properties.
- **What you add is ready to fill in (#282).** After an add, from any of those places, focus goes to the new node's first field in Properties, opening the Properties drawer or peek when that's where they are. All attributes has nothing to fill in, so focus goes to its row. It never takes focus once you've gone on to something else.
- **Delete doesn't ask first (#282).** The "This also deletes the 6 items inside it" dialog is gone (owner decision, 2026-12-15). Every delete in the tree (the row's menu, the Delete key, the tree toolbar) happens at once, and its toast says what went, `Deleted "All of these (and)" and 6 items inside it`, with **Undo**. Focus still moves to the next row (#186).
- **A new condition has no attribute until you choose one (#282).** It used to start on an attribute called `new_attribute`, which doesn't exist, so nothing said it was unfinished until Dataverse rejected the query. Now the tree, Properties, Advisories and Validate say "Choose an attribute".
- **A condition keeps its operator when you choose another attribute (#282).** It stays when the new attribute's **Operator** list has it, so a new condition is attribute, then value; an operator that doesn't apply to the new type is cleared, as before, and so is the value (owner decision, 2026-12-15). Changing the condition's **Entity** still starts it over.
- **Attribute icons in the tree show the column's format (#239).** Email, phone, URL and ticker symbol text, duration, time zone and language whole numbers, and date-only dates each have their own icon instead of their type's, in the **Color icons** style too (multicolor for email, URL, ticker symbol and date only). **Date only** goes by the column's `Format`, not its behavior; every other format keeps the type's icon. The type's icon shows first and is refined when the format arrives, without moving the row, and stays if the read fails. Only the formats the query needs are read: for each entity, those of the base types (text, whole number, date) its attributes in the query use, at most three cached requests (owner decision, 2026-12-15).

### 🔧 Fixed

- **Clear column filters leaves what you added in the tree (#469).** When the results' column filters were the query's only filter, a condition added to it in the tree counted as one of them and was removed with them; so were sub-filters and link-entities in it. A condition from the tree, also a duplicated one, now goes beside them, in an "All of these (and)" filter, and the others stay. A column filters' filter you change to "or" is an ordinary filter from then on.
- **Order by isn't offered where Dataverse rejects sorts (#470).** In a link-entity of type `matchfirstrowusingcrossapply`, **Order by** and **Add order** are off and say to use **Order by this attribute**, which sorts from the root entity. A column header's sort does too, and says so when the link-entity needs an alias for it.
- **Delete all is off when the query found no records (#464),** and says so. After a run that failed, it asks to run the query first, also once the error is dismissed.
- **Fewer queries are called invalid (#462).** Each of these runs, checked on a live environment, but Validate, editor mode's Run and the tree's error icons said Dataverse rejects them: an empty value (`value=""`), except for **On**, **On or after** and **On or before**; `neq` comparing two attributes; a whole number written as `+7`; a link-entity in a filter with an alias that's used elsewhere; an empty `rowaggregate`; aliased attributes in a "Match first row" link-entity that a condition names by its entity; and `{0}` where a whole number goes. An operator FetchXML Studio doesn't know gets its warning only.
- **An attribute or link-entity without a name, and a sort by nothing, show as errors in the tree (#462),** as they did in editor mode.
- **All attributes added to a closed link-entity shows (#282).** The tree opens the branch it was added to, as it does for everything else. Choosing **All attributes** where it already is selects it, and **Apply** in Select attributes with nothing changed does nothing, instead of adding an undo step that changes nothing.
- **The tree keeps its readable names (#449).** About 5 minutes after they loaded, entity rows went back to logical names ("account", "parent (outer)") until the metadata was read again. Names on screen now use what's already loaded, however old; the same goes for related columns' headers, Edit / Add columns and the record dialogs. Rows drawn before the entity list has loaded also get their names as soon as it arrives. Since 1.8.0-beta.1.
- **Typing in Change entity… and in Properties' Entity field works for any part of a name (#450).** Text that didn't start an entity's display name, such as a logical name, was erased as you typed. The current name is also selected when the field gets the focus or its list opens, so typing replaces it. Leaving the field empty with Tab or Enter keeps the entity. Since 1.8.0-beta.1.
- **Typing in a picker only searches (#460).** In the attribute, choice, two-option, relationship and solution pickers, typing text that didn't start an option's name erased it and could clear the value: typing over a condition's attribute cleared the attribute and its operator. Clicking into a field and leaving with Tab could also change the value. Typing now changes nothing until you pick an option, or press Tab or Enter on the highlighted match, and leaving without a pick shows the value again. The X button clears, and so does deleting the text and leaving the field; Escape puts it back. Searching for a competitor when closing an opportunity no longer erases the text either.
- **Attributes are found by display name (#460).** The attribute picker searched logical names only, so "account nu" didn't find Account Number (accountnumber). The solution picker can be searched too, by name or unique name.
- **A self-join no longer gets the root entity's name as its alias (#451).** Picking a relationship from an entity to itself, such as account to its parent account, filled in the alias `account`, which Dataverse reads as the root entity, so the columns couldn't be filtered. The alias is now `account_a1`. A new link-entity's alias also no longer takes the name of a link-entity that has no alias.
- **A link-entity's alias can't be the root entity's name (#457).** Dataverse reads that name as the root entity, so a rename to it moved the link-entity's filters and sorts to the root entity, and a second rename left them there. The name is refused with the reason under the field, the query keeps the alias it had, and Undo has no step for it. A query that already has such an alias keeps it.
- **Select attributes… stays put while you search (#452).** The dialog got shorter as the list did, which moved Apply from under the mouse, and the click then landed outside and threw away what was ticked. The dialog keeps its height, and a click outside is ignored once you've changed the selection. Cancel and Escape still close it. In a short window (about 540 px and less, such as 200% zoom) Apply and Cancel stay on screen; they were cut off.
- **Filter by… on a self-join's column no longer stops the query running (#440).** In a self-join, **Filter by…** on a column of a link-entity with no alias added a condition whose `entityname` was the root entity's name, which Dataverse rejects (0x80041108). The header menu now shows **Filter by…** disabled with "Give this link-entity an alias to filter by its columns", as it already does for sorting (#401; owner decisions). The same goes for two link-entities to one entity when this one has no alias (#456). A link-entity whose alias is the root entity's name is disabled too, and asks for a different alias: Dataverse reads that name as the root entity.
- **Whole numbers in the tree's conditions are grouped for your locale (#239).** "Employees equals 5,000", as other numbers already read, once the column's format is known to be a plain number. Durations, time zones, languages and locales stay as written ("Language equals 1033").

### 🏗️ Technical

- **`model/treeCommands.ts` (#282):** `duplicateNode`, `filterOnAttribute` and `orderByAttribute`, pure, with the reasons they can't act; the reducer's `DUPLICATE_NODE` and `FILTER_ON_ATTRIBUTE` apply them. `generateNodeFetchXml` writes one node. `generateUniqueAlias` ignores case.
- **Column formats (#239):** `loadColumnDetails(entity, cast)` reads the String, Integer or DateTime type cast once per entity (cached, shared while in flight, dropped on a connection change). The String read returns `MaxLength` and `FormatName` together and also serves `loadStringMaxLengths` (the large text attribute advice, #97), and the Excel export's `loadFormattingMetadata` (#184) takes its dates from the DateTime one. `useColumnFormats` works out the reads a query needs (a whole number used only in a condition counts when the condition shows a value) and keeps what it has read while the tree shows, so an edit after the cache's five minutes asks only for what's new; `attributeIcon` takes the raw format, which counts on its own base type only. The API answers `Phone` and `Url` where Learn's *Column format* table says `PhoneNumber` and `URL` (Learn, *Format and FormatName columns*); both are accepted.
- **`model/treeMenu.ts` (#282):** `treeMenuFor(fetch, node, displayNameOf)` returns a node's menu as data (sections of items, each with its reason and what it runs), and all five hosts render it through `ui/LeftPane/TreeMenu.tsx`; `treeAddItems.tsx` is gone. `TreeRowLayout` controls each row's commands from the first render and keeps them while a menu or the root's picker is open, with the state in the row, so pointing at a row doesn't render the tree.
- **`useTreeActions` (#282, app hooks):** runs the tree's changes and moves focus after an add. `useUndoToast` shows the toast for the undo step a change made (`history.lastEntryId`), dismisses it when that step isn't the last one, and undoes through `useUndoRedo`'s `undoStep`; `useChangeEntity` uses it too. `app/focusFirstField.ts` waits for menus to close, for `useFocusReturn` and for a loading attribute list (`aria-busy` on `AttributePicker`), and gives up when the user does anything else, or the tree changes. Editors mark the field with `InfoField`'s `firstField`.
- **Reducer (#282, #305):** `ADD_FILTER` and `ADD_SUBFILTER` create the filter with its condition; `ADD_CONDITION` starts with an empty attribute. The delete dialog, `deleteConfirmationText` and `DeleteTarget.title` are removed.

## [1.8.0-beta.1] - 2026-12-14

### 🔧 Changed

- **The scope chip is in the builder pane's bar, above the tree (#281).** The chip and **Collapse the builder pane** (or **Pin** in a peek) are now one toolbar, as in Dataverse Request Studio and Command Bar Studio: Tab reaches it once and the arrow keys move between the two. When the pane is narrow, the chip's text is cut off (its tooltip gives the whole scope), and when there's less than 160 px for it, it becomes an icon-only chip that opens the same **Entity scope** popover; its tooltip and its screen reader name give the scope. If the chip has focus when it changes look, focus moves with it. Collapse never moves out of view. The empty "Query scope" section in Settings is gone (owner decision), and the rail shows nothing for scope: it's in the bar of the pane and the peek (owner decision).
- **The tree's root is the entity picker (#280).** The separate Entity field is gone; the entity shows once, at the root of the tree, by display name (**Account**), with its logical name beside it when the tree is 340 px or wider and as the row's description for screen readers (#283). **Change entity…** on the root row opens the picker, and selecting the root shows it in Properties with the entity's display name, logical name and entity set. Each entity in the list is its display name, then its logical name and entity set, and typing matches any of them; with no connection the list says "Not connected". On first run the top of the tree is the picker ("Choose an entity…"), and "Choose an entity at the top of the tree to start a query." replaces "Select an entity to begin" (the Advisories tab says the same). Changing the entity still starts the query over (owner decision), but now asks first when the query has attributes, sorts, filters or link-entities: "Change entity to Contact? The query starts over for Contact: its attributes, filters, sorts and link-entities are removed. You can undo this." (owner decision), with **Change entity** and **Cancel**; then "Changed the entity to Contact" offers **Undo**. An empty root changes at once. A loaded view goes back to "New query" (owner decision).
- **The tree toolbar has Add, Delete and More (#283).** The row above the tree that held only **Undo** and **Redo** is now the tree toolbar, always in this order: **Add**, **Delete**, **Undo**, **Redo**, **More** (owner decision, 2026-12-14). **Add** lists what the selected node's + lists until the shared tree menu (#282) replaces it; **Delete** (icon only, in the danger colour) deletes the selected node as its row does, asking first when it has items inside. Each says why when it can't act: "Select an entity, a link-entity or a filter to add to it", "The root entity can't be deleted. Use Change entity… instead". **More** holds **Expand all**, **Collapse all** and **Change entity…**, which opens the root row's picker (#280): it asks first when the root has content. **Collapse all** leaves the query open and its root entity showing, closed, with everything below it closed (owner decision, 2026-12-14). If the tree can't be shown (its error message shows instead), Delete, Select attributes…, Expand all, Collapse all and Change entity… say "The query tree couldn't be shown". In a narrow pane **Redo** moves into **More** first, then **Undo**, then **Delete**, then **Add**, each keeping its reason and, for Add, its items.
- **The query tree reads as words (#283).** Rows show display names and words instead of logical names: "Account Name", "Sort: Account Name ascending" (not "name ↑"), "All of these (and)" (not "Filter (and)"), "Status equals Active" (not "statecode eq = 0"), "Annual Revenue is greater than 1,000,000", "Contact (pc) · outer join". Conditions use the model-driven app's operator words (#231), choice, status and two-option values their labels, and numbers your locale, every digit kept (a whole number column with a format, such as a language code, stays as written). A condition on a link-entity's attribute keeps its alias ("pc.Created On today"). A lookup value shows the record's name when the query carries it (`uiname`), otherwise the first 8 characters of its ID with the full value in a tooltip, and so does a hierarchy operator's record ID; no Dataverse request is made just for a record's name (owner decision). When you change a condition's value or attribute, the saved view's record name for it is dropped, so the tree never names the wrong record (owner decision). When the tree is 340 px or wider, the logical form follows each label in quieter text (`statecode eq = 0`); screen readers hear it once, as the row's description. Labels stay on one line and end in "…" when the pane is too narrow (the caption goes first; badges and icons always show), so rows keep the same height while metadata loads, and until it does they show logical names. Aggregate, Group by, Union, Quick find and the other badges stay.
- **Errors and warnings in the tree are shaped icons (#283).** The red **Error** badge, whose message was only a mouse tooltip, is replaced by an icon at the end of the row: a red circle for an error, a yellow triangle for a warning, the same shapes in Windows high contrast. Rule warnings now show in the tree too, as in Properties; advice stays in Advisories (owner decision). It sits at the row's end, after the badges, and doesn't move when the row's commands show; the message is in its tooltip and its screen reader name ("Error: …", "Warning: …"). With several, the worst icon shows and every message is listed.

### 🔧 Fixed

- **Sorting by a self-join's column no longer sorts the root entity (#401).** In a self-join, a link-entity without an alias that has the root entity's name (such as account to its parent account), `entityname` with that name means the root entity, so sorting by the link-entity's column from its header sorted the root's attribute, and the sort arrow showed on the wrong column. Now **Sort** in that column's header menu says "Give this link-entity an alias to sort by its columns" (Shift+click says so too), and the **Entity** list of a sort or a condition in Properties no longer offers that link-entity; an aliased self-join is still offered by its alias (owner decision). Verified live: a condition whose `entityname` is the root entity's name is rejected whenever a link-entity with the same name is joined, with or without an alias, so it's now an error in Advisories with Dataverse's message: "Ambiguous reference (entityname=account). At least one of link-entity nodes has the same entity name as the main entity" (0x80041108). Other changes:
  - `entityname` on a condition or a sort is read as Dataverse does (verified live): the root entity's name means the root entity; otherwise a link-entity's alias, then a link-entity's name. An aggregate sort's alias is still looked up on the link-entity with that alias or name, even the root entity's name.
  - A link-entity aliased with the root entity's name isn't offered in a condition's or a sort's **Entity** list (an aggregate sort still offers it), and sorting by its column from its header puts the sort inside the link-entity.
  - A sort with `entityname` set to the root entity's name now shows its arrow on the root entity's column.
  - In Properties, a sort or condition with `entityname` set to the root entity's name shows as the root entity.
  - Renaming an alias, or removing its column, now also updates root sorts whose `entityname` is the root entity's name.
  - Sorting by a link-entity's column from its header uses the link-entity's name only when no other link-entity has that name as its alias.
- **The Power Automate note on paging is right (#397).** The Code tab's Power Automate view said to set "Maximum Pagination Size" to get all rows, but List rows' pagination setting doesn't apply to FetchXML queries (Learn, *Use lists of rows in flows*). The note now reads "Pagination doesn't apply to FetchXML: List rows returns up to 5,000 rows." (owner decision), with **Learn more** linking to *Page results using FetchXML*.

### 🏗️ Technical

- **`EntityScopeProvider` (#280):** the scope chip's data and the entity list (access mode, publisher and solution filters, remembered scope, the first-run tip) move out of `EntitySelector`, which is removed, into one provider above the builder; the chip (`ScopeBar` → `BuilderPaneBar`) and every `EntityPicker` read it with `useEntityScope()`, so the hooks run once. `useChangeEntity` (app hooks) decides when to ask and shows the Undo toast with the change's own undo step (`history.lastEntryId` / `undoIfLast`).
- **Readable tree labels (#283):** pure helpers in `model/treeLabels.ts` (`readableCondition`, `readableOrder`, `readableFilter`, `readableLink`, `readableAttribute`, `readableEntity`) return `{ label, caption }`, with a golden test over every operator in `ALL_OPERATORS`. The tree watches its own width with a `ResizeObserver` for the 340 px caption breakpoint. The attribute metadata the tree gets has no `OptionSet`, so `useConditionOptionSets` loads the choices of the choice, status, status reason and two-option attributes used in conditions with the cached `loadAttributeWithOptionSet` the value pickers use, which now shares in-flight requests and, given the type, skips the request that reads it (one request per attribute). `UPDATE_NODE` drops a condition's `uiname` / `uitype` when its value or attribute changes, and a `<value>`'s attributes with that value. `TreeStatusIcon` sits in the row's `iconAfter` slot, which Fluent keeps while a row's actions replace its `aside`.
- **Tree toolbar (#283):** `TreeToolbar` stays above the tree in `AppShell` (so it keeps its place and focus when the first entity pick is undone and redone) and reaches the tree through a `TreeViewControl` handle (`controlRef`): Expand all, Collapse all, the row's delete with its confirmation and focus, Select attributes… and opening the root row's Change entity… popover. The per-node Add items move to `ui/LeftPane/treeAddItems.tsx` (`addItemsFor`, `renderAddMenuItems`) and the delete targets to `deleteTargetOf` in `model/treeLabels.ts`, so the rows, the context menu and the toolbar share one definition. The toolbar looks the selected node up in the current query, and `UPDATE_ATTRIBUTES`, `UPDATE_NODE` and `SET_SORT` now refresh `selectedNode` too (a stale copy made a second Select attributes… show the first one's picks unticked and drop them, and Delete miss a link-entity's new items). `TreeView` reports whether it's on screen (`onShownChange`), so the toolbar knows when its error boundary replaced it. `OverflowToolbar`'s More puts its checked state on `Menu` rather than `MenuList`, which Fluent warned about ("You are using both MenuList and Menu props").
- **`BuilderPaneBar` (#281):** a Fluent `Toolbar` with the scope chip and the pane's command; `Overflow` wraps only the chip's area, so the command never overflows and no width is reserved for it. It uses `Overflow` directly rather than `OverflowToolbar` (#232), because the chip has two looks that share one popover and the first-run tip. The chip's popover is controlled and anchored to the visible look, with no `PopoverTrigger`; `aria-haspopup` and `aria-expanded` are set on both looks. `ScopeChip.test.ts` is the chip's first test file.

## [1.7.0] - 2026-12-13

FetchXML Studio 1.7 is the first wave of the Fluent 2 overhaul (#276): an app bar with Run first and the loaded view's name, command bars that fit any width, notifications next to what they're about, Undo and Redo in the query builder, keyboard shortcuts, a builder pane you can collapse and resize from the keyboard, controls that say why they can't be used, and one wording throughout. It also fixes Save view's default-view handling, the tree after Open view, high contrast and the Entity picker's start-up, and updates DOMPurify in the editor. It was tested as 1.7.0-beta.1; its section below has the detail. **Power Platform ToolBox 1.2.8 or later is now required.**

### ⚠️ Requires Power Platform ToolBox 1.2.8

- **PPTB 1.2.8 or later is required (#346):** `minAPI` 1.2.8. 1.6.x stays available for PPTB 1.2.7 and gets critical and security fixes until 2027-01-12, 30 days from 1.7.0 (`SECURITY.md`).

### ✨ Added

- **Undo and redo in the query builder (#192).** **Undo** and **Redo** above the query tree, with **Ctrl+Z**, **Ctrl+Y** and **Ctrl+Shift+Z**. Their tooltips name the step, and screen readers hear what was undone.
- **Keyboard shortcuts (#186).** **Ctrl+Enter** runs (also in the FetchXML editor), **Ctrl+S** saves, **Ctrl+/** lists the shortcuts, **Ctrl+F6** moves between the app bar, the builder and the output, **F2** goes to the newest notification, **Delete** removes a tree node, and **Format** (Shift+Alt+F) re-indents the FetchXML safely. Focus returns to whatever opened a dialog, and screen readers hear what a run does.
- **Everything that can't be used says why (#279).** Unavailable controls stay focusable and give the reason, record dialogs start on Cancel, and Run is the screen's one primary button.

### 🔧 Changed

- **An app bar with Run first (#278).** The loaded view's name and **Unsaved changes**, **New** and **Open view**, which ask before they discard changes, and a **Save** that follows model-driven apps. Execute is now Run.
- **Command bars and tabs fit any width (#232).** Commands that don't fit move into **More** instead of wrapping, and commands you don't have the privilege for are hidden, as in model-driven apps.
- **Notifications next to their source (#277).** Toasts with actions for what you just did, message bars in the tab or above the tree they're about.
- **The builder pane (#234).** Collapse it to a rail, peek at the tree or Properties, resize both splitters from the keyboard with remembered sizes, and on a narrow window Properties open in a drawer.
- **The right pane's tabs (#233).** Icons and counts, and the Code tab's languages in a clear order, C# QueryExpression first, with a way back when generation fails.
- **One wording everywhere (#231).** Sentence case, the model-driven app's condition operator names, the List rows action's names in the Power Automate pane, and "Run options" for the fetch options. A wording check runs in CI.

### 🔧 Fixed

- **Save view:**
  - saving a view that's no longer the default doesn't leave the entity without one (#409);
  - saving a new default system view from the default view says it replaces it (#371);
  - a later Save no longer starts a new query or opens a view nobody asked for (#373).
- **The query tree:**
  - its root entity opens when a view or Parse to tree replaces the query (#375);
  - the selected node can be read in high contrast (#361);
  - removing a related entity's columns no longer leaves a sort or filter pointing at nothing (#357).
- **The Entity picker no longer starts empty with a solution or publisher scope (#358).**
- **Return FetchXML says so when the tool that opened FetchXML Studio is closed (#363).**
- **Each version's npm and ToolBox pages show its own badges and README (#379).**
- **Smaller fixes:** names for the Settings switch and dropdown (#390), focus back on the command after a record dialog (#393), record commands follow the current entity's privileges (#391), and Ctrl+Enter beside the Properties drawer (#385).

### 🔒 Security

- **DOMPurify 3.5.0 in the editor (#429)** and **unzipper 0.12.5 for exceljs**, for two high advisories. Neither was reachable in the tool; `npm audit` is clean at high again.

### 🏗️ Technical

- **Shared building blocks for the overhaul:** the overflow command bar and tab row (#232), the notification provider (#277), the undo history (#192), the shortcut registry (#186), the pane splitter (#234), disabled-with-a-reason helpers (#279), the safe FetchXML formatter, and the wording check (#231).
- **Power Platform ToolBox 1.2.8 and `@pptb/types` 1.2.8 (#346).**

### 📝 Since 1.7.0-beta.1, in detail

- **DOMPurify 3.5.0 in the editor (#429, GHSA-hrxw-jjj6-2g2j, high).** Monaco's DOMPurify was 3.4.17, which has the SAFE_FOR_TEMPLATES bypass where a template expression reassembles when sanitized output is parsed again. The `overrides` entry now sets 3.5.0, and the release build checks that the bundle carries it. Neither Monaco nor FetchXML Studio turns on SAFE_FOR_TEMPLATES, so the tool wasn't exposed, but `npm audit` flagged every published version. 3.5.0, not the newer 3.5.1: 3.5.1 is under the project's 14-day minimum age for packages.
- **unzipper 0.12.5 for exceljs (GHSA-2756-j7rr-9464, high, found while fixing #429).** exceljs 4.4.0 depends on unzipper 0.10.14, which has a Zip Slip file write when extracting. An npm override sets 0.12.5. The tool never had it in its code: it uses exceljs's prebuilt browser build, which doesn't include unzipper, and only writes Excel files. `npm audit --omit=dev --audit-level=high` reports 0 again, which the release workflow requires; 5 moderate findings remain in exceljs's zip-writing chain (`glob` 7), which isn't in the browser build either.
- **Saving a view that's no longer the default doesn't leave the entity without one (#409).** Save view took "is this the default?" from the view as it was loaded. When another view had become the default since, for example in Power Apps, overwriting the old one cleared the new default, so the entity had none, while FetchXML Studio said the saved view was the default. The dialog now reads whether the view is the default when it opens, and Save checks again right before it writes (owner decision), so only a view that is the default then, or that you tick **Set as default view** for, clears the others. Only if Dataverse can't be read does it fall back to the loaded value, as before. **Set as default view** shows ticked for the view that is the default now, and a tick made before that read returns is dropped if the view turns out to be the default already. When two views are left as the default by older versions, the dialog now shows the loaded one as the default, as Save treats it. The default view named in the hint is forgotten when the dialog closes, so another entity's never shows, and view IDs match whatever their braces or case.

## [1.7.0-beta.1] - 2026-11-26

### ⚠️ Requires Power Platform ToolBox 1.2.8

- **PPTB 1.2.8 or later is required (#346):** `minAPI` 1.2.8. 1.6.x stays available for PPTB 1.2.7 and gets critical and security fixes for 30 days after 1.7.0 ships (`SECURITY.md`).

### ✨ Added

- **One wording everywhere (#231).** Every user-visible string follows the style table in CONTRIBUTING.md (Fluent 2 content design, the Microsoft Writing Style Guide, model-driven apps and Learn), and the check now runs in `npm test`, so a finding fails CI (owner decision 3); the allowlist holds six quoted names, each with its reason. Condition operators use the model-driven app filter editor's words in sentence case, with its lowercase "x" (owner decision 1, read live on the sandbox): "Does not equal", "Is greater than or equal to", "Contains data" / "Does not contain data" (null / not-null), "On or before", "Last 7 days", "Older than x hours", "Equals current user or their reporting hierarchy", "In or before fiscal period"; operators the app doesn't offer get sentence case from the FetchXML name ("Not in (list)", "Under (hierarchy)"). `like` and `not-like` keep "Like (pattern)" / "Not like (pattern)" (owner): they take any pattern you write, and their wildcard helper already offers the app's Contains, Begins with and Ends with. The FetchXML operators don't change. The Power Automate pane uses the List rows action's names from Learn (owner decision 2): "Select columns", "Filter rows", "Sort by", "Row count" (was "Top Count"), "Expand query", and "Fetch Xml Query" as the connector shows it. "…" replaces "..." (about 35 strings). Progress follows one pattern: "Loading the status options…", "Loading workflows…", "Starting the workflow…", "Checking the connection…", and in the record dialogs a title ("Deleting records…"), `Batch 2 of 5` (was "Processing batch" and "(batch …)") and `6 of 12 (6 succeeded, 0 failed)`. "Copy URL" is "Copy link"; Export's menu items are "Excel from Dataverse (every record)" and "Excel in the browser" (were "Export (Server)" / "(Local)"). No "!", "Please", "record(s)" or "Click": "Deleted 3 records.", "Bulk delete job submitted.", "Select **Add columns**…". The Status dialogs say "Sets the status to … and the status reason to …". The fetch options section "Execution" is "Run options" (owner). The record dialogs' progress is one pattern: "Deleting records…", "Updating records…", "Closing opportunities…", "Running the workflow…", each with `Batch 2 of 5` on its own line. The tree is named "Query tree"; "LayoutXML (read-only)"; US "color" in Settings; "attribute", not "column", for the builder ("Status (statecode) attribute", "the entity's primary key"). The check skips test infrastructure (`src/shared/testing`), reads plural acronyms (GUIDs) as acronyms, and knows "FetchXML Studio"; a test keeps the allowlist from holding stale entries.

- **Undo and redo in the query builder (#192).** **Undo** and **Redo** sit on a small toolbar above the query tree, in the docked pane and in the tree peek. Their tooltips name the step ("Undo: Delete filter (Ctrl+Z)", "Redo: Add condition (Ctrl+Y)"); with nothing to undo or redo they stay focusable and say "Nothing to undo" / "Nothing to redo". **Ctrl+Z** undoes and **Ctrl+Y** or **Ctrl+Shift+Z** redo from the tree, the results grid, a button or the page; text fields and the FetchXML editor keep their own undo, and the keys wait while a modal dialog or a menu is open, or a dropdown's list (owner decision). They work beside and in the Properties drawer. When an undo removes the focused element (a tree row, a property, a column), focus goes to the selected tree row, or else to the tree toolbar. Screen readers hear "Undone: {step}" or "Redone: {step}" from a polite live region once the presses stop, so holding Ctrl+Z reads only the last step. Power Platform ToolBox's Edit menu lists Undo and Redo too; choosing them from the menu doesn't undo the query.
- **Keyboard shortcuts (#186).** One handler for the whole tool, and the keys that were still planned:
  - **Ctrl+S** saves, as selecting **Save** does; Save's tooltip and menu item show the key.
  - **Ctrl+/** opens **Keyboard shortcuts**: the keys that work anywhere in the tool, then the ones handled where focus is, built from the shortcut table so it always matches. It's also in **More** (…).
  - **Ctrl+F6** and **Ctrl+Shift+F6** move between the app bar, the query builder (or its rail) and the output, as in model-driven apps. Each area remembers where focus was; the first time, focus goes to Run, the selected tree node, or the selected output tab. The Properties drawer counts as the builder, and leaving a tree or Properties peek closes it, so focus isn't hidden under it. The app bar is now the page's banner landmark.
  - **F2** moves focus to the newest notification.
  - **Ctrl+Enter** now runs from the FetchXML editor too, instead of adding a line: it's the editor's own **Run query** action, also in its F1 list. In the editor's Find box it stays Find's. Held down, or while a query runs, it does nothing. When Run opens Results and hides the editor, focus moves to the Results tab.
  - **Format** in the FetchXML editor (editor mode), and **Shift+Alt+F**, re-indent the FetchXML with the safe formatter: values, quotes, comments and attribute order stay as written, and the cursor stays where it was. It's one step of the editor's undo. FetchXML that isn't well-formed stays as it is: **Format** says which line, **Shift+Alt+F** just leaves it.
  - **Delete** on a focused tree row deletes it, as its Delete button does; a node with items inside still asks first. Afterwards focus moves to the next row at the same level, else the parent, for the button and the menu's Delete too. Only on a focused row, never while typing.
  - **Shift+F10** or the menu key on a focused results cell opens the cell menu at the cell, as right-click does.
  - **Focus returns** to whatever opened a dialog or drawer once it closes: the tree row whose menu opened it, the Properties field, the row where Ctrl+S was pressed. Fluent sent it to the last toolbar button clicked.
  - **Screen readers hear what a run does** (#186 PR 3): "Running the query…", then the first page ("50 rows loaded, more available. Ran in 160 ms."); during Retrieve all, progress at most every ten seconds as pages arrive, then "…, all loaded." (not after Stop, the row limit or a failed page: their own message speaks). Every message bar outside Properties announces itself, assertively for errors and warnings and politely for information, also when the FetchXML editor updates one in place (but not "The tree changed", raised on every change in Properties); the Stop bar is polite, since the user asked for it. Bars on the Results, Advisories and Code tabs announce once per change, not on every visit to the tab (owner decision). A bar's title ends with a visually hidden full stop, and each finding in a list with one, so the reading has pauses ("The query didn't run. …") instead of running the title into the text. Ctrl+Enter and Ctrl+S say the reason when they can't act. It's one announcer of the tool's own, with a polite and an assertive region at the top of the page that a modal dialog doesn't hide; Fluent's components announce through it. Undo and Redo use it too, replacing #192's live region.
  - **Screen readers** hear the results grid as "Results: {entity}", and the column the query sorts by as sorted (`aria-sort` ascending or descending; the others say not sorted).
  - The keys wait while a modal dialog or a menu is open, such as the first-run scope tip; F2 too. **Ctrl+/** also works on layouts where `/` needs Shift (German, French).
- **Everything that can't be used says why, and keeps focus (#279 PR 1).** Outside the command bars, the controls a user might look for stay focusable when they can't be used and give the reason in a tooltip (buttons and menu items) or in the field's hint (inputs): the tree's Add items, More › Copy FetchXML, Copy › Selected rows on the results bar and in the cell menu, the record dialogs' confirm buttons (the typed name, the job name and the I understand box, the workflow, the status reason or the close fields, and "Reading the connection..." while it's read), Save view's Save (a name, access being checked, a view that can't be overwritten, the privilege), the Advisories fix, the column drawers' Add, Apply and Move up / down, the grid filter's Apply, the Entity picker (loading, no scope, no entities), Group by and Aggregate, Match literally and the time picker. Compare to › Another attribute says what it knows about the condition attribute's type: "Reading the attribute…" while it loads, a warning (not an error) when the type couldn't be read or no pairing is verified for it, with every attribute offered, and an error only for multi-select choices, which Dataverse doesn't compare (owner rule: block only what's known to be invalid). Save view says "Checking your permissions..." while it checks, instead of "You don't have permission". The scope popover's reasons move from tooltips on disabled radios, which keyboard users couldn't reach, into the field's hint. While a run waits for its first page, Activate, Deactivate, Close, Delete, Run workflow and Export say "Wait for the query to finish" (owner decision; Retrieve all's later pages don't). In the record dialogs focus starts on Cancel (owner decision: the safe action, set after Fluent's own first focus), moves to the running Cancel while the job runs instead of dropping to the page, and to Close when it ends. Save view's buttons stay focusable while it saves, and Save reads "Saving…" beside its spinner instead of a spinner alone.
- **Headings, names and one primary button (#279 PR 2).** Properties is an h2 in the docked pane and the peek, and the editors' section titles are h3 (`SectionHeading` looks as before). The Settings drawer's sections are h3. The scope popover and the column filter popover have an h2 title that names them (`aria-labelledby`). The FetchXML, LayoutXML and Code editors have a name (Monaco `ariaLabel`). `Ctrl+M` (Monaco's Tab key moves focus) isn't listed: in PPTB, Tab already leaves the editor and Ctrl+M changes nothing (#395). The unconfigured scope chip is outline, no longer primary, so Run is the screen's one primary (owner decision 3). Tests cover focus coming back to Settings, the scope chip, Open view, Edit columns and the Delete record dialog, cancelled and done.

### 🔧 Changed

- **Power Platform ToolBox 1.2.8 or later (#346).** FetchXML Studio now needs ToolBox 1.2.8 (`minAPI` 1.2.8, built against `@pptb/types` 1.2.8); 1.5 and 1.6 need 1.2.7. A query page can now be up to 128 MB in ToolBox (16 MB in 1.2.7), so a smaller page is rarely needed; when a response is still too large, the message no longer says "16 MB": it says the response is larger than Power Platform ToolBox accepts, and ToolBox's own text after it gives the limit (owner decision). Records are still deleted, activated and deactivated one result per record, not in all-or-nothing change sets (owner decision). Checked against 1.2.8: the connection events, the Edit and View menu keys FetchXML Studio leaves to ToolBox, and `executeBatch` behave as before.
- **Collapse the builder pane to a rail (#234).** **Collapse the builder pane**, beside the scope chip, gives the output the whole width. A 44 px rail stays on the left with **Expand the builder pane**, **Query tree** and **Properties**. Query tree or Properties opens that part over the output (the tree with the scope and Entity picker, or the selected node's properties), as wide as the pane was (at least 340 px), without docking it; Escape, a click on the output or the same button again closes it, and **Pin the builder pane open** docks the pane again. Focus moves with it: Collapse to Expand, Expand and Pin back to Collapse, into the part you opened (the selected tree item, or the first property), and back to its rail button when it closes. The pane always starts docked; collapsing isn't remembered (owner decision). Collapsing closes the Properties drawer.
- **Resize the builder pane and the query tree with the keyboard, and the sizes are remembered (#234).** The lines between the query builder and the output, and between the tree and the properties, are now splitters you can tab to: arrow keys move them 16 px (Shift 64 px), Home and End go to the limits, Enter or a double-click resets them, and screen readers hear what they resize and the current size. The thin mouse-only handles are gone. The sizes you settle on are kept between sessions (in ToolBox's settings for the tool); the builder starts 380 px wide (300 px in a window under 1000 px) with a 240 px tree. A remembered width that doesn't fit a smaller window is narrowed to fit, and comes back when the window is bigger. The panes are landmarks: **Query builder** and **Query output**.
- **On a narrow window, Properties open in a drawer (#234).** Under 1000 px wide, or with the builder pane under 320 px, the properties panel leaves the pane so the tree keeps its height. A bar under the tree names the selected node ("Condition · revenue") with **Edit properties**, which opens the properties in a drawer over the output, under its tabs; the tree stays usable beside it. **Close** or Escape closes it and returns focus to **Edit properties**. With nothing selected, Edit properties says "Select a node in the tree first". The drawer closes when nothing is selected any more (New, Open view) and when the window becomes wide enough for Properties below the tree; focus that was in it moves to the selected tree item.
- **The Code tab: languages in a clear order, C# QueryExpression first, and a way back when generation fails (#233).** The language tabs are C# QueryExpression, C# FetchExpression, Web API, Xrm.WebApi (was "JavaScript"), Power Automate, pac CLI and SQL (TDS), and they're text only: the Preview badge and the not-connected icon, whose Tooltips couldn't be reached by keyboard, are gone. The tab opens on C# QueryExpression, or on C# FetchExpression with "Connect to an environment to generate QueryExpression" when you aren't connected, and the language you pick now stays while you switch tabs (it used to reset each time), until the tool restarts. Going back to the Code tab no longer asks Dataverse again for a QueryExpression or SQL it already converted for the same query. QueryExpression and SQL say where they come from ("From FetchXmlToQueryExpression", "From FetchXMLToSQL") when there's room. SQL shows "SQL is a preview: it comes from FetchXMLToSQL, which isn't documented and can change", with **Learn more**. When Dataverse can't convert the query, "Couldn't generate C# QueryExpression" gives Dataverse's reason with **Try again** (focus stays on the language) and **Copy details**, over "No code to show". **Power Automate** names "List rows" once, labels each field as the connector does (a real label for each value), and gives each its own Copy, off with the reason when the field is empty; **Copy all** takes Copy's place in the language row. Copy says why it's off: not connected, generating, generation failed, or nothing to copy yet.
- **The right pane's tabs have icons and counts, and sit flat (#233).** FetchXML, LayoutXML, Results, Advisories and Code each have an icon next to their name. **Results** shows how many rows are loaded, in your locale ("48,213"; none before a run). **Advisories** shows its total, coloured by the worst finding: red with an error icon when Dataverse will reject something, yellow with a warning icon when it might, blue for advice only; no badge when there's nothing to report. Screen readers hear the counts too: "Results, 48,213 rows", "Advisories, 4: 1 will be rejected, 2 might be rejected, 1 performance advice". A tab in **More** keeps its badge. The tabs' contents no longer float as shadowed cards on a grey background: they sit flat on the pane, with a thin line under the Results command bar, as in a model-driven app.
- **Open view is in the app bar (#278).** It replaces the **Load view** box under the Entity picker, between **New** and **Save**. It opens a panel with a search box and the entity’s views: **My views** (yours, and ones shared with you, marked "Shared by …") above **System views**, with the default view marked and the open view checked. Type to filter by name; Down moves into the list, Enter opens a view. With unsaved changes it asks first: **Save and open**, **Discard changes** or **Cancel**. Opening a view leaves editor mode, as New does, so the editor shows the view's FetchXML. The list is loaded each time the panel opens, so a view you saved a moment ago is there (#359). Until a query has an entity, Open view says "Choose an entity first". When the window is narrow it moves into **More** like the other commands and opens from there.
- **Save follows model-driven apps (#278).** The app bar's split button says **Save**. For a personal view you can write, it saves your changes to that view, also after you've edited the query (it used to switch to Save as after any edit); **Save as new view…** is in its menu. For a system view, Save saves a new view, and the menu has **Save changes to system view "{view}"…** (confirm, then publish) when you can write system views and the view is customizable; the separate "Save and publish" item is gone. A shared personal view without write access, or no privilege, offers a new view only. While the privileges are being checked Save offers a new view only; a check that fails still offers the overwrite, with a note that Dataverse decides.
- **The app bar names the view and says when it has unsaved changes (#278).** The view's name (or **New query**) is on the left of the app bar, with an **Unsaved changes** badge when the query, its columns or their widths differ from the view as it was loaded or last saved, as in a model-driven app. Editing keeps the name: it's still that view, now changed. A query that isn't a view counts as unsaved.
- **New is in the app bar, and asks before it discards changes (#278).** It moved from beside the scope chip to the app bar, after Run. With unsaved changes it asks first: **Save and start new** saves (and starts new only once the save is done), **Discard changes** starts new and says what it discarded, **Cancel** keeps the query. New now also leaves editor mode, clears the quick find value and opens the FetchXML tab.
- **An app bar with Run first (#278).** The query's commands moved out of the right pane's tab row into one bar across the top of the tool: **Run**, **Save**, **Send to tool**, **Return FetchXML** (when another tool opened FetchXML Studio), **More** (…) and **Settings**. Run is the one primary button and always stays; the others move into More when the window is narrow, and More always has **Copy FetchXML**. **Save** now shows on every tab, not only the FetchXML tab. The tab row has only the tabs. **Ctrl+Enter** (⌘+Enter on a Mac) runs the query from the tree, the properties, the pickers or the grid, without also opening a branch or a list; not in the FetchXML editor yet (#186), not on a button (Enter presses it), and not while a dialog or menu is open.
- **Execute is now Run (#278).** The button and everything tied to it say Run: **Run anyway** for a query Dataverse might reject, "Running will change this query" and **Load and run** when the editor's FetchXML loads into the tree, "Select Run to see results" in the empty grid, "Ran in …" in the results status, and Run's reasons: "Choose an entity first", "Enter FetchXML in the editor first", "Enter a quick find value first" and "Running the query…".
- **Copy says so in one place (#277).** Every Copy in the tool now confirms with a toast at the bottom end of the window that names what was copied ("Copied 3 rows", "Copied C# QueryExpression", "Copied the record URL", "Copied the job URL"), or says "Couldn't copy to the clipboard". Buttons keep their label instead of switching to "Copied!" for a moment. This covers the results grid (which had its own toaster), Code, Power Automate's fields and Copy all, LayoutXML, Copy record URL, Bulk delete's job URL and the error screens' Copy details and Copy FetchXML. LayoutXML and Copy record URL had no feedback before, and Open record / Copy record URL without the environment URL now say so instead of failing silently.
- **The FetchXML editor's short confirmations are toasts (#277).** Copied, Pasted, File loaded, Reset, Valid, Loaded into the tree and Editor updated no longer stack as bars above the editor. The bars there are now only for problems in the XML: syntax errors, invalid FetchXML, what Dataverse might reject, and notes.
- **Messages from the tool itself are in the tool (#277).** Things you started in FetchXML Studio no longer raise a Power Platform ToolBox notification; only a connection change still does, since the tool's content is reset. A column Dataverse can't sort by is a warning toast. Return FetchXML that fails is an error toast that stays, with **Try again** and **Copy FetchXML**, so the query isn't lost. A tool that Send to tool can't open is an error toast naming it. Save view's "Another view is still a default view" is a warning toast that stays until you dismiss it.
- **Save view says it saved (#277).** A toast names the saved view, and for a system view that wasn't published adds "Not published yet: apps show it after you publish."
- **Launch and view-load messages sit above the tree (#277).** When another tool launches FetchXML Studio with a view that doesn't exist or can't be read, or with FetchXML that can't be parsed, an error bar above the empty tree says so until a query starts or you press **New**. "View loaded with changes" is a warning bar above the tree, kept while you edit that query in the tree and cleared by the next load, Parse to tree or **New**. A view opened from **Open view** whose FetchXML can't be parsed is an error toast, and the tree keeps what it had; one asked for by another tool gets the error bar.

- **Each tab's messages are in that tab (#277).** Messages no longer stack above every tab. A query that didn't run is a bar in the **Results** tab, under its command bar: "The query didn't run" with Dataverse's message, **Try again** and **Copy details**. Exporting and Export failed are there too, and Export failed offers **Try again** for the same export (server or local) when trying again can help. It no longer disappears after 10 seconds.
- **The FetchXML editor shows each problem once (#277).** Invalid FetchXML and "Dataverse might reject this query", found by Execute, Save view or Send to tool in editor mode, are now the editor's own messages: the FetchXML tab opens to show them, and Validate or Parse to tree update the same message instead of adding a second, differently worded one. "Dataverse might reject" keeps **Execute anyway**. The messages sit under the editor's toolbar, most severe first, and opening the FetchXML tab no longer clears them; they go when fixed, dismissed, or when editor mode is turned off.
- **The right pane's tabs and commands fit any width (#232).** The tabs (FetchXML, LayoutXML, Results, Advisories, Code) and the commands next to them (Execute, Return FetchXML, Save, Send to tool, Settings) no longer wrap or get cut off when the pane is narrow, for example at 900 px. Tabs that don't fit move into **More**, and commands into **More commands** (…), in the same order; the open tab, **Execute** and **Settings** always stay. Execute, Save and Send to tool stay reachable by keyboard when they can't be used, and say why ("Choose an entity first", "Enter FetchXML first", or the quick find value Execute needs). Execute is the only primary button: Save is now a secondary one. The bar icons are 20 px and fill in on hover.
- **The results command bar fits any width, and every unavailable command says why (#232).** Commands that don't fit move into **More commands** (…), most used last: Open, Delete, Copy URL, Copy and Edit columns stay longest, then Deactivate or Close, Run workflow, Activate, Export and Density. **Stop** (while Retrieve all records runs) always stays. The "Record actions unavailable" and "Delete (all) unavailable" buttons are gone: each command that can't be used stays focusable and says why ("Select a row to open it", "Select only one row to open it", "Select rows to activate them"…, and the existing reasons for aggregate, distinct and one-to-many queries, Delete all and more than 100 rows without Bulk Delete). Delete and Run workflow now say why they're off for aggregate and one-to-many queries too. Delete is shown in danger red.
- **Commands you don't have the privilege for are hidden, as in model-driven apps (#232).** Without the Write privilege on the entity, Activate, Deactivate and Close aren't shown (they said "You don't have the Write privilege…" before); they appear once the check has answered, so they don't show and then go. A close action whose activity you can't create (Resolve case, Close as won or lost) isn't offered in Close. Delete and Run workflow were already hidden without their privileges.
- **The other bars fit any width too (#232).** The FetchXML editor's toolbar, LayoutXML's Copy, the Code tab's language tabs and Copy, the Advisories toolbar, and the Edit columns and Add columns drawers use the same overflow bar: what doesn't fit moves into **More** instead of wrapping (the Code tab's languages used to wrap onto a second line). The editor's **Editor mode** switch, the Code tab's **Copy** and **Check with Dataverse** always stay. Unavailable commands say why: LayoutXML's Copy ("There's no LayoutXML to copy yet"), Code's Copy ("Use the per-field Copy buttons below", "Connect to an environment to generate", "Generating…"), Check with Dataverse ("Choose an entity first"), Add columns, and Parse to tree. The Advisories filters are one group of choices (radio buttons), each named "Show …", and the one you chose stays on the bar longest; the status sentence is a line of its own under the bar. Tooltips on the editor's commands now describe them instead of replacing their names, and icons are 20 px.

### 🔧 Fixed

- **Return FetchXML says so when the tool that opened FetchXML Studio is closed (#363).** Power Platform ToolBox ignores a return to a closed tool without an error, so pressing **Return FetchXML** did nothing at all. When FetchXML Studio is still open a moment after returning (it closes once the caller has the FetchXML), it now shows "Couldn't return the FetchXML" with **Copy FetchXML**. Not while **Retrieve all records** runs: ToolBox then asks before closing FetchXML Studio, so staying open doesn't mean the FetchXML went nowhere.
- **Saving a new default system view from the default view says it replaces it (#371).** With the entity's default public view loaded, **Save as new view…** as a system view with **Set as default view** didn't say it replaces that view, because the dialog took the loaded view for the one being saved. It now names it, as it does for any other default. The same goes for **Save a copy…** of the default view as a system view.
- **A later Save no longer starts a new query or opens a view nobody asked for (#373).** "Save and start new" (New) and "Save and open" (Open view) continue after their own save. When that save's dialog never opened, for example because the entity's details never loaded, the choice stayed waiting, and the next ordinary save cleared the query or opened the view. Now any save you start yourself drops a waiting choice, and a save waiting for its entity's details is dropped when the tree moves on to other FetchXML.
- **The tree's root entity opens when a view or Parse to tree replaces the query (#375).** After Open view or Parse to tree in the same tab, the tree showed only the collapsed root entity, so you had to expand it to see the columns, filters and orders you'd just loaded. It now opens as it does for a query loaded at launch, also after Change entity. A root you collapse yourself stays collapsed while you edit in the tree, and when Undo or Redo brings its query back.
- **Each version's npm and ToolBox pages show its own badges and README (#379).** The README's badges, and the README Power Platform ToolBox's details page shows, were read from `main`, the latest stable release, so a beta's pages showed the stable release's version and minimum ToolBox. The badges are now read from the version's release tag, and `readmeUrl` from the branch the version is released from: `release/X.Y` for a beta, `support/X.Y` for a support release (`npm run badges -- --support`), `main` otherwise. Release and support branches are now kept after their line moves on, so those links keep working. `npm run badges` writes both, and the release check fails when either is out of date.
- **The selected tree node can be read in high contrast (#361).** In Windows high contrast the selected row is filled with the system highlight, but its label was drawn on the box high contrast puts behind text, in the same colour as the text (black on black in High Contrast Black), so it couldn't be read. The label, the "(no attributes)" hint, the chevron, the node icon and the row's Add and Delete buttons now read in the highlight text colour on the highlight, also while you point at the row.
- **The Entity picker no longer starts empty with a solution or publisher scope (#358).** When FXS opened, the selected solutions' entities could come back before the list of every entity had loaded, so the picker got no entities and stayed empty and disabled until FXS was opened again (the empty list was kept for the session). The picker now waits for that list, and if it can't load, the picker says why instead of showing nothing. Changing the selection while entities load no longer leaves the picker on "Loading entities…", and an error from an earlier selection no longer stays beside the new list.
- **Removing a related entity's columns no longer leaves a sort or filter pointing at nothing (#357).** When removing columns emptied an outer link-entity, a root order or condition that pointed at it through `entityname`, or a condition that compared to it through `valueof`, was left behind, and Dataverse rejected the query (0x80041108, 0x80040216). Now a sort on a removed column goes with the link-entity, and a filter or comparison on it keeps the link-entity (without its columns), so the results stay filtered. A sort on another attribute of the link-entity keeps it too. In a self-join, `entityname` with the root entity's name is the root entity, as Dataverse reads it (#401).
- **The Settings switch and dropdown have names (#390).** "Use logical names" and "Value display mode" were read without a name; each control is now named by its label and described by the text under it.
- **Focus comes back to the command after a record dialog closes (#393).** After a delete the query runs again behind the dialog, and a command that gained or lost a hint or a reason (Delete waiting for the query) was replaced on the bar, so closing the dialog left focus on the page. Bar commands now keep their element whatever their tooltip, so focus returns to them.
- **Record commands no longer follow the previous entity's privileges for a moment (#391).** Right after the entity changed, Delete, Bulk delete and Run workflow could show for one render with the previous entity's privileges. Privileges now count only for the entity they were checked for.

- **Ctrl+Enter works while the Properties drawer is open (#385).** In a narrow window the drawer counted as a dialog in front, so Ctrl+Enter did nothing anywhere until it closed. It's non-modal, so the shortcut now works beside it and in it.

### 🏗️ Technical

- **`useSolutionEntities` (#358).** The Publisher → solution and Solution only scopes share one hook for the selected solutions' entities, which awaits `getEntitiesByNames` (the cached or in-flight every-entity list) instead of reading the cache synchronously. A list from before a connection change isn't cached. `filterCachedEntitiesByNames` is gone.
- **Disabled-with-a-reason helpers (#279).** `withReason(element, reason)` (`src/shared/components/WithReason.tsx`) gives a control its reason as a description tooltip; the control takes `disabledFocusable` (or a menu item `disabled`). It always wraps in the same `StableTooltip`, which shows only with content and is marked as a Fluent trigger, so a focused control that gains a reason isn't remounted (focus would drop to the page) and MenuTrigger / OverflowItem still reach the control. The command bar's More entries use it, and every bar command is wrapped in `StableTooltip` itself, so it keeps its element (#393); the bar lays itself out again when a command's text changes. `TargetScope` reports why a write can't run yet (`useTargetConfirmation`), and `useFocusWhen` moves focus when a condition turns true. Component tests get `expectDisabledWithReason` and `describedBy` in `ui.ts`.

- **The builder keeps an undo history (#192).** Every builder action goes through `state/builderHistory.ts` (the reducer moved to `builderReducer.ts`). Adding, deleting and editing tree nodes, Select attributes, Change entity, Parse to tree, Sort by column, column filters and column changes are undo steps, labelled in sentence case ("Delete condition", "Add columns"); typing in one field merges for 1 s. Selection, the layout sync, column widths, Retrieve all records and Save aren't steps (undo never reverts a width), and Save is patched into the stored states so an undo can't run an older query as the saved view. New, Open view and the queries a launch or a connection change starts with clear it. Undo selects the node the step was about (a deleted node comes back selected). Multi-step edits are one step: an alias rename with the sorts or conditions that use it, turning aggregate off, a many-to-many join, and the grid's Remove / Add columns, Reorder columns and removing column filters. `useBuilder().history` has `canUndo`, `canRedo`, `undoLabel`, `redoLabel`, `undo`, `redo`, `transaction`, and `lastEntryId` / `undoIfLast` for the Undo toasts of waves 2–3. The buttons and keys are under Added (#192).
- **`forceCollapsed` for the builder pane (#234, for #296).** `useBuilderLayout({ forceCollapsed })` keeps the pane collapsed without changing what the user chose: a peek still opens, and docking while forced applies once the force ends. Nothing passes it yet; the operations panel (#296) will, below 1000 px. `EntitySelector` takes a `headerAction` shown beside the scope chip, also while access is being checked.
- **A popover command for the shared command bar (#278).** `OverflowToolbar` takes `kind: "popover"`: a MenuButton that opens a Popover (focus trapped, `aria-haspopup="dialog"`), and once it has overflowed, a More entry that opens the same Popover anchored to More. Open view uses it.
- AppShell: splitter state moved into `useSplitters` (#301), now `useBuilderLayout` (#234): the builder's width and tree height (defaults from the layout rules, saved sizes read once and clamped to the window, saved only when a drag or key press settles) and where Properties live
- **Tab label helpers for the right pane (#233).** `resultsTabLabel` and `advisoriesTabLabel` (`ui/RightPane/tabLabels.ts`) build the Results and Advisories badges, accessible names and More-menu text, with tests. Not used yet (#233).
- **Discard unsaved changes dialog, not used yet (#278, #192).** `DiscardChangesDialog` is the shared confirmation for New and Open view: an alert dialog with Save and open / Save and start new, Discard changes and Cancel, and a saving state that keeps focus on the primary and holds Discard back. Component tests cover the wording, button order, focus, Escape and the saving state.
- **A shared, accessible `PaneSplitter` (#234).** The WAI-ARIA window splitter: arrow keys (16 px, Shift 64 px), Home/End and Enter, pointer capture, double-click reset, a debounced commit and a forced-colors look. The builder pane's two splitters use it (#234).
- **A safe FetchXML formatter (#186, #287).** `formatFetchXml` re-indents with a small tokenizer instead of DOMParser, so attribute values, entities, quotes, text, comments, CDATA and the XML declaration stay exactly as written; only whitespace between tags changes. Malformed XML returns an error instead of partial output. It backs the editor's Format command and Shift+Alt+F (#186).
- **Shortcut registry and matcher (#186).** `src/app/shortcuts/registry.ts` holds the shortcut table (Run, Save, Keyboard shortcuts, Undo, Redo, plus the keys handled locally), `matches()`, `formatKeys()`, `isEditableTarget()` and the keys PPTB reserves. One handler, `useShortcuts`, acts on it for the whole tool (#186): a capture-phase listener for keys that also work in fields and the editor (Run, Save, the areas), and a bubble-phase one for Undo, Redo and the shortcuts list. It replaces #278's and #192's own listeners. On a layout whose letters aren't Latin (Russian, Greek, Hebrew…), letter shortcuts are found by the physical key, so Ctrl+Z still undoes. A test keeps the README's Keyboard shortcuts table in step with it.
- Pure layout rules for the builder pane: size limits, clamping, where Properties live, and saved-layout normalisation (sizes only; the pane always starts docked). Used by `useBuilderLayout` (#234)
- **Save and unsaved-changes rules for the app bar (#278).** `saveOptions` decides what Save offers for the loaded view: Save changes to a personal view with Write, Save as new view… otherwise, and Save changes to system view… in the menu for customizers. `isViewDirty` reports query, column and width changes against the loaded view. Pure models with tests, not used yet (#278).
- **Undo history core (#192).** `state/history.ts` keeps up to 100 labelled undo steps as snapshots, merges edits to the same field made within 1 s, groups multi-step edits into one step, and lets a change skip the history (Retrieve all records, column widths) or clear it (New, Open view). Wired up by the next entry.
- **Wording check and style table (#231).** `npm run check:wording` (`.github/scripts/check-wording.mjs`, TypeScript AST, no new dependency) reports "..." and Title Case in short UI labels, with an allowlist (`wording-allowlist.json`). The UI wording style table in `CONTRIBUTING.md` links each rule to its Fluent 2 or Microsoft Style Guide source.
- **App notification provider (#277).** `NotifyProvider`, `useNotify` and `useCopy` (`src/shared/feedback/`): one Toaster at the bottom end, timeouts by intent, an optional action and de-duplication. AppShell mounts it above the error boundary and the per-session remount; component tests render inside it (`ui.ts`).
- **A shared overflow command bar and tab row (#232).** `OverflowToolbar` and `OverflowTabList` (`src/shared/components/commandBar/`) put a Fluent Toolbar or TabList inside Overflow: commands and tabs that don't fit move into a More menu instead of wrapping, keeping their icon, disabled reason and submenu there; pinned commands and the selected tab stay visible. The right pane's header row uses them; the other bars move onto them in the rest of #232. A split command whose menu already lists its primary action (Save) shows that menu as it is in More, and a bar can align its commands to the end. A new command group appearing after the bar first laid out no longer crashes Fluent's overflow manager: a bar declares the groups it may show (`groups`) and they're registered before Overflow starts measuring, so commands arriving after a privilege check or tool discovery don't close an open menu; an undeclared new group starts a fresh Overflow. Both halves of a danger split button are red. `stubOverflowWidths` in `ui.ts` lets component tests lay Overflow out in jsdom.
- AppShell: results export moved into `useResultsExport` (#301)
- AppShell: root entity metadata loading moved into `useRootEntityMetadata` (#301)
- AppShell: record actions moved into `useRecordActions` (#301)
- AppShell: query execution and paging moved into `useQueryExecution` (#301)
- AppShell: the query carried over a connection change, the tool-to-tool prefill and loading a view moved into `useLaunchPrefill` (#301)
- AppShell: keeping the column config in step with the query, and building the view's LayoutXML, moved into `useViewLayout` (#301)
- AppShell: the results grid's edits to the query (column filters, reordering, removing and adding columns, related columns, sorting by a column) moved into `useResultsGridEdits`, with tests for the first time (#301)
- AppShell: its styles moved into `AppShell.styles.ts`, and the record actions' five dialogs into `RecordActionDialogs` (#301)

## [1.6.0] - 2026-11-22

FetchXML Studio 1.6 adds the Advisories tab and Check with Dataverse, the scope chip, Close dialogs for opportunities, cases, quotes, orders and invoices, and a clearer query tree. It also fixes date filters across time zones, the generated C# QueryExpression and many record-action and Save view edge cases. It was tested through 3 betas; their sections below have the detail. Power Platform ToolBox 1.2.7 or later is still required.

### ✨ Added

- **Advisories tab and Check with Dataverse (#97, #170).** A tab lists what Dataverse will reject, might reject, and performance advice, each with a Microsoft Learn link and a location that selects the node. **Check with Dataverse** asks Dataverse to validate the query you're looking at.
- **Scope chip (#227).** One chip heads the left pane and shows where Entities come from (publisher and solution, solution only, or all Entities, plus Advanced Find only). It's the same design as in Dataverse Request Studio and Command Bar Studio.
- **Close dialogs for opportunity, case, quote, order and invoice (#149).** **Close** replaces Deactivate for these Entities. Each dialog names the environment and scope and says how to undo (#69). **Activate** reopens closed records.
- **Query tree icons, colours and density (#229, #230, #228).** The selected node is clearly marked; every node type has its own tinted icon, and Attributes show their type. A **Density** menu (Medium, Small, Extra small) applies to the grid and the tree.
- **README screenshots, a Quick start and an AI assistance note (#84).**

### 🔧 Changed

- **1.4.x is no longer supported** (ended 2026-11-07). 1.5.x gets critical and security fixes for 30 days, until 2026-12-22 (`SECURITY.md`).

### 🔧 Fixed

- **Picked dates filter on the day and time you picked (#207, #198).** Date Only, Time Zone Independent and User Local values are written as Dataverse expects, in your Dataverse time zone, and the picker says which time zone applies.
- **The generated C# QueryExpression compiles and means what the query does (#178).** The cURL line also no longer trips bash.
- **The local Excel export keeps each record's currency and shows dates as the grid does (#184).**
- **Long operations wait out Dataverse throttling, and Retrieve All stops at 100,000 rows (#183).**
- **Record actions:**
  - privileges follow the selected Entity (#179);
  - deleting more than 100 selected records needs the Bulk Delete privilege (#177);
  - Delete is shown on Entities whose delete privilege isn't `prvDelete{LogicalName}` (#327);
  - Run workflow lists the current Entity's workflows and runs background workflows in batches, never twice (#182, #264).
- **Save View:**
  - no duplicate views after a failed step, and no closing mid-save (#180);
  - values are kept as written (#181);
  - an apostrophe in a value no longer breaks validation (#176);
  - closing the tool with unsaved Save view edits asks first (#264).
- **A view opened from another tool loads like Load view (#197),** with its layout, execution by ID and overwrite.
- **Smaller fixes:**
  - copied rows can't paste as live spreadsheet formulas (#208);
  - the Code tab no longer sends requests on every keystroke (#199);
  - editor suggestions no longer pile up (#194);
  - metadata that couldn't load says so, with Retry (#201);
  - a render error no longer blanks the whole tool (#185);
  - `>` in attribute values and XML comments are handled (#200);
  - Edit columns keeps your reorder;
  - Advisories "Go to node" works on the selected node.
- **From the 1.5.1 hotfix (#345, #348):** nested link-entities, alias renames, self-joins and the README on the ToolBox details page.

### 🏗️ Technical

- **Relative asset URLs (#173):** the tool works in the PPTB VS Code extension too. This fixes 1.5's known issue.
- **Faster startup (#187).**
- **Testing and release process:**
  - component, golden-snippet and app flow tests (#189, #301);
  - Prettier with a CI format check (#205);
  - every tag checked in PPTB first;
  - dev-only advisories fixed (#84).

## [1.6.0-beta.3] - 2026-11-15

### 🔧 Fixed

- **The 1.5.1 hotfix, merged forward from `main` (#345, #348).** A link-entity inside another link-entity lists its parent link-entity's relationships and attributes, and waits for a parent that isn't set up yet; renaming an alias updates the conditions and orders that use it; "Compare to" offers the root entity from a self-join; an `entityname` Dataverse can't resolve is flagged; the condition editor finds a link-entity named by its logical name; and the README renders on the Power Platform ToolBox details page. Details under [1.5.1].

## [1.6.0-beta.2] - 2026-11-07

### 🔧 Changed

- **1.4.x is no longer supported** (SECURITY.md, README). It ended 2026-11-07, and 1.4.6 is deprecated on npm. The 30-day support window for the previous minor still applies to future releases.

### 🔧 Fixed

- **Edit columns keeps your reorder when you add columns.** Adding columns while the panel is open used to reset the list and discard reorders you hadn't applied. The panel now resets only when it opens; added columns are appended and removed ones dropped.
- **Advisories "Go to node" works when the node is already selected.** It used to do nothing, because the tree only revealed a node when the selection changed. It now expands the ancestors and scrolls the node into view every time.
- **Delete is no longer hidden on Entities whose delete privilege isn't `prvDelete{LogicalName}` (#327).** The name now comes from the Entity's metadata (`Privileges`, type Delete), so saved views check `prvDeleteQuery`, personal views `prvDeleteUserQuery` and users `prvDeleteUser`. It's read once per Entity per connection, shared with the Write and Create checks. If the metadata can't be read, the old name is checked as before.

## [1.6.0-beta.1] - 2026-11-07

### ✨ Added

- **Scope chip: where Entities come from, in one button (#227).** A chip heads the left pane and always shows the current scope (`Contoso › Sales Core v1.2.0` with `+N` for more, `All entities`, or a **Choose scope** button when nothing is picked). Its popover holds the scope settings: Show entities from (Publisher → solution, Solution only, All entities), Publishers and Solutions tag pickers, and Advanced Find only. Changes apply right away. A first-run tip points at the chip, once per environment. It replaces the Publishers / Solutions comboboxes, the collapsible Query scope header (#25) and the Entity source and Advanced Find only settings. Same design as Dataverse Request Studio and Command Bar Studio.

- **Query tree icons say what each node is, coloured by what it does (#230).** Every node type has its own icon, tinted by role: query, Entities and link-entities, Attributes, filters and conditions, orders. Attributes show their Dataverse type (all 24 types on Microsoft Learn), with a badge for calculated, rollup, formula and prompt Attributes. The new Settings option **Display › Tree icons** switches between Tinted icons (default) and Color icons. In Windows high contrast both use the plain filled icon.

- **Density for the results grid and the query tree (#228).** A **Density** menu in the results command bar offers Medium (as before), Small and Extra small, so wide results fit more on screen. It's saved with the display settings.

- **Close dialogs for opportunity, case, quote, order and invoice (#149).** In the results command bar, **Close** replaces Deactivate for these Entities:
  - **Opportunity:** Close as won / Close as lost, with actual revenue, close date, description and, for lost, a competitor.
  - **Case:** Resolve case, with resolution, resolution type, billable time and remarks. **Cancel case** is a plain state change; Merged isn't offered.
  - **Quote:** Win quote / Close quote. **Order:** Fulfill order / Cancel order. **Invoice:** Mark as paid (Complete or Partial) / Cancel invoice.
  - The same values go to every selected record, in batches with progress, per-record errors, throttle retry and the connection guard, and the query re-runs afterwards. Items are off without Write on the Entity or Create on activities.
  - **Activate** now reopens closed opportunities, cases, orders and invoices (not quotes or contracts).

- **Advisories tab and Check with Dataverse (#97).** A new tab between Results and Code lists what Dataverse will reject, might reject, and performance advice, with filters and a count. Each row has an explanation, a Microsoft Learn link and its location, which selects the node in the tree. Advice never blocks Execute. New metadata-based checks: ordering on a choice, status or Yes/No Attribute; a condition on a large text Attribute or on a calculated or formula Attribute; and a paged query without the primary key in its orders (quick fix **Add {primary key} as the last order**). **Check with Dataverse** sends the FetchXML you're looking at to `ValidateFetchXmlExpression`: matching findings get **Dataverse agrees**, anything else gets a **From Dataverse** row. Validate's messages get **View all in Advisories**.

### 🔧 Changed

- **README: the requirements say 1.5 and later need PPTB 1.2.7** (they said 1.5 only), found by the Verified readiness check (#84).

- **README: screenshots, a Quick start and an AI assistance note (#84).** Three screenshots replace the out-of-date ASCII interface overview. A Quick start and a short **AI assistance** section follow the [AI-assisted development policy](https://docs.powerplatformtoolbox.com/policies/ai-assisted-development). The images aren't in the npm package.

- **Close dialogs say how to undo too (#69).** Win / Lose opportunity, Resolve case, Fulfill / Cancel order, Cancel case and the invoice actions say "To undo, run Activate…". Win / Close quote says there's no undo. Activate on an Entity with a Close menu says to undo with Close.

### 🔧 Fixed

- **Run workflow lists the current Entity's workflows, and the Bulk delete job name is fresh (#182).** After switching Entity, the Run workflow menu still listed the previous Entity's workflows and opened with nothing selected. It now loads the results' Entity's workflows for each run. The Bulk delete default job name was fixed at tool start; it's now made each time the dialog opens, and a name you type is kept.

- **A view opened from another tool loads like Load view (#197).** The column layout is kept, an unchanged view runs by ID, and **Save** offers overwrite. When the view can't be opened, a notification says why instead of leaving an empty builder.

- **Run workflow: background workflows in batches, and no workflow runs twice (#264).** Background workflows go in `$batch` requests with per-record errors, progress and throttling back-off. If a batch stops early, records whose workflow already started a system job aren't sent again; if the jobs can't be relied on, none of that batch is sent again and each record says to check its system jobs. Real-time workflows stay one request per record.

- **Closing the tool with unsaved Save view edits asks first (#264).**

- **XML comments are reported when they're removed (#200).** Parse to tree's confirmation lists them under Removed, and loading a saved view with comments says they're removed.

- **The opportunity competitor picker matches `%`, `_` and `[` literally (#200),** as record search does.

- **A `>` inside a `<fetch>` attribute value no longer cuts the tag short (#200)** when paging attributes are read or set, or the code snippets read it.

- **Advisories follow-ups (#170).** Paging without a unique order stays advice, and now also applies when results are paged by scrolling or Retrieve All. After the query changes, an earlier **Check with Dataverse** no longer shows its findings, and the status line says to check again. Metadata for the metadata rules loads when the Advisories tab is first opened, so its count can grow then.

- **Long operations wait out Dataverse throttling, and Retrieve All stops at 100,000 rows (#183).** Retrieve All, deletes of 4 or more records, Activate / Deactivate, Close and workflows on many records now wait about 5, 10, 20, 40, 80 and 120 s (about 4.5 minutes), as [Service protection API limits](https://learn.microsoft.com/power-apps/developer/data-platform/api-limits) suggests. The wait shows in Retrieve All and the Delete and Run workflow dialogs. Only the operations a batch answered with a service protection error are sent again. Retrieve All stops once 100,000 or more rows are loaded, with a notice; further pages still load by scrolling.

- **The local Excel export keeps each record's currency and shows dates as the grid does (#184).** Money cells use the record's currency symbol and decimals instead of `$`. Date-times use your Dataverse time zone, Date Only values are written as dates, and Time Zone Independent values as stored. Raw values are UTC and the header says "(UTC)". Raw mode no longer writes formatted numbers, and decimal and floating point Attributes use their precision instead of always two decimals. In the grid, a Money cell with no formatted value no longer gets `$`, and a Date Only value is no longer shown as the day before west of UTC.

- **Picked dates filter on the day and time you picked (#207, #198).** The date picker wrote every value as a UTC instant from the computer's time zone, so date-time filters were off whenever it differed from your Dataverse time zone, and **on** operators could land on the wrong date. Values are now `2024-03-14` for Date Only and **on** operators (time picker hidden), `2024-03-14T09:00:00` for Time Zone Independent, and `2024-03-14T09:00:00+09:00` for other date and time Attributes. The picker names the time zone that applies and no longer shows Date Only values as the day before. Loaded FetchXML keeps its values until you pick a new date.

- **The generated C# QueryExpression compiles and means what the query does (#178).** Link-entities use `Columns` and `LinkCriteria`; `OrderExpression` arguments are in the right order; text that looks like a number stays a string, with decimals and money as `m` and GUIDs as `new Guid(...)`; plain and aliased Attributes are both written; `HasGroupBy` and `DateTimeGrouping` are set as properties; numeric operators match the SDK; and the default `PageInfo` is left out unless the query pages. The Web API URL also encodes `! ' ( ) *`, so the cURL line no longer triggers bash "event not found". The JavaScript and Web API snippets find the Entity name when `name` isn't the first attribute, and the offline fallback for `transactioncurrency` is `transactioncurrencies`.

- **Copied rows can't paste into a spreadsheet as live formulas (#208).** In copied rows, text starting with `=`, `+`, `-`, `@`, a tab or a carriage return gets a leading apostrophe, as [OWASP's CSV injection guidance](https://owasp.org/www-community/attacks/CSV_Injection) recommends. Formatted numbers keep their sign. Copying a single cell or an Attribute is unchanged, and the Excel export wasn't affected.

- **Record actions use the selected Entity's privileges (#179).** After switching Entity, an outdated privilege check could enable Delete and Bulk delete where you can't delete, or disable them where you can. Outdated results are now dropped, and the actions stay unavailable until the selected Entity's check finishes.

- **The Code tab no longer sends Dataverse requests on every keystroke (#199).** A format is converted only while it's selected, half a second after typing stops, and once per query and environment.

- **FetchXML editor suggestions and hovers no longer pile up (#194).** After connection changes, suggestions and hovers appeared several times and memory grew. They're now registered once, only for the FetchXML editor.

- **Metadata that couldn't load is reported, with Retry (#201).** When an Entity's Attributes or details fail to load, the property editor shows "Couldn't load columns for account" with Dataverse's reason and **Retry**, and still works with free text. The relationship picker shows the reason with **Retry**, and when only display names failed it works with logical names and says why.

- **Parse to tree and Save View keep `top`, `count`, `page` and `utc-offset` values valid (#181).** Partly numeric text such as `top="10abc"` was silently changed to `top="10"`; it's now reported as invalid, as Dataverse rejects it. A sign and surrounding spaces are still accepted.

- **Save View: no duplicate views after a failed step, and no closing mid-save (#180).** If adding the new view to the solution or publishing fails, a warning says what was saved and which step failed ("Saved, but not added to the solution" or "Saved, but not published"), and the main button retries only that step. **Close** loads the saved view, so the next Save overwrites it. While saving, Esc and clicks outside are ignored and the X is disabled.

- **An apostrophe in a value no longer breaks Check with Dataverse or Save View validation (#176).** A value like `O'Brien` ended the OData string, failing with 0x80060888 "Syntax error". The FetchXML is now passed as a parameter alias, as [Use Web API functions](https://learn.microsoft.com/power-apps/developer/data-platform/webapi/use-web-api-functions#passing-parameters-to-a-function) recommends. The Code tab and Bulk Delete's query conversion build the same request themselves, so `'`, `&`, `#`, `%` or `+` in a value no longer break them in the PPTB VS Code extension (#173). A view ID passed in by another tool must be a GUID.

- **Deleting more than 100 selected records needs the Bulk Delete privilege (#177).** Without `prvBulkDelete`, the tool used to delete every selected record itself. Delete is now unavailable for more than 100 selected records, with "Delete unavailable" saying why, as for "Delete all unavailable" (#174).

- **A render error no longer blanks the whole tool (#185).** Each panel has its own error boundary: a failing panel shows a message bar with **Try again** and **Copy details**, and the rest keeps working. If the whole tool fails, a page shows your query's FetchXML with **Restart with this query**, **Start a new query**, **Copy FetchXML** and **Copy details**. Details never include record data.

- **The query tree shows which node is selected (#229).** The selected row has a background, semibold text and a brand indicator bar, is marked `aria-selected`, and shows in the system highlight colours in high contrast. Enter selects the focused node.

- **Check with Dataverse no longer throws on an unfinished condition (#97).** Clearing a condition's Attribute, or leaving a link-entity name blank, crashed the Advisories tab.

### 🏗️ Technical

- **Component and golden tests before the UI overhaul (#189, part 1).** Component-test helpers (`src/shared/testing/ui.ts`) render in a `FluentProvider` with a stubbed ToolBox host. Dialog tests cover the destructive dialogs (Delete, Bulk delete, Run workflow, Activate / Deactivate, Close as won, Save view): environment and scope named (#69), undo text, typed confirmation, single submission, and Cancel disabled while running. Golden snippets compare every Microsoft Learn example through C# FetchExpression, JavaScript, pac CLI, Web API and the Power Automate spec, named by article. Removing the typed-confirmation gate or allowing a read-only share to be overwritten fails them.
- **Every tag is checked in PPTB first.** RELEASING.md's *Before every tag* step runs the rehearsal's `package` tarball in PPTB with a short smoke list before any beta, stable or hotfix tag.
- **Dev-only advisories fixed (#84):** vite 7.3.6 → 7.3.7 and undici 8.11.2 → 8.12.2 (through jsdom), so `npm audit` reports 0 high or critical. Both are build and test tools, not in the shipped bundle.
- **Relative asset URLs (#173).** The build uses `base: "./"`, so the page, chunks, stylesheet and editor font load from the tool's own folder, including in the PPTB VS Code extension (Command Bar Studio #89).
- **Faster startup (#187).** exceljs loads on the first local export. The main bundle shrinks from 2,576 kB to 1,631 kB (729 kB to 455 kB gzipped). The large-result-set items in #187 stay open.
- **Repo hygiene, part of #205.** Removed unused files (`ColumnConfigDialog.tsx`, `XmlTextArea.tsx`, `editors/optionalValue.ts`, `src/assets/react.svg`) and exports (`LoadingCellRenderer`, `ValueNode`). `engines` is now `^22.22.2 || ^24.15.0 || >=26`, the Node versions jsdom 30 supports. The Prettier reformat and CI format check follow after 1.5.0 ships.
- **CI and repo:** CI fails on high or critical runtime vulnerabilities (#72); grouped weekly Dependabot updates into `dev` with a 14-day cooldown (#76); `CONTRIBUTING.md` and the PR template (#80); README CI and license badges.
- **App flow tests before the AppShell split (#189, #301).** The whole tool runs against an in-memory Dataverse and a stubbed ToolBox host. The tests cover: a query launched by another tool and run, paging and Retrieve all, Stop, a query Dataverse rejects, a view opened by `viewRef` (run by its id) or missing, and deleting a selected row. They read only what the user sees, so they keep passing while AppShell moves into hooks.
- **The code is formatted with Prettier, and CI checks it (#205).** One formatting-only commit applies `.prettierrc` (tabs, 100 columns) to the 200-odd files that didn't match. It's listed in `.git-blame-ignore-revs`, so `git blame` skips it. `npm run format:check` now runs in CI, after lint. Captured test data (`__fixtures__`) and Markdown are left as written. The built bundle is unchanged apart from where JSX text breaks its spaces (`"Advisories "` → `"Advisories"` + `" "`), which renders the same.
- **App flow tests wait longer under load.** A wait still returns as soon as its condition holds, but the limits are now 15 s per wait and 2 minutes per test (were 4 s and 1 minute), after 8 flow tests failed once in a busy full run.

## [1.5.1] - 2026-11-15

Hotfix for 1.5.0: building queries with nested link-entities (#345), and the README on the Power Platform ToolBox details page (#348).

### 🔧 Fixed

- **A link-entity inside another link-entity lists the right relationships (#345).** Its relationship picker, To attribute and many-to-many join used the root Entity, or for deeper links the grandparent's alias, instead of the link-entity it sits in. They now use the parent link-entity's logical name, including for link-entities in a link-entity's filter (any / not any / all / not all).
- **A link-entity under one that isn't set up yet waits for it (#345).** Its relationship picker and To attribute used to ask Dataverse about the placeholder table `new_entity` and show a load error. They now wait, with a hint to set up the link-entity it's inside first.
- **Renaming a link-entity's alias updates the conditions and orders that use it.** Conditions (`entityname`, and `valueof` "alias.attribute") and orders (`entityname`) used to keep the old alias, so the query failed in Dataverse. They now follow the rename, even when the alias briefly matches another one while you type. Clearing the alias leaves them flagged until you enter a new one.
- **"Compare to" offers the root entity from a self-join.** A condition in a link-entity to the root's own entity (for example account → parent account) couldn't pick "account (root entity)", because the two had the same logical name.
- **A condition's `entityname` that Dataverse can't resolve is flagged.** It used to pass Validate and fail on Run (0x80041108). Verified live: inside a link-entity's filter any `entityname` is rejected; in the root entity's filters it must name the root entity, a joined link-entity's alias, or the logical name of exactly one joined link-entity (case-sensitive). A link-entity inside a filter (any / not any / all / not all) can't be named by a condition or an order.
- **The condition editor finds a link-entity named by its logical name.** `entityname="account"` with `<link-entity name="account" alias="a">` (which Dataverse accepts) used to load the root entity's attributes and say "Not a link-entity in this query". The root entity's own name now shows as such.
- **The README renders correctly on the Power Platform ToolBox details page (#348).** The Version badge and the npm package name were links with an image or code inside, which ToolBox's README renderer shows as raw Markdown.

## [1.5.0] - 2026-11-07

FetchXML Studio 1.5 moves to Power Platform ToolBox 1.2.7 and its host APIs, makes every change to Dataverse name its target and its way back (the marketplace policy for tools that change data), and adds the Query Advisor, Activate / Deactivate and saved-view follow-ups. It was tested through 19 betas; their sections below have the detail.

### ⚠️ Requires Power Platform ToolBox 1.2.7

- **PPTB 1.2.7 or later is required (#82):** `minAPI` 1.2.7 and the connections model. 1.4.x stays available for PPTB 1.2.2 to 1.2.6 and gets critical and security fixes for 30 days (`SECURITY.md`).

### ✨ Added

- **Query Advisor (#97):** checks the query as you build it against documented anti-patterns and limits, with links to the docs.
- **Activate and Deactivate (#143):** planned from the entity's state model, with the status reason chosen from metadata.
- **Saved views (#142, #93):**
  - views of every query type load, labelled;
  - personal views shared with you show who shared them;
  - Save view can set a public view as the default (#307: the previous default is cleared);
  - a view you can't overwrite offers **Save a copy…**.
- **Dataverse errors explain what to do (#96),** with a throttling back-off, and pages over the ToolBox's 16 MB response limit are fetched again in smaller pieces (#68).
- **Host integration (#70, #66):**
  - the ToolBox warns before the tool closes while work is running;
  - record links open in the connection's browser profile;
  - changing the tool's connection in place resets everything that came from the old environment.
- **Tree and scope (#24, #25):** right-click a tree row to add nodes; a collapsible query scope section; the publisher and solution selection is remembered per environment.
- **Docs-driven helpers (#98):** a wildcard helper for `like` values (with **Match literally**), the total record count, and a record picker for the hierarchy operators.

### 🔧 Changed

- **Every confirmation names the environment, the entity and the scope (#69),** asks you to type the entity name on Production, for more than 100 records or when the total isn't known, and says how to undo the change or that it can't be undone. README: "What this tool changes".
- **Sentence case and the single "…" across the UI;** fewer startup calls and a quiet console (#71).
- **README badges** are SVG files in the repo, so they show in the ToolBox.

### 🔧 Fixed

- **From the 1.4.x hotfixes:**
  - picking a condition attribute no longer crashes the tool (#217);
  - "Delete all" deletes what the query on screen matches (#174);
  - Bulk Delete jobs no longer fail with 0x80048d19 (#224);
  - bulk deleting more than about 530 selected records works (#177);
  - saved views keep lookup display names and exact values (#181);
  - a failed relationship load no longer crashes the tool.
- **pac CLI snippets** quote FetchXML safely for bash and PowerShell (#166, #196).
- **Record actions** use the current selection after the results refresh (#158). Deletes use the entity's metadata entity set name (#61). No write resumes after the connection changes (#175).
- **Paging:** the first page gets the same recovery as later pages (#183). Cross-apply columns stay filled when filtered, and two cross-apply queries Dataverse rejects are flagged before they run.

### 🔒 Security

- **DOMPurify 3.4.17 in the editor** (the advisories of 2026-10-22).
- **monaco-editor 0.57**, and `uuid` pinned for exceljs (GHSA-w5hq-g745-h8pq).
- **CI fails on high or critical runtime vulnerabilities.**

### 🏗️ Technical

- **Release branches, betas from `release/X.Y`, a stabilizing checklist (#161),** a hardened `release.yml` with npm provenance (#188), release checks for the version, CHANGELOG, badges and icon (#270), and the release build checked in PPTB before every tag.

### Known issue

- **In the PPTB VS Code extension the tool may open as a blank tab.** 1.5 loads its assets from the site root (`src="/assets/…"`), which works in PPTB Desktop. The fix, relative asset URLs (#173), ships in 1.6.0.

## [1.5.0-beta.19] - 2026-11-06

### 🔧 Fixed

- **Set as default view replaces the previous default (#307).** Saving a public system view with **Set as default view** marked it as the default, but the entity's previous default view stayed the default too, so the entity had two default public views. The dialog said it "Replaces" the old one. Only one active public view can be the default ([Customize views](https://learn.microsoft.com/power-apps/developer/model-driven-apps/customize-entity-views#set-a-public-view-as-the-default-view)), but Dataverse doesn't clear the old one when another view is created or updated as the default (verified on a sandbox). The entity's other active default public views are now cleared right after the view saves, before it's added to a solution or the entity is published. Overwriting a view that's already the default clears them too, which repairs two defaults left by earlier 1.5 betas. If one can't be cleared, the view is still saved, and a notification names the view that's still a default, with Dataverse's error.

### 🔧 Changed

- **README badges show in the ToolBox.** Power Platform ToolBox shows a tool's README in a window that only loads images from GitHub, so the `img.shields.io` badges didn't appear there. They're now SVG files in `assets/badges/`, linked from `raw.githubusercontent.com` as in Command Bar Studio, and generated from `package.json` by `npm run badges`: version, Power Platform ToolBox ≥ 1.2.7, `@pptb/types`, React, TypeScript, Fluent UI and license. The `@pptb/types` badge said 1.2.3; it now says 1.2.7. The version badge links to npm, in place of the npm badge. The links point at `main`, so the badges appear there with the 1.5.0 release.

### 🏗️ Technical

- **Releases check what they must update.** A new `check-release.mjs` runs in CI (every PR, and pushes to the long-lived branches) and in the release build. It fails when any of these don't match `package.json`'s version:
  - the version's shape (`X.Y.Z`, `X.Y.Z-beta.N` or `X.Y.Z-rc.N`);
  - `package-lock.json`;
  - the CHANGELOG (a dated `[X.Y.Z]` section with entries, under `[Unreleased]`);
  - the README badges (current `assets/badges/` files, shown in the README, no `img.shields.io`);
  - after the build, the bundled icon (the Insider icon for pre-releases).

  The GitHub Release notes are now built from the CHANGELOG section, after a line on the channel and the PPTB requirement. GitHub's PR list follows, instead of the PR list alone, and a rehearsal previews them in the run summary. RELEASING.md has a table of what every release changes and an *After every release* checklist: the npm tag, the published icon, the tracking issue, the forward merge and deprecating the replaced version.

## [1.5.0-beta.18] - 2026-11-01

### 🔧 Changed

- **Confirmations say how to undo the change, or that it can't be undone (#69).** The PPTB [marketplace policy](https://docs.powerplatformtoolbox.com/policies/marketplace) asks a confirmation to offer a way back where feasible and, when there's none, to say so plainly. Delete and Bulk delete already said "This action cannot be undone." Now:
  - **Run workflow:** "There's no undo: whatever the workflow changes stays changed."
  - **Save view, overwriting a view:** "There's no undo: the view's current definition is replaced. To keep it, cancel and use Save as instead." For a managed system view, it says that removing the view's unmanaged layer in Power Apps brings the managed definition back.
  - **Activate / Deactivate:** "To undo, run Deactivate (or Activate) on the records this changes." For an entity that enforces status reason transitions, it adds "if this entity's status reason transitions allow it". When going back offers more than one status reason, it adds that the previous one isn't restored.
- **README:** "What this tool changes" says where each operation's way back is, and that the publisher and solution you pick are remembered per environment on your machine.

### 🏗️ Technical

- **Release workflow hardening (#188).**
  - **Separate jobs:** `release.yml` is split into `build`, `publish` and `github-release`. The job that installs and runs the dependencies (`npm ci --ignore-scripts`, no cache, tests, build) only reads the repository. Only `publish` can get the npm OIDC token, only for a tag push, and it installs no project dependencies: it publishes the tarball `build` packed. Only `github-release` can write to the repository.
  - **More checks before publishing:** the release build now also runs the runtime audit, lint and the package-contents check, so a tag on a commit that skipped CI can't publish.
  - **Pinned versions:** npm is pinned to 11.21.1 instead of `npm@latest`, and Node to 24.22.0. Actions are pinned by commit SHA (checkout v7.0.1, setup-node v7.1.0, upload-artifact v7.0.2, download-artifact v8.0.2). Each is at least 14 days old, the project's dependency rule.
  - **Rehearsal:** the workflow can run by hand as a rehearsal: every check and `npm publish --dry-run`, with no npm token and no GitHub Release. A manual run never publishes, even on a tag.
  - **`latest` can't move back:** a stable tag gets `latest` only for main's own version line, and a `support/X.Y` commit is checked first. Support branches merge forward into `main`, so before this, re-running a support release after that merge would have published it to `latest`.
  - **CI:** CI uses `npm ci --ignore-scripts` and the same pins, doesn't keep the checkout's token, and runs the runtime audit on this branch too.
  - **Minimatch advisory:** the moderate minimatch advisory (GHSA-g3hv-75wg-m249, through exceljs → archiver) stays open for now, tracked in #262. The only fix is minimatch 11.0.1, published 2026-10-27, under the 14-day rule. The copies exceljs uses are minimatch 3 and 5, whose callers break on 11's API. The browser build uses exceljs's prebuilt bundle, which doesn't load archiver at all.

## [1.5.0-beta.17] - 2026-10-31

### 🔧 Fixed

- **Saving a loaded view keeps its lookup display names and exact values (#181, from 1.4.6).** A saved view's `<value uiname="…" uitype="…">` attributes are kept for each value, so model-driven apps still show the names in the view's filter. Long decimals keep every digit, line breaks and tabs in attribute values are written as `&#10;`, `&#13;` and `&#9;`, and spaces in `<value>` text are kept, including in the pac CLI and Web API snippets.
- **A failed relationship load no longer crashes the tool (from 1.4.6).** When the relationship list for a new link-entity couldn't load, the tool crashed instead of showing "Error loading relationships".

### 🔧 Changed

- **Insider icon: the gold corner is bigger, deeper gold and flush with the corner.** The old stamp's right point sat inside the hexagon's edge, leaving a thin blue gap, and the light gold faded at small sizes. The stamp now fills the corner, about 1.5 times larger, in two tones of gold (`#CC8A00` and `#F2A100`) split on the same diagonal as the blue. Prerelease builds only; the release icon is unchanged.

## [1.5.0-beta.16] - 2026-10-30

### 🔧 Fixed

- **Bulk Delete jobs no longer fail with 0x80048d19 "Error identified in Payload provided by the user for Entity :''" (#224, from 1.4.5).** Dataverse rejected "Delete all", "Bulk delete (job)" and deleting more than 100 selected records whenever the query had a condition on a number, Yes/No, choice, status, money or decimal column, such as the "Active …" views. Condition values are now sent as strings, which is what the Web API's [`Object`](https://learn.microsoft.com/power-apps/developer/data-platform/webapi/reference/object) type defines.
- **Bulk deleting more than about 530 selected records works (#177 first part, from 1.4.5).** The query for selected records is built in the tool instead of being converted through a GET request with every ID in the URL.

### 🔒 Security

- **The editor ships DOMPurify 3.4.17 (from 1.4.5).** Monaco Editor bundles its own copy, which npm `overrides` can't reach, so 1.5.0-beta.15 shipped DOMPurify 3.4.15. The build now uses the npm `dompurify` package at the version `overrides` sets, and CI and release check the built bundle (`.github/scripts/check-dompurify.mjs`).

## [1.5.0-beta.15] - 2026-10-20

### 🔧 Fixed

- **"Delete all" deletes what the query on screen matches (#174, from 1.4.4).** With nothing selected, Delete all and Bulk delete (job) submit the FetchXML that produced the visible results. A quick find view's test value is included. They're unavailable ("Delete all unavailable", with the reason in its tooltip) before a run, after a failed run, or when the tree has changed in a way that matches different records, until you run the query again. Adding, removing or sorting columns in the grid doesn't block it.
- **pac CLI snippet: PowerShell's curly single quotes are doubled too (#196, from 1.4.4),** so a value like `O’Neil` can't end the string.
- **The first page gets the same recovery as later pages (#183).**
  - The first page of results was requested once, with no retry after service protection errors (#96) and no smaller page after the ToolBox's 16 MB response limit (#68). That was the common case #68 was meant for: a 5,000-row first page of a wide Entity, which failed.
  - Now a too-large first page is requested again with half the count (from Dataverse's default 5,000 when the query sets none), and later pages keep that size.
  - Saved views are retried after throttling. Their page size is Dataverse's, so it can't be made smaller.
  - Queries with `top` or `aggregate` are retried but not shrunk.
- **No write resumes after the tool's connection changed (#175).** The connection guard (#66) was checked before each batch, but not in three places:
  - the 1–3 record delete loop;
  - the waits before a throttled `$batch` or request is retried (5–30 s);
  - the older-host delete path.
  
  A retry after an in-place connection change would have run in the new environment, where the same record IDs can exist. Those records now report "Not deleted: the tool's connection changed…" (or "Not changed…" for Activate/Deactivate) instead. Workflow retries stop the same way.

## [1.5.0-beta.14] - 2026-10-19

### 🔧 Fixed

- **Picking a condition's attribute no longer crashes the tool (#217, the 1.4.3 hotfix).** The 1.5 betas had the same bug as 1.4.1 and 1.4.2: choosing a condition's attribute, changing its entity or clearing its attribute blanked the tool with "Cannot read properties of undefined (reading 'replace')".
  - A missing value is now written as empty (`operator=""`). An unfinished condition says "Choose an attribute" / "Choose an operator", and the tree shows "name (no operator)".
  - The results grid's column filter chips no longer throw when a condition's operator is cleared.
  - A new test blanks every string field of every node and runs every pure consumer (91 cases).
  - Verified in Power Platform ToolBox Desktop. Merged forward from `main` (1.4.3).

## [1.5.0-beta.13] - 2026-10-18

### 🔧 Fixed

- **pac CLI snippet: the shell no longer expands FetchXML values (#166, found by CodeQL).** The XML was wrapped in double quotes with only `"` escaped, so bash and zsh expanded values such as `$100`, `$(…)` or backticks when the snippet was pasted, and PowerShell rejected `\"`. The snippet now single-quotes the XML on a **bash / zsh** line (`'` written as `'''`) and a **PowerShell 7.3+** line (`'` written as `''`), and points to `--xmlFile` for Windows PowerShell 5.1. It uses `pac env fetch`: `pac org` was renamed `pac env` in pac 1.32, and `org` still works.

### 🏗️ Technical

- **Release branches (`RELEASING.md`).** A minor release now stabilizes on its own `release/X.Y` branch, cut from `dev` at the feature freeze, so `dev` is never frozen. Betas (`-beta.N`, `-rc.N`) are tagged there and publish to npm `beta`. A stable release merges `release/X.Y` → `main` and is tagged there (npm `latest`). Fixes go to the oldest supported branch that has the bug and merge forward (`main` → `release/*` → `dev`).
- **Supported versions (`SECURITY.md`):** the current stable release gets fixes. The previous minor gets critical and security fixes for 30 days after the next minor ships, from a `support/X.Y` branch that publishes to npm `support-X.Y`, never `latest`.
- **`release.yml` chooses the channel from the tag:** `-beta.N` / `-rc.N` → `beta` (pre-release); a stable tag on `main` → `latest`; a stable tag on `support/X.Y` → `support-X.Y` (not marked as the latest GitHub Release). Any other tag fails before publishing. CI also runs on pushes to `release/**` and `support/**`.
- **Release process: stabilizing before a stable release (`RELEASING.md`).** Each stable release has a milestone and a "Release X.Y.Z" tracking issue. Before a beta is promoted to npm `latest`, the milestone is clear, the latest beta is smoke-tested in PPTB, it soaks for 7 days without a new P0/P1 bug, and CI and the runtime audit are clean. Stabilizing happens on the release branch, so `dev` isn't frozen. The same process applies to Command Bar Studio and Dataverse Request Studio.

## [1.5.0-beta.12] - 2026-10-18

### ✨ Added

- **Saved views follow-ups (#142):**
  - **Shared personal views:** Load view shows "Shared by {owner}" (or "Shared with you"). System views show their query type or "Default view" as a second line.
  - **Write access:** before overwriting a personal view you don't own, Save view checks your access (`RetrievePrincipalAccess`). Without write access, it offers **Save a copy…**; if access can't be determined, Dataverse decides.
  - **Managed system views:** overwriting one shows a warning naming its solution. It's a warning only, not a block.
  - **Quick find views:** enter a test value for `{0}`, with an optional trailing `%`, to execute them. The value is used only in the FetchXML that runs; the tree, the editor and saved views keep `{0}`. A loaded quick find view runs as FetchXML, not by ID, because by ID it matches nothing (verified live).
  - **Set as default view** for public system views.
  - **Description:** pre-filled when you overwrite a view, and clearing it clears the view's description.
- **Docs-driven helpers (#98):**
  - **Wildcard helper** for `like` / `not-like` values: Contains (`%x%`), Begins with (`x%`), Ends with (`%x`) or a custom pattern. **Match literally** escapes `%` → `[%]`, `_` → `[_]` and `[` → `[[]`, per "Wildcard characters".
    - begins-with and ends-with warn when a typed character would act as a wildcard.
    - Stored values read back into the helper, and switching operators keeps the text.
    - The Query Advisor's leading-wildcard advice ignores escaped characters, and now also appears in the results-grid column filter.
  - **Total record count:** with *Return total record count*, the info bar shows "Rows: 50 of 1,234 total", or "5,000+ total" (500+ on elastic entities) when the limit is exceeded. **Count all {entity} records (unfiltered snapshot)** calls `RetrieveTotalRecordCount` and says plainly that it ignores the query's filters.
  - **Hierarchy picker:** under / not-under / above / eq-or-under / eq-or-above on the primary key pick a record by name (`startswith` search, so no leading wildcard). The record's name is resolved back from its ID, and **Enter an ID instead** gives a GUID field with validation. The hint names the hierarchical relationship and the 100-level limit.
  - **GUID values:** Lookup, Customer, Owner and Uniqueidentifier condition values that aren't GUIDs are flagged. Verified live: Dataverse rejects them with 0x80040203.
  - **Undocumented settings:** "UTC offset (undocumented)" shows only when the query sets it, and the condition aggregate leftover reads "Aggregate (undocumented)".

### 🔧 Fixed

- **Record actions use the current selection after the results refresh (#158).** Previously, after a refresh (re-running the query, or the automatic refresh after Delete, Activate or Run workflow), the grid showed nothing selected, but the command bar kept the previous selection. Its actions stayed enabled and ran on the previously selected records. The command bar now clears its selection with the grid's.

### 🏗️ Technical

- **Release process (`RELEASING.md`):** `main` holds the current stable release (npm `latest`); betas are tagged on `dev` (npm `beta`, GitHub pre-release); hotfixes branch from `main` and merge back into `dev`. PRs add CHANGELOG entries under `[Unreleased]` and don't change the version, which is set when a release is cut. The same process applies to Command Bar Studio and Dataverse Request Studio.
- **`release.yml` refuses a stable tag whose commit isn't on `main`,** so a stray tag on `dev` can't replace npm `latest`. Beta tags (`-beta.N`) are allowed from `dev`.

## [1.5.0-beta.11] - 2026-10-17

### ✨ Added

- **Activate and Deactivate work, driven by metadata (#143, verified live on temporary records).**
  - **Simple entities** (Account, Contact…): the state's default status reason is applied.
  - **Multi-state entities** (Lead, activities, custom state models): you pick the status reason, grouped by state. When the entity enforces status-reason transitions, only targets allowed from every selected record's current status are offered.
  - **Lead:** Deactivate defaults to Disqualified. Choosing Qualified warns that this doesn't run QualifyLead; Dataverse accepts the plain update.
  - **Opportunity, Case, Quote, Order, Invoice and Contract** close through their own messages (WinOpportunity / LoseOpportunity, CloseIncident, WinQuote, FulfillSalesOrder…). For these the buttons are disabled, with a tooltip naming the documented action. Proper dialogs are tracked in #149.
  - **Also disabled, with a reason:** entities with no state, results with one-to-many joins, and missing Write privilege. The Write privilege name comes from metadata, e.g. `prvWriteActivity` for activities.
  - **How it runs:** a PATCH of `statecode` + `statuscode`, sent through `$batch` in chunks of 25, with per-record errors, throttle retry, progress and the close warning. The query runs again afterwards.
- **Confirmations name the environment and the scope (#69, Marketplace policy).** Delete, Bulk delete, Run workflow, Save view and Activate/Deactivate show:
  - the environment name, type and URL, with a warning for **Production**;
  - the entity's display and logical name;
  - the exact scope. A Bulk delete with no selection says "Every record the query matches" and never claims a total it doesn't know.

  **Type-to-confirm:** on Production, for more than 100 records, or when the total is unknown, you type the entity's logical name before the action enables.

### 🔧 Fixed

- **Bulk delete no longer shows a stray horizontal scrollbar (#152).** The "Danger zone" warning was 1px wider than the dialog, a grid item's default `min-width`. Its title now reads "Bulk delete all matching {entity}" or "Bulk delete N records".

### 🔧 Changed

- **Sentence case** in the delete, bulk delete, workflow and save view dialogs and the results command bar, completing the sweep from beta.10: Delete record, Run workflow, Save and publish, Personal view, Bulk delete (job), Delete all, Retrieve all stopped.

### 🏗️ Technical

- New `model/recordState.ts` (state planning from metadata, transition intersection, close-message entities) and `shared/components/TargetScope.tsx` with `targetScopeRules.ts`, all with tests.
- The `$batch` runner in `batchDelete.ts` is shared by delete and the state update.

## [1.5.0-beta.10] - 2026-10-17

### ✨ Added

- **Collapsible query scope section (#25).** It collapses to one line, "**Account** · View: Active accounts · Contoso Core", with **New** always visible. The collapsed state is remembered.
- **The publisher and solution selection is remembered per environment (#25),** keyed by environment URL in the ToolBox settings. It's restored once the lists load; publishers or solutions that no longer exist are dropped.
- **Right-click a tree row (#24).** Right-click, Shift+F10 or the context-menu key opens the row's Add items, a divider, then **Delete** in red. The root entity has no Delete.

### 🔧 Changed

- **Tree (#24, #25):**
  - The Add menus are reordered, renamed and given the tree's icons: All attributes, **Select attributes…** (now second), **Blank attribute**, Order by, Filter, Link-entity.
  - Deleting a node with items inside asks first: "Delete filter (and)? This also deletes the 2 items inside it."
  - Rows with nothing inside have no chevron.
  - A link-entity that can return attributes but has none shows "(no attributes)".
  - A link-entity without an alias is labelled by its lookup, e.g. "contact via primarycontactid (outer)". The lookup is `to` for N:1 and `from` for 1:N.
- **Relationship picker (#25):** each option has two lines, the related entity, then "via {lookup} ({logical}) · {schema name}". The groups are Many-to-one, One-to-many and Many-to-many, search matches any part, and the list is wide enough that options stay on two lines.
- **Publishers and solutions (#25)** show two lines: name, then `uniquename · vX` for solutions and `uniquename · prefix` for publishers. The empty states are worded consistently.
- **Sentence case and "…" across the UI,** matching Dataverse Request Studio and Command Bar Studio. For example: Load view, System views, Entity source, All entities, Advanced Find only, Use logical names, Editor mode, Parse to tree, Send to tool, Save as….

### 🏗️ Technical

- New `model/scopeSelection.ts`, `model/treeLabels.ts` and `model/relationshipOptions.ts`, and the `useRememberedScope` hook, with tests.

## [1.5.0-beta.9] - 2026-10-17

### 🏗️ Technical

- **monaco-editor 0.54 → 0.57 (#145)** clears the moderate `dompurify` advisories.
  - `@monaco-editor/react` stays at 4.7.0, because 4.8 is still a prerelease. An ambient type declaration maps its `editor.api` import to Monaco 0.57's `monaco-editor/editor` entry.
  - **Smaller bundle:** Monaco loads only the editor core, its features and the languages FXS shows (XML, C#, JavaScript, shell and SQL), using the tree-shakeable entry points added in Monaco 0.56. With the full 0.57 entry, the package would have exceeded its size budget. Now it's 13 files instead of 98, and slightly smaller overall.
  - **No worker console errors:** the editor worker runs on the main thread from the start, as before (PPTB's CSP blocks `blob:` workers), without the errors Monaco 0.57 would log first.
  - **Remaining audit findings:** two low `dompurify` advisories (fixed in 3.4.16). Monaco bundles its own copy and doesn't use the affected `IN_PLACE` mode.
- **`uuid` for exceljs pinned to 11.1.1 with an npm override (#145, GHSA-w5hq-g745-h8pq).** The browser build of exceljs bundles its own uuid and only calls `v4()`, so the advisory never applied to the tool.
- **A round-trip test for local Excel export:** headers, typed values, formats, dates, labels, the "both" (Raw) columns, the frozen header and auto-filter.

## [1.5.0-beta.8] - 2026-10-17

### ✨ Added

- **Query Advisor (#97).** Before you run a query, FetchXML Studio flags the performance anti-patterns Microsoft Learn documents, as notes in Validate, Parse to Tree and the property panel. **Advice never blocks Execute.** It covers:
  - leading wildcards in `like` / `begins-with` values, and `ends-with`;
  - `<all-attributes />` or no attributes selected;
  - sorting by a link-entity's attributes, which is slower and can lose the paging cookie;
  - `distinct` without an order;
  - simple paging past 50,000 records;
  - aggregate queries with no filter (the 50,000-record aggregate limit);
  - the legacy `no-lock`.
- **Query limits, verified live (#97):**
  - **More than 15 joined link-entities** blocks Execute (0x8004430D). Link-entities inside filters don't count.
  - **More than 500 conditions** blocks Execute (0x8004430C). Microsoft Learn says conditions and link-entities count together, but live, only conditions count: 500 conditions plus a link-entity run.
  - **URL-encoded FetchXML over 32,768 characters** gets a warning with "Execute anyway". Live, about 44,500 characters failed with HTTP 414, but the exact limit depends on the URL.

### 🏗️ Technical

- New `model/queryAdvisor.ts`, called from `validateQueryRules`, with 91 table-driven tests. Every advice case is also checked to block nothing.
- The condition Operator and Value fields, the aggregate and distinct options and the order Attribute field now show their advice notes, through the existing `findingFor`.

## [1.5.0-beta.7] - 2026-10-17

### 🔧 Fixed

- **Load View labels querytype 2048 as "Other"** (`SavedQueryTypeOther`). It used to read "Template", a label that belongs to the template types (#144).
- **PPTB events no longer log their payloads to the console (#71).** Connection events carry environment details. Event names are logged only when debug logging is on.

### 🏗️ Technical

- **Safe OData literals (#81).** Every value placed inside a single-quoted OData string literal now has its quotes doubled (`odataString`). That covers entity and attribute names in metadata queries, solution unique names, and the workflow and view filters. A value can no longer end the literal early.
- **The duplicate LayoutXML helpers are removed from `pptbClient.ts` (#81).** They were unused; `model/layoutxml.ts` is the only implementation.

## [1.5.0-beta.6] - 2026-10-17

### 🔧 Fixed

- **Column headers for one-to-many link-entities name the related entity (verified live).**
  - A 1:N link-entity's column read "Full Name (Account)": the header used the parent's primary key, which is the link's `to` attribute.
  - It now reads "Full Name (Contact)". The entity's display name comes from the cached entity lists, so it's there before the entity has been opened.
  - N:1 columns are unchanged and still name the lookup ("Full Name (Primary Contact)").

## [1.5.0-beta.5] - 2026-10-17

### 🏗️ Technical

- **Browser dev harness against a live org: `npm run dev:harness` (#78), modelled on Command Bar Studio #44.**
  - **What it runs:** the real UI, in a browser, against the Dataverse org in `DATAVERSE_URL`.
  - **How requests flow:**
    - A stub of the PPTB host makes requests the same way PPTB 1.2.7 does: the same entity-set names, `execute()` encoding, Prefer headers and error text, plus optional `CallerObjectId` impersonation.
    - A localhost-only Vite proxy attaches an Azure CLI token on the server side. The token is kept in memory only and is never logged or sent to the browser.
    - The proxy only accepts requests from localhost with a harness header, and forwards only to the org's Web API over https.
  - **Not shipped:** the harness is dev-only. The production build is byte-identical without it, and it isn't in the package. See `dev/README.md`.
- **Dev tooling updated, clearing every high npm audit finding (#77):**
  - versions: vite 7.3.6, @vitejs/plugin-react 5.2.0, typescript-eslint 8.71.0, eslint 9.39.5, plus transitive fixes (rollup, postcss and others);
  - audit: 25 findings (17 high) → 4 moderate, 0 high;
  - every changed package was published at least two weeks ago;
  - no runtime dependencies changed.
  - **Not bumped:** monaco-editor 0.57. Its `exports` map breaks `@monaco-editor/react` 4.7's types, so it needs its own change.

## [1.5.0-beta.4] - 2026-10-17

### ⚠️ Requires Power Platform ToolBox 1.2.7

- **PPTB 1.2.7 is now required (#82).**
  - `@pptb/types` is 1.2.7.
  - `features.connections: 1`, and `minAPI` is 1.2.7 (it was 1.2.2).
  - Older hosts and `1.2.7-dev` Insider builds show the tool as unsupported.

### ✨ Added

- **Changing the tool's connection in place resets everything that came from the old environment (#66).**
  - The metadata cache, entity lists, publishers and solutions, privileges, WhoAmI, results and the loaded view are all cleared, and the UI reloads for the new connection. The query is kept.
  - A notification says what happened.
  - Token refreshes and edits to other connections reset nothing. Deleting another connection no longer marks the tool as disconnected.
  - Workflow runs and multi-record deletes stop if the connection changes partway through.
- **The ToolBox warns before closing while work is running (#70):** Retrieve All, deletes, workflow runs and Save view (`preventClose`).
- **Record links open in the connection's browser profile (#70).** This covers Open record and the bulk delete job link (`openInConnectionBrowser`).

### 🔧 Fixed

- **Deleting records uses the entity's metadata entity set name (#61).** This fixes entities whose entity set name the host guesses wrongly.
  - Multi-record deletes are sent as real OData `$batch` requests of 25 (`executeBatch`).
  - Errors are reported per record: a batch Dataverse rejects is retried one record at a time, so one failure doesn't fail the rest.
- **Clipboard writes try the ToolBox first (#70),** then the browser clipboard. That applies to copying results, record URLs, FetchXML and code.

### 🏗️ Technical

- New `api/host.ts` adapter. Every host API is feature-detected, with a fallback.
- New `api/batchDelete.ts` and `shared/hooks/connectionIdentity.ts`.
- `metadataCache.clear()` now clears every cache, with a generation guard so requests still running for the old connection can't refill it.

## [1.5.0-beta.3] - 2026-10-17

### ✨ Added

- **Dataverse errors explain what to do (#96).** For documented error codes, the error bar, paging notices, export, delete, bulk delete, workflow and Save view messages start with what to do. Dataverse's own message follows after "Details:". Undocumented codes are shown unchanged. Covered:
  - service protection limits (429, 0x80072322/21/26);
  - the 50,000-record aggregate limit (0x8004E023);
  - the quick find record limit;
  - more than 500 conditions or 15 link-entities;
  - query throttling and timeouts caused by leading wildcards, calculated attributes or other anti-patterns;
  - aggregate mistakes;
  - invalid condition values;
  - missing attributes or entities;
  - entity set names Web API doesn't recognise;
  - records not found;
  - missing privileges.
- **Throttling back-off (#96).** When Dataverse service protection limits are hit, deletes, workflow runs and page loads wait and retry: per `Retry-After` when it's given, otherwise 2, 4 and 8 seconds. Each wait is capped at 60 seconds, with at most 3 retries.
- **Pages over Power Platform ToolBox's 16 MB response limit (#68).**
  - **Load more and Retrieve All:** the page is requested again at half the size, at most three times and never below 100 rows. The pages that follow keep the smaller size.
  - **The first page and saved views:** the error explains how to make the response smaller (fewer attributes, or a smaller `count`), and nothing is retried.

### 🔧 Changed

- **Fewer startup calls and a quiet console (#71).**
  - WhoAmI and each privilege check are sent once per connection, and concurrent callers share one request.
  - Raw query results, privilege responses, payloads and routine status no longer go to the console. They're behind the debug flags (`src/shared/utils/debug.ts`), which are now all off by default.
  - The Electron IPC prefix is removed from errors shown to users.

### 🏗️ Technical

- New modules, each with tests:
  - `api/dataverseErrors.ts`: reads the PPTB 1.2.7 host's error formats and maps documented codes to Microsoft Learn;
  - `api/throttleRetry.ts`;
  - `api/sessionCache.ts`: `resetDataverseSessionCache()`, to be called on a connection change (#66);
  - `api/pageRecovery.ts`.

## [1.5.0-beta.2] - 2026-10-17

### 📝 Documentation

- **README: "What this tool changes" (#69, Marketplace policy).** Lists every operation that writes to Dataverse: Delete, Bulk Delete, Run workflow, and saving personal and system views. For each it says when it runs, what it does and which privilege it needs. It also lists what doesn't write: both exports and the locally stored settings.
  - It states plainly that Delete with no rows selected submits a Bulk Delete job for every record the query matches, not just the loaded rows.

## [1.5.0-beta.1] - 2026-10-17

### 🔧 Fixed

- **Cross-apply columns stay filled when they're filtered (#91 follow-up, verified live).**
  - A `matchfirstrowusingcrossapply` link-entity normally returns its attributes by schema name (`FullName`).
  - A condition with `entityname` targeting that link-entity, such as a column filter from the grid, makes Dataverse join it normally. It then returns `mc.fullname` instead.
  - The grid now uses whichever key Dataverse returned, including for cross-apply `<all-attributes />`, so a filtered cross-apply column no longer shows as empty.
- **Two cross-apply queries Dataverse rejects are now flagged before they run (verified live 2026-10-17).**
  - An order inside a `matchfirstrowusingcrossapply` link-entity (0x80041121). Order from the entity with `entityname` instead; that works.
  - An aliased attribute in one, which fails with a generic SQL error (0x80044150) unless a condition with `entityname` targets the link-entity. With such a condition the alias works, so that case isn't flagged.
## [1.4.6] - 2026-10-31

Hotfix for 1.4.5: saved views keep their lookup display names and exact values, and a failed relationship load no longer crashes the tool.

### 🔧 Fixed

- **Saving a loaded view keeps its lookup display names and exact values (#181).**
  - A saved view's `<value uiname="Contoso" uitype="account">{id}</value>` lost `uiname` and `uitype` when the query went through the tree. Loading a view and saving it again stripped the names model-driven apps show in the view's filter. They're kept now, for each value; changing or removing a value drops only its own.
  - Long decimals kept only 10 decimal places (`0.12345678901234` became `0.123456789`). Every digit is kept now.
  - Line breaks and tabs in an attribute value turned into spaces. They're written as `&#10;`, `&#13;` and `&#9;` now.
  - Spaces in `<value>` text were trimmed, including in the pac CLI and Web API snippets. They're kept now.
- **A failed relationship load no longer crashes the tool (found testing #201).** When the relationship list for a new link-entity couldn't load (a missing privilege, throttling, the network), the tool crashed instead of showing "Error loading relationships".

### 🏗️ Technical

- `ConditionNode.valueAttributes` keeps each `<value>` element's own attributes; `compactFetchXml()` makes the one-line FetchXML for pac and the Web API without touching `<value>` text.
- `fetchxmlRoundTrip.test.ts` and `fetchxmlCodeGenerators.test.ts` cover each case.

## [1.4.5] - 2026-10-30

Hotfix for 1.4.4: Bulk Delete jobs are accepted again, and the editor ships a current DOMPurify.

### 🔧 Fixed

- **Bulk Delete jobs no longer fail with 0x80048d19 "Error identified in Payload provided by the user for Entity :''" (#224).**
  - "Delete all", "Bulk delete (job)" and deleting more than 100 selected records submit a `BulkDelete` job. Dataverse rejected the job whenever the query had a condition on a number, Yes/No, choice, status, money or decimal column, such as the common "Active …" views.
  - The cause: the query sent with the job had those condition values as JSON numbers and booleans. The Web API's [`Object`](https://learn.microsoft.com/power-apps/developer/data-platform/webapi/reference/object) type, used for condition values, defines `Value` as a string.
  - Every condition value is now sent as a string, with its type unchanged. Checked live for whole numbers, Yes/No, decimals, `in` lists, dates, lookups and conditions on related tables.
- **Bulk deleting more than about 530 selected records works (#177, first part).** The job's query was converted from FetchXML by a GET request with every record ID in the URL, which went over the URL length limit. The query for selected records is now built in the tool, so the number of IDs no longer matters. (The second part of #177, about the fallback without the Bulk Delete privilege, is planned for 1.6.)

### 🔒 Security

- **The editor ships DOMPurify 3.4.17.** Monaco Editor bundles its own copy of DOMPurify, which npm `overrides` can't reach, so 1.4.4 shipped DOMPurify 3.1.7. The build now uses the npm `dompurify` package in its place, at the version `overrides` sets (3.4.17: GHSA-cg2g-xh64-v4q7, GHSA-mrv2-3pqr-j5jr, GHSA-c6gr-qvv4-5v3f). Same approach as Command Bar Studio 0.6.2 and Dataverse Request Studio.

### 🏗️ Technical

- `bulkDeleteQuery.ts`: `withStringConditionValues` (string condition values for converted queries) and `selectedRecordsQuery` (the selected-records query, built locally), with tests.
- `vite.config.ts`: the `monacoDompurify()` plugin resolves Monaco's DOMPurify import to the npm package.
- CI and release check the built bundle's DOMPurify version (`.github/scripts/check-dompurify.mjs`) and fail on a mismatch.

## [1.4.4] - 2026-10-19

Hotfix for 1.4.3: record actions act only on what you see, and the pac CLI snippet is quoted safely.

### 🔧 Fixed

- **"Delete all" deletes what the query on screen matches (#174).**
  - With nothing selected, "Delete all" and "Bulk delete (job)" submit a Bulk Delete job for a query. They used the query tree as it was at that moment. If you edited a filter in the left pane after running the query, the grid kept showing the old rows, but the job would delete what the edited query matched. It also worked before anything had run.
  - Now these actions submit the query that produced the results on screen. They're unavailable, with "Delete all unavailable" explaining why, until you run the query again whenever the tree has changed in a way that matches different records.
  - Changes you make in the results grid don't block it: adding or removing columns, adding related columns and sorting keep the same records, and column filters re-run the query.
  - Deleting selected records is unchanged.
- **Record actions use the current selection after more results load (#158, backported from 1.5).** When the next page loaded (scrolling, or Retrieve All), the grid cleared its selection, but Delete, Activate and Run workflow still had the previous record IDs. They now clear together.
- **The pac CLI snippet no longer lets the shell expand FetchXML values (#166, #196).**
  - It used to wrap the XML in double quotes, so bash and zsh expanded `$100`, `$(…)` or backticks, and PowerShell rejected `\"`.
  - It now single-quotes the XML, on a **bash / zsh** line and a **PowerShell 7.3+** line.
  - PowerShell's curly single quotes (`‘’‚‛`) are doubled too, so a value like `O’Neil` can't end the string.
  - It uses `pac env fetch`: pac 1.32 renamed `pac org` to `pac env`, and `pac org` still works. It points to `--xmlFile` for Windows PowerShell 5.1.

### 🏗️ Technical

- **Tests:**
  - `deleteScope.test.ts`: 16 scenarios of which edits change the records "Delete all" would delete.
  - `fetchxmlCodeGenerators.test.ts`: the pac snippet, with the quoted XML run through a real POSIX shell and PowerShell when available, including curly-quote injection attempts.

## [1.4.3] - 2026-10-19

Hotfix for 1.4.1 and 1.4.2.

### 🔧 Fixed

- **Picking a condition's attribute no longer crashes the tool.** In 1.4.1 and 1.4.2, choosing an attribute for a condition blanked the whole tool with "Cannot read properties of undefined (reading 'replace')". Changing a condition's entity or clearing its attribute did the same.
  - **Cause:** picking an attribute rightly clears the operator, because the new attribute's type may not support it, and changing the entity clears the attribute. The FetchXML serializer, which runs on every change for the preview, escaped those cleared values without checking for them.
  - **Fix:** a missing value is now written as empty (`operator=""`), so the preview shows the condition as unfinished, and its editor still asks for the attribute and operator.
  - Reproduced and verified in Power Platform ToolBox Desktop against a live environment.
- **An unfinished condition says what's missing.** It reads "Choose an attribute" or "Choose an operator", where it used to say "The 'undefined' operator needs a value". The tree shows it as "name (no operator)" instead of "name undefined".
- **Results grid:** the column filter chips no longer throw when a filter condition's operator has been cleared in Properties.

### 🏗️ Technical

- **New test:** every string field of every node in a rich query is blanked (undefined and empty), one at a time. Each variant then goes through the serializer, the query rules, the column and filter helpers, a re-parse and every code generator: 91 cases.

## [1.4.2] - 2026-10-17

The v1.4.2 milestone: the features other users asked for, a results grid that works from the query, saved views that behave as documented, operators that follow the docs, and the CI/CD and release setup shared with Command Bar Studio and Dataverse Request Studio. It was iterated through `1.4.2-beta.1` to `1.4.2-beta.7` (detailed below). Behaviour follows Microsoft Learn and the live operator matrix. Valid FetchXML is never refused, and a Dataverse error is shown as it is.

### ✨ Added

- **Copy results to the clipboard (#50).**
  - Right-click a cell to copy its value, its raw value (GUID, number, ISO date or option value), the row, the selected rows or the column.
  - **Ctrl+C** copies the selected rows, or the focused cell.
  - The command bar's **Copy** menu copies the selected or all loaded rows, as shown or raw.
  - Rows copy as tab-separated values with headers, so they paste into Excel as cells.
- **Column filters that write FetchXML (#23).**
  - Clicking a column header opens a menu: **Sort**, **Filter by…** and **Clear filter**. Shift+click still adds the column to a multi-column sort.
  - **Filter by…** uses the condition editor's operators and value pickers, adds a `<condition>` and runs the query again, so the filter covers every record.
  - Active filters show as removable tags above the grid.
  - Column filters are kept in their own `<filter type="and">`, apart from the conditions you built. Link-entity columns use `entityname`.
- **Quick search over the loaded rows (#23).** It filters the loaded rows as you type, in any column, using the values as shown, and highlights matches.
- **Operator help (#95).** The Operator info popover explains the selected operator and links to its doc page: the hierarchy operators, the hierarchy security operators, Contains Values and Equals User Language.

### 🔧 Fixed

- **Results grid columns come from the query (#91).** They used to come from the first row, which Dataverse returns without its null values.
  - Lookups that are empty in row 1 now show their values.
  - `<all-attributes />` columns from every loaded page are shown.
  - `matchfirstrowusingcrossapply` columns appear and can be sorted and filtered.
  - The local Excel export has exactly the grid's columns.
- **Saved views (#93).**
  - An unmodified loaded view runs by its view ID, so Retrieve All pages through it.
  - Personal views shared with you appear in Load View.
  - Every type of view is listed, each labelled.
  - Saved layoutxml uses the documented `jump`, `object` and row `id`.
  - System views are checked with `ValidateSavedQuery`, and views that aren't customizable can't be overwritten.
  - **Save and Publish** publishes the view's entity, the documented `PublishXml` form. The `<savedqueries>` node it used to send isn't in the publish request schema. This also publishes any other pending customizations of that entity (#93 h).
  - Load View reports views it can't load or had to change.
- **Operators per attribute type (#95).** Memo attributes gain Equals, Not Equals, In and Not In, as do choices (multi-select), which use the option picker. All are documented, verified live, or both. No operator was removed.
- **Tree (#24, #25).**
  - Selecting a node no longer scrolls the tree to the bottom.
  - A node added from an Add menu is selected and scrolled into view.
- **Header sort for aggregate and aliased link-entity columns (#92)** was confirmed fixed by #114, and is now covered by tests.

### 🏗️ Technical

- **CI/CD and releases (#130).**
  - CI runs typecheck, lint, tests, `pptb-validate`, the build and a package-contents check on every PR and on pushes to `dev`/`main`.
  - Releases come from `v*` tags: npm trusted publishing with provenance, and GitHub Releases with generated notes (see `RELEASING.md`).
  - Prettier config, `.gitattributes` (LF), `engines.node >=22`.
- **Security (#77).** `tmp` was updated to 0.2.7, which clears the high-severity runtime `npm audit` finding.
- **Tests.** 637 tests, up from 507. New suites:
  - copy (`copyResults`);
  - column filters (`columnFilters`);
  - search highlighting;
  - the operator matrix;
  - grid columns (`resultColumns`);
  - saved views (`savedViews`) and layoutxml.

## [1.4.2-beta.7] - 2026-10-17

### 🏗️ Technical

- **The shared CI/CD and release standard, same as Command Bar Studio and Dataverse Request Studio (#130).**
  - **CI** (`ci.yml`) runs on every PR and on pushes to `dev`/`main`: typecheck, lint, tests, `pptb-validate`, the build, then `check-pack.mjs`. That last step checks the package contains the required files (including `pptb.config.json` and `dist/icons/icon.svg`), contains no `src/`, `.map` or `.github/` files, and stays within a size budget of 3 MB packed / 10 MB unpacked.
  - **Releases** (`release.yml`) come from `v*` tags:
    - the tag must match `package.json`;
    - npm publishing uses trusted publishing with provenance, and `-beta.N` versions go to the `beta` dist-tag;
    - the GitHub Release has generated notes, and betas are marked as pre-releases.
    - See `RELEASING.md`.
  - **Repository tooling:**
    - Added Prettier (`.prettierrc`, `format`/`format:check`), `.gitattributes` (LF), a `typecheck` script (`tsc -b`) and `engines.node >=22`.
    - Removed the `coverage` and `finalize-package` scripts and `@vitest/coverage-v8`.
    - Shorter PR template; the issue forms are trimmed to Bug and Feature.
- **`tmp` updated to 0.2.7 in the lockfile, which clears the high-severity runtime `npm audit` finding (#77).** It wasn't exploitable in the tool: exceljs's browser build doesn't include tmp. The minimatch and brace-expansion findings were already fixed.

## [1.4.2-beta.6] - 2026-10-17

### 🔧 Fixed

- **Saved views (#93).**
  - **An unmodified loaded view runs by its view ID again**, so Retrieve All pages through it with `@odata.nextLink`. The stored FetchXML is now compared in the tree's generated form, so default attributes such as `descending="false"` no longer cause a mismatch. The comparison is exact; it used to strip whitespace, which hid edits inside attribute values.
  - **Personal views shared with you appear in Load View.** Before, only views owned by you or your teams were listed. Dataverse applies access rights when reading `userquery`, per Saved queries on Microsoft Learn.
  - **Load View lists every type of view**, each labelled. Public views come first (default on top), then Advanced find, Associated, Quick find, Lookup and the others. Overwriting keeps the view's query type; Save As creates a public view.
  - **Saved layoutxml now follows the documented form.**
    - `object` (the entity type code) and the row `id` (the primary key) come from metadata.
    - `jump` is the primary name attribute; it used to be the first column, which could be a lookup.
    - A loaded view keeps its own `jump` and `imageproviderfunctionname`.
    - A query without a column layout gets one generated, instead of an empty layoutxml.
    - Attribute values are escaped.
  - **Save View dialog:**
    - High and critical performance messages show as errors (saving still isn't blocked).
    - A validation call that fails now says so, instead of showing "0 validation messages".
    - "FetchXML is valid" now reads "No performance issues found".
  - **System views that aren't customizable** (`iscustomizable` false) can't be overwritten: the dialog explains this and points to Save As.
  - **Load View reports problems:** an error when a view's FetchXML can't be loaded (it used to fail silently), and a warning listing what the tree had to change.

### 🏗️ Technical

- System views are checked with `ValidateSavedQuery` before they're saved. It's bound to the `savedqueries` collection (`savedqueries/Microsoft.Dynamics.CRM.ValidateSavedQuery`, per the Web API reference); it used to be called unbound, and in fact was never called. A rejection shows in the existing Save failed bar. There's no `userquery` binding, so personal views aren't validated this way.
- New `model/savedViews.ts` (`isUnmodifiedView`, query type labels and order, managed property reading, Load View notices) and `buildViewLayoutXml` in `layoutxml.ts`, with tests.

## [1.4.2-beta.5] - 2026-10-17

### 🔧 Fixed

- **Grid columns come from the query, not from the first row (#91).** Dataverse leaves null values out of each row, so columns used to depend on which values row 1 happened to have.
  - **Lookups:** a lookup that's empty in the first row no longer shows "—" in every row. Raw mode, "both" mode and Copy raw value work too, because the column is keyed `_name_value` from metadata.
  - **Empty attributes:** every attribute in the query is a column, even when no loaded row has a value.
  - **All attributes:** `<all-attributes />`, and a root entity without attribute elements, show every attribute that has a value in any loaded row, including link-entity all-attributes. Later pages add new columns at the end, and existing columns never move.
  - **Cross-apply:** `matchfirstrowusingcrossapply` columns, which Dataverse returns by schema name, now appear, and can be sorted, filtered and removed.
  - **Exists and in:** attributes inside `exists`/`in` link-entities are never grid columns. Those link types return no columns.
  - **Excel export:** local Excel export has exactly the grid's columns, in the grid's order. It no longer adds the primary key on its own.

### 🏗️ Technical

- New `model/resultColumns.ts` (`resultColumns`, `orderByLayout`), with tests. The grid and the local Excel export both use it.
  - `QueryResult` carries the query that ran instead of a precomputed `columns` list.
  - `resolveColumn` maps cross-apply schema-name keys back to their attribute.
- #92 (header sort writing invalid orders) was already fixed by #114. New tests cover aggregate link-entity columns, an aggregate attribute without an alias, and sorting a root lookup from its `_name_value` column.

## [1.4.2-beta.4] - 2026-10-17

### 🔧 Fixed

- **Operators now follow the docs for every attribute type (#95).**
  - Multi-line text (Memo) attributes offer Equals, Not Equals, In and Not In. The operators reference covers them under "String", and they passed the live operator matrix.
  - Choices (multi-select) attributes offer Equals, Not Equals, In and Not In, as listed in the choices doc, alongside Contains Values / Does Not Contain Values. Equals and Not Equals use the option picker.
  - The Operator info popover explains the operator you picked, with a link to its page:
    - the hierarchy operators: primary key of a hierarchical entity only, up to 100 levels;
    - the hierarchy security operators: Hierarchy Depth;
    - Contains Values: full-text indexing, so new records can take a few seconds to match;
    - Equals User Language.

### 🏗️ Technical

- `operators.matrix.test.ts` asserts the operator list for 28 attribute cases. Each row cites the operators reference, the choices doc or the hierarchy doc, or the #87 live matrix.
  - Operators are only ever added on that evidence, never removed.
  - Kept on purpose: user and team operators on user lookups and Uniqueidentifier, because they're verified live.
  - Not offered: Equals Business on Owner (accepted, but it can never match).

## [1.4.2-beta.3] - 2026-10-17

### ✨ Added

- **Column filters that write FetchXML (#23).**
  - Clicking a column header opens a menu: Sort (A to Z / Z to A; smallest to largest for numbers; oldest to newest for dates), **Filter by…**, and **Clear filter** when the column is filtered. Shift+click still adds the column to a multi-column sort.
  - **Filter by…** opens the property panel's condition editor for that column: operators and values from the attribute's metadata.
  - **Apply** adds a `<condition>` to the query and runs it again, so the filter covers every record.
  - Filtered columns show a filter icon. Active filters show as tags above the grid ("Annual Revenue greater than 200000"; choice values by label). Dismiss a tag, or use **Clear all**, to remove filters and run the query again.
- **Quick search over the loaded rows (#23).**
  - The search box above the grid filters the loaded rows as you type, matching any column's value as shown, with matches highlighted.
  - The info bar shows how many loaded rows match.
  - The Copy menu's "All loaded rows" becomes "All matching rows".
  - Rows the search hides are deselected, and scrolling doesn't load more pages while searching.

### 🔧 Changed

- **Clicking a column header opens the header menu instead of sorting straight away.** Sort is the menu's first item. Shift+click still sorts directly.

### 🏗️ Technical

- New `model/columnFilters.ts`, with tests. Column filters live in their own `<filter type="and">`:
  - FetchXML allows one `<filter>` per entity, so the group nests inside the root filter. With no root filter, the group becomes the root filter.
  - An `or` root filter is wrapped in an `and` filter, and unwrapped again when the last column filter is removed. The store keeps the wrapper's ID (`columnFilterWrapperId`), so an `and` filter the user wrote is never unwrapped.
  - Link-entity columns use `entityname` (the alias, or the link-entity's name), per "Filters on link-entity" on Microsoft Learn.
- The builder store tracks the group in `columnFilterId`, with actions `ADD_COLUMN_FILTER`, `REMOVE_COLUMN_FILTER` and `CLEAR_COLUMN_FILTERS`.
  - A FetchXML load (editor sync) relocates the group by position when its conditions match.
  - Loading a view, changing the entity or starting a new query drops the group.
- AppShell runs the query once the filter change has committed.
- `ConditionEditor` takes a `columnFilter` option: the column fixes the attribute, so the Entity, Attribute and Compare-to fields are hidden.
- Search highlighting reads the search text from a context (`SearchHighlightContext`), so typing doesn't rebuild the grid's columns. The text cell renderers wrap their text in `HighlightText`.

## [1.4.2-beta.2] - 2026-10-17

### ✨ Added

- **Copy results to the clipboard (#50).**
  - **Right-click a cell** for: Copy value; Copy raw value (GUID, number, ISO date, option value or true/false, when it differs from what's shown); Copy row; Copy selected rows; Copy column. Copy column gives one value per line, e.g. to paste into an `in` condition.
  - **Ctrl+C** copies the selected rows, or the focused cell when no rows are selected. Text you've highlighted copies as usual.
  - The command bar's new **Copy** menu copies the selected rows or all loaded rows, with values **as shown** or **raw** (GUIDs, numbers, ISO dates).
  - Rows copy as tab-separated values with the grid's headers, in the grid's column order, so they paste into Excel as cells. Values with tabs, line breaks or quotes are quoted the way Excel writes them.
  - A toast confirms what was copied, or says the clipboard couldn't be written.

### 🏗️ Technical

- New `copyResults.ts` (TSV building, value text, clipboard write with a fallback to `toolboxAPI.utils.copyToClipboard`), with tests.
- `ResultsGrid` is now a `forwardRef` exposing `copyRows(scope, mode)`; `PreviewTabs` connects it to the command bar's Copy menu.
- The cell menu is a single controlled Fluent `Menu`, positioned at the mouse. When opened with the keyboard's context menu key, it's positioned at the cell.

## [1.4.2-beta.1] - 2026-10-17

### 🔧 Fixed

- **Selecting a node in the tree jumped to the bottom (#25).** After every selection, the tree scrolled to its *last* item, assuming the selected node was always the newest one. It now scrolls to the selected node, only within the tree, and only when the node is off-screen. Selecting a visible node no longer moves the tree.
- **A node added from the Add menu wasn't selected (#24).**
  - The builder selected the new attribute, order, filter or link-entity, but the menu click also reached the tree row behind it, which selected the row again.
  - The new node is now selected, its properties open, and the tree scrolls to it.

### 🏗️ Technical

- `TreeView.tsx`:
  - the scroll targets `[data-fui-tree-item-value=<node id>]` inside the tree container, with `block: "nearest"`, and its timer is cleared on the next selection;
  - the Add menus' `MenuPopover`s stop click propagation, because React events bubble through portals to the row's `onClick`.

## [1.4.1] - 2026-10-17

The v1.4.1 milestone: correctness against Dataverse, a complete properties panel, and the open bugs. It was iterated through `1.4.1-beta.1` to `1.4.1-beta.20` (detailed below). Every behaviour was checked against Microsoft Learn and a live Dataverse environment: valid FetchXML is never refused, only queries Dataverse rejects are blocked, and warnings are reserved for what can't be determined.

### ✨ Added

- **A complete, metadata-driven properties panel (#90b).** Every node type has an editor covering the FetchXML reference, with info popovers linking to the docs. Tree badges show link types, aggregates and other options at a glance.
- **Lossless Parse to Tree (#90a).** Every documented FetchXML attribute round-trips, as do unknown, namespaced and legacy attributes. All 60 Microsoft Learn FetchXML examples round-trip without loss. When Parse to Tree would remove or correct something, it asks first and lists the changes (#89).
- **Validation that matches Dataverse (#48, #89, #90b, #94, #87).**
  - Errors are only for queries Dataverse rejects; notes never block.
  - Every rule was verified live.
  - Valid but unusual FetchXML (e.g. SQL 4 CDS's `xmlns:generator`, or `link-type="natural"`) is accepted.
- **Condition operators per attribute (#87).**
  - The operators offered follow a live operator × attribute-type matrix.
  - Value inputs match each operator: whole numbers for "x" operators, a fiscal period plus year, `between`, lists.
  - The four documented fiscal "x" operators were added.
- **Many-to-many joins (#85).** An N:N relationship joins through its intersect entity, as documented. Intersect entities (`systemuserroles`, `teammembership`, …) can be joined to each side of their N:N relationship (#57).
- **Paging and Retrieve All (#58, #60).**
  - The documented paging cookie is used, with page-number paging when Dataverse returns none.
  - Views follow `@odata.nextLink` past 5,000 rows.
  - **Stop** keeps the rows already loaded, and a failed page shows a message with **Retry**.
- **Advanced Find Only applies everywhere (#57).** It applies to entities, attributes and relationships in every entity scope. With it off, FetchXML Studio builds queries Advanced Find can't: system and customization entities, intersect entities, and hidden attributes and relationships. Unreadable attributes are never offered.
- **Select Attributes (#52):** a wider dialog with resizable columns, one-line cells, a type filter, "Selected only" and a selection count.

### 🔧 Fixed

- **Root entity and record IDs (#54, #59).** The root entity is detected correctly, and FetchXML is never modified: no primary key is injected.
- **FetchXML runs against the entity's real Web API entity set name (#61).**
- **Editor mode (#102).** Execute, Save and Send to Tool run exactly what's in the editor.
- **Escaping and aliases (#63, #94).**
  - Every generated value is escaped, and apostrophes stay literal for Power Automate.
  - Corrected aliases update their references.
  - The Intellisense, Power Automate and Web API snippets follow the docs.
- **Results grid columns (#114).**
  - Edit / Add columns and header sorting write valid FetchXML for aliased and link-entity columns and aggregate queries.
  - Columns of link-entities without an alias show in the grid.
- **Parse to Tree, files and views keep their query (#57).** Changing the publisher or solution selection never clears the query.
- **Selecting a new link-entity no longer crashes the app.**
- **Dark theme (#67)** covers the whole tool and follows PPTB's theme live, including System.
- **Link-entities (#86, #88):** switching to not any / not all keeps filters, and "None" is never written as a value.
- **The "+ New" button** is no longer covered by the entity box in a narrow pane (#53).
- **The tool icon** is bundled under `dist/` and fills PPTB's icon slot (#62, #121). It shows in PPTB once PowerPlatformToolBox/desktop-app#738 ships.

### 🏗️ Technical

- **Dependencies:** Fluent UI React v9 upgraded to 9.74.9 (#104), and `package-lock.json` is committed.
- **Tests and lint:** Vitest with 507 tests (#64). Lint passes with zero warnings and runs as `eslint . --max-warnings=0` (#65).

## [1.4.1-beta.20] - 2026-10-17

### 🔧 Fixed

- **The tool icon looked small in PPTB (#121).** PPTB draws tool icons in a 20×20 box, but the hexagon only filled 56×48 of the icons' 64×64 canvas, so it showed at about 17×15 px.
  - Both icons (`icon.svg` and the Insider `icon-insider.svg`) now crop their `viewBox` to the hexagon: `4 8 56 48`. They draw at about 20×17 px.
  - The artwork is unchanged; no shape or stroke falls outside the new box.
  - The build still emits the right variant to `dist/icons/icon.svg`, and `pptb-validate` passes.

## [1.4.1-beta.19] - 2026-10-17

### 🔧 Fixed

Lint is clean: `npm run lint` now runs `eslint . --max-warnings=0` and passes with zero warnings (#65). The hook-dependency warnings were fixed rather than suppressed, and two of them were real bugs:
- **The Code tab's Web API snippet could show a stale entity set name.** The snippet didn't update when the entity set name finished loading.
- **Loading FetchXML from a file could report through a stale editor callback.** That handler didn't list the callback as a dependency.

### 🏗️ Technical

- `builderStore.tsx`: the builder's actions are created once (`dispatch` never changes), and the context value is memoized on the state. Consumers can list builder actions as hook dependencies, and they only re-render when the builder's state changes.
- `AppShell.tsx`:
  - the layout sync effect lists `syncLayoutWithFetchXml`, which is now stable;
  - the 1:N / N:N check uses `LinkEntityNode[]` instead of `typeof builder…`;
  - record deletes re-run the query through a ref to the latest `handleExecute`, called after the `await`, instead of a version captured when the callback was created.
- `CodePanel.tsx` / `FetchXmlEditor.tsx`: the missing dependencies above.
- `TreeView.tsx`: the one `eslint-disable` without a reason now explains why the effect runs only on selection changes.
- `eslint.config.js`: ignores `.claude/`, which holds local, git-ignored prototypes.
## [1.4.1-beta.18] - 2026-10-17

### 🔧 Fixed

- **Select Attributes: long names wrapped onto several lines and the columns couldn't be resized (#52).** Design option A, reviewed in a prototype:
  - The dialog is wider: up to 1000px, never wider than the window.
  - The Display name, Logical name and Type columns are resizable and sortable. Each cell stays on one line, long text ends with an ellipsis, and the full text shows in a tooltip.
  - Search matches display or logical name. A **type filter**, a **Selected only** switch and an "N of M selected" count help with long attribute lists.
  - Types use `AttributeTypeName`, so images, files and multi-select choices no longer all show as "Virtual".
- **"+ New" was overlapped by the entity box in a narrow left pane (#53).** Fluent's Combobox has a built-in minimum width (about 250px).
  - The entity, publisher, solution and view boxes now shrink with the pane.
  - Below 300px "New" keeps only its icon, with a "New query" tooltip and label.

### 🏗️ Technical

- `SelectAttributesDialog.tsx`: `resizableColumns` + `columnSizingOptions`, truncated cells with tooltips, type / selected-only filters, count in a fluid `DialogActions`.
- `EntitySelector.tsx` / `LoadViewPicker.tsx`: comboboxes and their inputs use `minWidth: 0`; the "New" button switches to icon-only with a container query (the toolbar is already an inline-size container).

## [1.4.1-beta.17] - 2026-10-16

### 🔧 Fixed

- **Changing the publisher or solution selection cleared the query** when the new selection didn't include its entity (#57 follow-up). Selecting the Default Solution, for example, wiped a `systemuserroles` query with no warning. Deselecting asked first, but still reset the tree.
  - The scope only filters the entity picker, so the query is now never cleared.
  - An entity outside the selection shows by its logical name, and Load View still works for it (from the full entity list).
  - The "Confirm Publisher / Solution Change" dialog, which warned that the tree would be reset, is removed.

### 🏗️ Technical

- `EntitySelector.tsx`: no auto-clear effect and no confirm dialog; `selectedEntityMetadata` falls back to the full entity list.

### 🧪 Test (PPTB, sandbox)

- Parse to Tree on `<fetch><entity name="systemuserroles"><attribute name="roleid" /><link-entity name="role" from="roleid" to="roleid" alias="r"><attribute name="name" /></link-entity></entity></fetch>`. Then select the Default Publisher and Default Solution, and deselect both: the query stays every time, with no dialog; the entity box shows `systemuserroles`; Load View is available.

## [1.4.1-beta.16] - 2026-10-16

### 🔧 Fixed

**Advanced Find Only** now does what it says, everywhere (#57). [`IsValidForAdvancedFind`](https://learn.microsoft.com/dotnet/api/microsoft.xrm.sdk.metadata.entitymetadata.isvalidforadvancedfind) means "shown in Advanced Find"; it isn't a query restriction. Turning it off is how FetchXML Studio builds queries Advanced Find can't. Checked against the sandbox:
- **Hidden entities were missing in the Publisher → Solution and Solution scopes** (`userquery`, the reported case). Those scopes always loaded Advanced Find entities only. The setting now applies in every scope.
  - Verified: 347 of 421 hidden entities query fine with FetchXML, including `userquery`, `savedquery`, `systemform`, `sdkmessageprocessingstep` and the intersect entities.
  - The rest return a Dataverse error, shown on Execute as usual.
- **Hidden attributes and relationships were never offered**, even with the setting off. With it off, every picker now offers them: the tree, Select attributes, conditions, orders, link-entities, Add columns and relationships.
  - Verified: 1,028 of 1,053 hidden attributes and all 1,593 hidden relationships work.
- **Attributes that can't be read are never offered.** `IsValidForRead = false` attributes fail in every query (`0x80041a08`, 25 of 25).
- **Operators for attribute types that only appear with the setting off** (verified on each):
  - label attributes such as `statuscodename` (Virtual): `null`, `not-null`, `eq`, `like`; they can be sorted, but not grouped or aggregated (`0x8004e01d` / `0x80044150`);
  - images, files, managed properties and entity names: `null` and `not-null` only (`eq` / `like` fail: `0x80040203`);
  - PartyList (`to`, `cc`, `from`): no conditions; every condition fails (`0x80040203`).
- **Attributes already in a query keep their metadata** (operators, value inputs, grid formatting) whatever the setting. A pasted query that uses a hidden attribute works either way.
- The setting's description and tooltip say what it covers.
- **Parse to Tree emptied the tree and the editor** in the Publisher → Solution and Solution scopes when the selected solutions didn't include the query's entity (reported with `systemuserroles`). The same happened to opened files, loaded views and queries from other tools, and toggling Advanced Find Only would have done it too.
  - The scope only filters the entity picker. The query is now cleared only after *you* change the publisher or solution selection, once the new entity list has loaded without the query's entity.
  - Otherwise the entity box shows the query's logical name.
- **Intersect entities can be joined from the relationship picker.** `systemuserroles`, `teammembership`, `listmember` and the rest have no many-to-one relationships for their attributes (plain Uniqueidentifiers), so nothing was offered. They now offer a join to each side of the many-to-many relationship they implement, e.g. `systemuserroles → role via roleid (systemuserroles_association)`, in the relationship picker and in Add columns → Related.
  - Verified on every intersect entity in the sandbox: 141 entities, 302 joins. Every join runs except on the few intersect entities that can't be queried at all.
  - Picking one adds `<link-entity name="role" from="roleid" to="roleid">`.
- **Selecting a new link-entity crashed the app** (blank screen). Its placeholder name has no attributes, and the attribute picker's fallback dropped a prop Fluent needs (`selectedOptions`).
- **A new link-entity kept its placeholder alias** (`new_entity`) after a 1:N or N:1 relationship was picked. It now gets an alias for the related entity (e.g. `systemuser`).

### 🏗️ Technical

- New `state/metadataScope.ts`: scope rules (`isEntityInScope`, `isAttributeInScope`, `isRelationshipInScope`) and the current setting (`metadataScope`, `useAdvancedFindOnly`).
- `dataverseMetadata.ts`:
  - attributes and relationships are fetched once, unfiltered, and filtered locally;
  - `loadAllEntityAttributes` for lookups, `loadEntityAttributes` for pickers;
  - `loadAllEntities` shares the Publisher / Solution entity cache.
- `pptbClient.ts`: `getAllEntitiesForScopes` (replaces the Advanced Find–only `getAllAdvancedFindEntities`); the unused `getAdvancedFindEntitiesByNames` is removed; attributes select `IsValidForRead`.
- `operators.ts`: Virtual attributes are typed by `AttributeTypeName` (multi-select, image, file, label).
- `attributeCapabilities.ts`: VirtualType can be sorted.
- `manyToMany.ts`: `planIntersectEntityJoins` (an intersect entity's joins to each side) and `relationshipKey` (the two joins share a schema name); `loadEntityRelationships` adds them for intersect entities.
- `EntitySelector.tsx`: the query is cleared only after a publisher / solution change made by the user.
- `aliasUtils.ts`: `collectLinkEntityAliases` and `generateUniqueAlias` moved here from the builder store.

### 🧪 Test (sandbox)

- With Advanced Find Only off, every scope: `<fetch top="5"><entity name="userquery"><attribute name="name" /><attribute name="returnedtypecode" /></entity></fetch>`.
- Intersect entity: `<fetch><entity name="systemuserroles"><attribute name="roleid" /><link-entity name="role" from="roleid" to="roleid" alias="r"><attribute name="name" /></link-entity></entity></fetch>`.
- Hidden attribute: `<fetch top="5"><entity name="account"><attribute name="name" /><attribute name="versionnumber" /><order attribute="versionnumber" descending="true" /></entity></fetch>`.
- Label attribute: `<fetch top="5"><entity name="contact"><attribute name="fullname" /><filter><condition attribute="statuscodename" operator="like" value="%Active%" /></filter><order attribute="statuscodename" /></entity></fetch>`.
- In PPTB, Publisher → Solution scope with a solution that doesn't include `systemuserroles`: Parse to Tree on the intersect query keeps the tree; Execute returns 407 rows. Added the `systemuser` join from the relationship picker and Full Name from Add columns → Related: `<link-entity name="systemuser" from="systemuserid" to="systemuserid" alias="systemuser"><attribute name="fullname" /></link-entity>`, 407 rows.

## [1.4.1-beta.15] - 2026-10-16

### 🔧 Fixed

Paging, **Retrieve All** and infinite scroll (#58, #60). Every case was run against the sandbox through the production code, following [Page results using FetchXml](https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/page-results).
- **The paging cookie was never used (#58).** FetchXML Studio read `@Microsoft.Dynamics.CRM.pagingcookie`, which the Web API doesn't send.
  - The cookie is now read from `@Microsoft.Dynamics.CRM.fetchxmlpagingcookie`: the `pagingcookie` attribute of that element, URL-decoded twice, as documented.
  - Every page after the first was fetched by page number only, which Microsoft doesn't recommend. Verified: pages fetched with the cookie match page-number paging, with no duplicates.
- **Queries Dataverse returns no cookie for** (sorted by a link-entity attribute, or `distinct`) page by page number. That's the documented fallback, and a note above the grid says so.
  - Dataverse reports page 2 as the next page on *every* page of these queries (verified). The next page is now always the page just fetched + 1, and an empty page ends paging, so a loop can't repeat a page.
- **Retrieve All could mix results (#60).**
  - Changing the entity, loading a view or starting a new query while pages were loading brought the old rows back. Pages from an older run are now dropped.
  - A record delete re-runs the query directly. That could start a second loop alongside the first; the first is now dropped.
  - A failed page was only logged to the console. Now a message above the grid says how many rows loaded and which page failed, with **Retry**.
- **Stop button (#60).** While Retrieve All runs, **Stop** appears at the start of the results command bar. The loaded rows stay; scrolling to the end loads more one page at a time.
- **System and personal views stopped at 5,000 rows.** Views return `@odata.nextLink` instead of a cookie (verified); FetchXML Studio now follows it, for Retrieve All and scrolling alike.
- **The query's own paging was ignored:**
  - `count` was read from the tree instead of the FetchXML that ran (editor mode). Each page now keeps the executed query's `count`.
  - `page="3"` in the query continued at page 2. It now continues at page 4.
  - `top` is read from the executed FetchXML; queries with `top` aren't paged, as documented.
  - `page`, `paging-cookie` and `count` in single quotes were added again instead of replaced, which made the XML invalid.
  - Cookie values containing `$&`, `$1` and similar were mangled when written into the query.
- **Each page's full response was logged to the console**, which kept every row of a large Retrieve All in memory. It's now debug-only.

### 🏗️ Technical

- New `api/paging.ts`: `parseFetchXmlPagingCookie`, `readFetchPagingOptions`, `nextLinkToQueryPath`, `advancePaging`, `hasNextPage`, and the `PagingState` / `PagingNotice` types.
- `pptbClient.ts`: one `pagingFromResponse` for FetchXML and view responses; new `executeNextLink`.
- `fetchxml.ts`: `addPagingToFetchXml` replaces either quote style and keeps the query's `count` unless one is given.
- `AppShell.tsx`: one paging state (in a ref, so the page loops don't read stale state), plus result and page run tokens.

### 🧪 Test FetchXML (sandbox)

- Cookie paging: `<fetch count="50"><entity name="systemuser"><attribute name="systemuserid" /><order attribute="fullname" /><order attribute="systemuserid" /></entity></fetch>`: 234 of 234 users, no duplicates.
- No cookie (distinct): `<fetch count="50" distinct="true"><entity name="systemuser"><attribute name="fullname" /><order attribute="fullname" /></entity></fetch>`: every distinct name once.
- No cookie (link-entity order): `<fetch count="40"><entity name="systemuser"><attribute name="systemuserid" /><order entityname="bu" attribute="name" /><order attribute="systemuserid" /><link-entity name="businessunit" from="businessunitid" to="businessunitid" alias="bu" link-type="inner"><attribute name="name" /></link-entity></entity></fetch>`: 234 of 234.
- Starting page: `<fetch count="50" page="3"><entity name="systemuser"><attribute name="systemuserid" /><order attribute="systemuserid" /></entity></fetch>`: the users after the first 100.
- Default page size: `<fetch><entity name="account"><attribute name="accountid" /></entity></fetch>`: 3 pages, 15,000 unique accounts.
- View: **Active Accounts** (system view): 3 pages through `@odata.nextLink`, 15,000 unique.
- `<fetch top="10"><entity name="account"><attribute name="accountid" /></entity></fetch>`: 10 rows, no paging.

## [1.4.1-beta.14] - 2026-10-15

### 🔧 Fixed

Condition operators and their values (#87). Every operator in the [operators reference](https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/reference/operators) was run against every Advanced Find attribute type on the sandbox (1,640 queries), plus the value shapes each operator takes.
- **"x" and fiscal operators showed a date picker.** `last-x-days`, `olderthan-x-months`, `in-fiscal-period` and the rest wrote an ISO date, which Dataverse rejects (`0x80041139`).
  - They now take a whole number above 0. Verified: 0, negatives, decimals and dates fail.
  - `in-fiscal-year` takes a four-digit year (verified: `23` fails).
  - The three period-and-year operators take a **Fiscal period** and a **Fiscal year**, written as two `<value>` elements, as documented.
- **Four documented operators were missing:** `last-x-fiscal-years`, `last-x-fiscal-periods`, `next-x-fiscal-years` and `next-x-fiscal-periods` are now selectable.
- **Changing the operator kept a value of the wrong shape** (a date for a number, a list for a single value). The value is now kept only when the new operator takes the same shape.
- **Operators offered per attribute follow what Dataverse accepts:**
  - `contain-values` / `not-contain-values` only for multi-select choices (single choices fail: `0x80048415`); multi-select choices get their own list instead of every operator, and their option values are offered.
  - The user / team operators (`eq-userid`, `eq-userteams`, …) aren't offered for Customer lookups (`0x8004034b`).
  - The hierarchy operators (`under`, `above`, …) only for the primary key of a hierarchical entity (lookups fail: `0x80040203`).
  - Hour and minute operators are left out for date-only *behaviour* (`0x80048415`), but no longer for a date-only *format* with user-local behaviour, which accepts them (verified).
  - Strings get `gt` / `ge` / `lt` / `le`, as documented.
- **New checks (Validate / Execute), verified live:**
  - an "x" operator without a whole number above 0;
  - a fiscal year that isn't four digits;
  - `between` or a period-and-year operator without exactly two values;
  - `in` / `not-in` / `contain-values` without `<value>` elements;
  - a single-value operator with `<value>` elements or no value.
  - A value on an operator that takes none is a note: Dataverse ignores it.
  - None of the 60 Microsoft Learn examples trigger them.

### 🏗️ Technical

- `operators.ts`: `getOperatorsForAttribute` (type, multi-select, primary key, date-only behaviour, hierarchical entity), `operatorValueShape` and `adaptValueForOperator`; new value types `integer`, `year`, `fiscalPeriodYear`.
- `fetchxmlRules.ts`: `conditionValueIssue`.
- The option set request also casts to `MultiSelectPicklistAttributeMetadata`.

## [1.4.1-beta.13] - 2026-10-15

### 🔧 Fixed

Results grid **Edit columns / Add columns** and **header sorting** (#114). Each change was checked against the sandbox.
- **Removing a column only worked for un-aliased root attributes.** Aliased attributes and link-entity columns were silently kept.
  - Removing now finds the attribute behind any column.
  - It also removes sorts that use the attribute's alias (Dataverse rejects an order alias that no longer exists).
  - An **outer** link-entity left with nothing in it is removed too. A 1:N join would otherwise keep multiplying the rows without showing anything. Inner joins are kept, because they still filter.
- **All columns could be removed.** A query with no attributes returns every attribute, so Apply is now disabled until at least one column remains.
- **Add columns in aggregate queries** added plain attributes, which Dataverse rejects (every attribute needs Group by or an aggregate, and an alias). It's now unavailable there, with the reason.
- **The Related tab offered attributes the link-entity already returns.** It now leaves them out.
- **Columns of link-entities without an alias never showed in the grid.**
  - Dataverse names them `{name}{N}.attribute`, where N is the position among the joined link-entities (verified, and documented on the link-entity reference), not `name.attribute`.
  - The layout and the grid now use the same names. This affects queries loaded from views or pasted FetchXML.
- **Header sorting wrote orders Dataverse rejects:**
  - aggregate queries got `<order attribute>` instead of `<order alias>`;
  - an aliased link-entity attribute got `<order attribute="alias">` on the root (`0x80041103`); it's now `entityname` + attribute name;
  - multi-select option sets could be sorted (`0x80050224`); unsortable types now show a message instead.
  - **Single-column sort:** it replaces every order in the query, including orders inside link-entities, so the results are sorted by that column only.

### 🏗️ Technical

- `model/queryColumns.ts`: one model of the result columns (keys exactly as Dataverse returns them) shared by the layout, the grid, column removal and sorting. Tests in `queryColumns.test.ts`.
- `setSort` takes a planned order (root, or inside a link-entity when the root can't target it).

## [1.4.1-beta.12] - 2026-10-15

### 🔧 Fixed

- **Apostrophes stay literal in generated FetchXML (#63).** Values were written with `&apos;`. That's valid XML, but it broke Power Automate expressions pasted into the Fetch Xml Query field (e.g. `@{body('Parse_payload')?['Student']}`).
  - Attribute values are always in double quotes, so only `&`, `<`, `>` and `"` are escaped; `<value>` text escapes `&`, `<` and `>`.
  - Verified live: raw apostrophes are accepted in both forms.
- **Every value in generated FetchXML is escaped (#63, #94).** Entity, attribute and link-entity names, aliases, `from` / `to`, order references, `hint` and `operator` were written unescaped, so pasted or parsed values with `"`, `&` or `<` produced broken XML.
- **Corrected aliases no longer break their references (#94).** When Parse to Tree corrects an invalid alias, it now updates every reference to it as well: condition and order `entityname`, `valueof` (including aliases that contained dots), and aggregate order aliases. The fix is listed with the corrections.
  - Verified live: a link-entity alias with dots fails as soon as `valueof` refers to it (`0x80040216`); the corrected query runs.
- **New link-entity aliases can't collide with link-entities inside filters (#94).** Generated aliases now take any / not any / all / not all link-entities into account.
- **Intellisense follows the FetchXML reference (#94).**
  - Value suggestions now work for hyphenated attributes (`link-type`, `paging-cookie`, `no-lock`, `utc-offset`).
  - Added the documented attributes that were missing: `aggregatelimit`, `datasource`, `latematerialize`, `options` (with the documented hints) and `useraworderby` on fetch; `entityname` on order; `rowaggregate` on attribute; `hint` and both quick find overrides on filter.
  - Removed `order` as a child of `<fetch>` and the condition `aggregate`, which Dataverse ignores.
  - Undocumented attributes are suggested only where verified and say so: `utc-offset`, `version`, `mapping`, `output-format`, `min-active-row-version`, link-entity prefiltering, `natural`, and the saved-view `uiname` / `uitype` / `uihidden`.
  - The operator list is the parser's own list, so the two can't drift apart.
  - Condition `attribute` stays required: the reference lists it as optional, but Dataverse rejects a condition without it (`0x8004111e`).
- **Power Automate Top Count comes from `top` only (#94).** It used to take `count`, which is a page size, not a limit ([page-results](https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/page-results)).
- **Web API snippet (#94).** It adds the documented `Prefer: odata.include-annotations="*"` header (formatted values, paging cookie and more-records annotations) and the paging-cookie steps.
- **More than one filter in an entity is noted (#94).** The reference allows one. Dataverse accepts several and combines them with *and* (verified, same rows as one nested filter), so it's a note, never an error.

### 🏗️ Technical

- `KNOWN_OPERATORS` moved to `operators.ts`, shared by the parser and the intellisense.
- `collectLinkEntityAliases` uses `collectAllLinkEntities`.
- `correctness94.test.ts`: escaping round trips, alias references, the intellisense catalogue against the reference, and the code generators.

## [1.4.1-beta.11] - 2026-10-15

### 🔧 Fixed

- **Many-to-many relationships from the relationship picker return the right rows (#85).** Choosing an N:N relationship built a single link-entity straight to the related entity, using the intersect entity's attribute names. That silently returned 0 rows (or failed, depending on the side).
  - It now builds the [documented pattern](https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/join-tables#many-to-many-relationships): the link-entity becomes the intersect entity (`intersect="true"`, joined on the parent's primary key), and the related entity is nested inside it, with the alias, so attributes are added there.
  - The attributes come from the relationship metadata (`IntersectEntityName`, `Entity1/2IntersectAttribute`) and both entities' primary keys. It works from either side, and for self-referential relationships.
  - **Verified live:** for every many-to-many relationship with data in the sandbox (47 checks from both sides, system, custom and self-referential), the join returned exactly the intersect entity's pairs.

- **Attribute pickers show their value even when it isn't in the attribute list.** For example, intersect entities usually have no Advanced Find attributes, so the From / To pickers on an N:N join looked empty.

### 🏗️ Technical

- `model/manyToMany.ts`: `planManyToManyJoin`, with tests.

## [1.4.1-beta.10] - 2026-10-15

### 🔧 Fixed

- **Dark theme covers the whole tool (#67).** The left pane (tree and properties) and any surface without its own background showed the page's white canvas behind dark-theme text, which made them unreadable in dark mode. The theme background now covers the whole tool. Native controls (scrollbars, date inputs) follow the theme too (`color-scheme`).
- **The tool follows the PPTB theme live, including System (#67).**
  - On `settings:updated`, the tool now always asks the host for the resolved theme (`getCurrentTheme()`). It used to read the raw setting, and "system" was treated as light.
  - The host sends no event when the OS theme changes while ToolBox is set to System. The tool now also listens for the OS colour scheme and asks the host again, so it switches without a reload. An explicit Light or Dark setting is kept.
  - Only the latest theme request applies.
  - Verified against the PPTB 1.2.7 host source: `getCurrentTheme()` resolves System from `nativeTheme`, and `settings:updated` carries only the changed settings.

### 🏗️ Technical

- `usePptbContext.test.ts`: the theme contract (settings:updated with System, OS changes, explicit settings, cleanup, standalone).
- Removed the theme debug logging from `AppShell`.

## [1.4.1-beta.9] - 2026-10-14

### ✨ Added

- **A complete, metadata-driven properties panel (#90b).** Every node type now has an editor that covers the FetchXML reference. The "coming in a later phase" placeholders are gone. Fields use Fluent UI v9 info popovers with a **Learn more** link to the matching Microsoft Learn article, sentence-case labels and Entity / Attribute / Logical Name terms.
  - **Fetch Query:**
    - **Query:** aggregate, distinct, total record count, sort option sets by value.
    - **Paging and limits:** top, count, page and paging cookie. `top` can't be combined with paging, so the conflicting fields explain why.
    - **Aggregation:** `aggregatelimit` (1–50,000).
    - **Data source:** Active / Retained. Retained is disabled when the entity's long-term retention is off.
    - **Performance:** late materialize, the documented query hints as checkboxes, and any other hints kept as tags.
    - **Advanced:** UTC offset.
    - **Turning off aggregate** lists what it would remove or change (Group by, aggregates, alias sorts) and asks first.
  - **Entity:** the entity's logical and display name, plus report prefiltering (`enableprefiltering`, `prefilterparametername`).
  - **All attributes:** what it does, Microsoft's guidance against it, and a Remove button.
  - **Attribute:**
    - **Role:** Group by or Aggregate.
    - **Function:** only the functions the attribute's type supports.
    - **Group by options:** date grouping (required for date attributes), time zone, and unique values for count of values.
    - **Count child records:** offered on the primary key of hierarchical entities.
    - **Renaming an alias** updates the sorts that use it.
  - **Sort:**
    - **Regular queries:** an attribute picker limited to sortable types.
    - **Aggregate queries:** a list of the aliases in scope.
    - **Entity:** sort a link-entity first.
  - **Filter:** all (and) / any (or), the union hint (only for `or`, one per query), quick find, and the quick find record limit overrides.
  - **Condition:** Entity (`entityname`, filter after an outer join), attribute, operator and value. **Compare to** chooses between a value and another attribute.
  - **Link-entity:**
    - entity, From / To attribute pickers, link type, alias and intersect;
    - link types are offered by placement: inside a filter only any / not any / all / not all;
    - descriptions follow the docs, including that `all` / `not all` mean the opposite of what the names suggest.
- **Tree badges:**
  - **Fetch Query:** Aggregate, Distinct, Retained, Hints.
  - **Attributes:** Group by (with date grouping), the aggregate function, Unique, Child count.
  - **Filters:** Union, Quick find.
  - **Any node with a rule error:** a red **Error** badge.
  - **Conditions that compare attributes** read `attribute eq → other`.
- **Editor mode follows the properties panel.** While editor mode is on, panel edits update the editor when the editor hasn't changed the query. If it has, the editor keeps your text and says so.

### 🔧 Fixed

- **Comparing to another attribute (`valueof`) only offers what Dataverse accepts (#94).**
  - The choice appears only for eq, ne, gt, ge, lt and le (others fail with `0x80048415`). Changing to another operator clears it.
  - **Which entities are offered.** The docs show the documented same-row and link-entity-alias cases; the picker offers only those, plus what was verified to work from where the condition is:
    - the root entity by its logical name;
    - from the root entity's filters: any joined link-entity alias;
    - from a link-entity's filter: only link-entities joined before it (its own children and later link-entities fail with `0x80040216`).
    - A link-entity name without an alias, or a link-entity inside a filter, is never offered.
  - **Which attributes are offered.** The docs say "the same type". FetchXML Studio offers the same type plus the pairs verified to work, with all six operators: Integer / option set / status / state / entity name; Decimal / Money; Lookup / Customer / Owner / unique identifier; String / Memo; Boolean / managed property; DateTime (any behaviour).
    - Verified with a live matrix over every Advanced Find attribute type: about 2,000 queries, including calculated, rollup, composite and date-only attributes.
    - Pairs across these groups fail (`0x80040203`), so they aren't offered.
    - Multi-select option sets, and any type that wasn't verified, aren't offered at all.
- **Conditions on a link-entity attribute (`entityname`) load that entity's metadata (#94).** Numeric limits and date-only rules previously came from the wrong entity.
- **Switching a link-entity to not any / not all no longer deletes its filters and nested link-entities (#86).**
  - Those filters are what these types evaluate.
  - Switching to any type that returns no attributes (exists, in, any, not any, all, not all) now lists the attributes, all-attributes and sorts that Dataverse would reject, and asks before removing them.
  - The tree disables adding attributes and sorts to those link-entities, and **Add Columns** creates a new link-entity instead of adding to one of them.
- **From / To on a link-entity are no longer marked required.** The docs say they're optional; the panel now explains what Dataverse does when one or both are missing.
- **Intersect** is described correctly: it only signals intent and doesn't change how the query runs.
- **"Visible in Results" couldn't be turned off.** `visible` isn't in the FetchXML reference, and Dataverse ignores it (verified). It's shown only when present, with a Remove button.
- **The condition "Aggregate function" option is gone.** Dataverse ignores `aggregate` on a condition and runs it as a plain row condition (verified): FetchXML can't filter on aggregate values. Parsed queries keep it, with a note and a Remove button.
- The serializer now escapes condition `attribute`, `entityname` and `valueof` values.
- Removed a leftover "Export not yet implemented" console fallback.

### 🔍 New checks

Each check was verified against a live Dataverse org.
- **Errors:**
  - `top` with `count`, `page` or `returntotalrecordcount` (moved from the parser to the query rules, so the panel shows it on the field);
  - `page` below 1;
  - `valueof` with an unsupported operator (`0x80048415`), or with a qualifier the condition can't reach: not a joined link-entity alias or the root entity, or a link-entity joined after the one whose filter holds the condition (`0x80040216`);
  - a link-entity inside a filter that isn't any / not any / all / not all (`0x8004111c`);
  - attributes, all-attributes or orders inside an exists, in, any, not any, all or not all link-entity (`0x80041121`).
- **Notes (never block):** condition `aggregate`, link-entity `visible`, and `valueof` on operators that take no value.

### 🏗️ Technical

- Shared panel building blocks: `fields.tsx` (`InfoField`, `InfoCheckbox`, `NumberField`, `LeftoverSetting`), `docLinks.ts`, `editorStyles.ts`, `ruleFindings.ts` and `useEditorMetadata.ts`.
- `aggregateToggle.ts` plans what turning off aggregate changes; `treeUtils.ts` adds `findNodeContainer`, `collectAllLinkEntities`, `collectAllFilters` and `findOrdersUsingAlias`.
- Metadata: `IsRetentionEnabled`, `IsLogical` and `IsPrimaryId` are read, and hierarchical entities are detected from their relationships (cached).
- `attributeCapabilities.ts` adds `getValueOfCompatibleTypes`; `fetchxmlRules.ts` exports `VALUEOF_OPERATORS`, `FILTER_LINK_TYPES`, `NON_RETURNING_LINK_TYPES` and `joinedLinkAliases`.

## [1.4.1-beta.8] - 2026-10-14

### 🔧 Fixed

- **The tool icon now shows in Power Platform ToolBox (#62).** PPTB resolves the top-level `icon` relative to `dist/`, but the SVGs were never copied there, so PPTB showed its default icon. A valid SVG bundled under `dist` is also a **required** item for Verified status ([publishing](https://docs.powerplatformtoolbox.com/tool-development/publishing), [maturity model](https://docs.powerplatformtoolbox.com/tool-development/maturity-model)).
  - The build now bundles the icon at `dist/icons/icon.svg`, and `package.json` points `icon` there.
  - Prerelease versions (e.g. `1.4.1-beta.8`) get the gold-stamped Insider icon; releases get the regular blue icon. There's no manual switch per release.

### 🏗️ Technical

- **`package-lock.json` is committed**, pinning every dependency with an integrity hash. npm's guidance: it's "intended to be committed into source repositories" and isn't published. PPTB users install the pre-built package, so this only affects development and CI.
  - It enables `npm ci` and `npm audit` (a Verified requirement) and CI (#72).
  - It pins exactly the versions tested so far (restored from the last `npm-shrinkwrap.json`), not a fresh resolution.
- `files` no longer lists `icons` (the icon ships inside `dist`) or the removed `npm-shrinkwrap.json`.

## [1.4.1-beta.7] - 2026-10-14

### 🔧 Fixed

- **Editor mode: actions now run exactly what's in the editor (#102).** In editor mode, **Execute**, **Save / Save As** and **Send to Tool** first load the editor's FetchXML into the tree, then act on the tree.
  - **What went wrong before:**
    - Execute ran the editor XML, but the results grid took its columns, layout, entity and record actions from the tree. With a different query in the editor, you saw the tree's (often empty) columns.
    - Save As and Send to Tool silently used the tree's XML, not the editor's.
    - Execute, Save As and Send to Tool were disabled while the tree was empty, even with a valid query in the editor.
  - **Now:**
    - Execute is enabled as soon as the editor has content.
    - The tree always matches what ran, was saved or was sent, so the results grid, column picker, sorting and record actions all match too.
    - Editor mode stays on, and your column widths and order are kept. Your text is kept as typed, unless loading changed the query; then the editor shows the cleaned FetchXML that ran, with an "Editor updated" note.
    - When the editor already matches the tree, nothing is reloaded.
  - **No silent changes:** if loading into the tree would change the query (for example, dropping a second `<entity>`), a confirmation lists the changes first ("Load and execute" / "Load and save" / "Load and send"). Invalid FetchXML is reported and nothing runs. Cancel leaves the editor and tree untouched.
  - Loading a different query clears the loaded-view link, as any tree edit does, so Save then saves a new view.
- **Results are no longer cleared by a fast response** that arrives before the tree update is rendered.

### 🏗️ Technical

- `editorSync.ts`: a context that lets toolbar buttons rendered inside the results/editor pane ask it to sync before acting.
- `ParseChangesDialog.tsx`: the Parse to Tree confirmation, shared by Parse to Tree and the editor-mode actions.
- `loadFetchXml(xml, { preserveLayout })` keeps the current column layout and merges new attributes into it.

## [1.4.1-beta.6] - 2026-10-14

### 🔧 Fixed

- **Validate and Execute now catch the query mistakes Dataverse rejects (#90b, part 1).** New query-level rules, each verified against a live Dataverse org. FXS's parser agreed with Dataverse on all 48 rule cases (0 mismatches).
  - **Aggregate queries:**
    - every attribute needs Group by or an aggregate (`0x8004111e`) and an alias (`0x8004110b`);
    - an attribute can't be both Group by and an aggregate (`0x80041137`);
    - Group by and aggregates outside aggregate queries are errors (`0x8004112e`, `0x8004111a`);
    - an order can only use aliases from its own entity or link-entity (`0x8004110a`);
    - `aggregatelimit` together with an order fails with a SQL error.
  - **Orders:** `entityname` must match a link-entity alias, a link-entity name or the root entity (`0x80041108`), and isn't allowed on orders inside a link-entity.
  - **Aliases:** must be unique across the query, case-insensitively, and can't reuse the logical name of another attribute selected without an alias. Link-entity aliases must be unique too (`0x80041130`).
  - **Filters:** the union hint must be exactly `union`, on an `or` filter, once per query (`0x80041122`). Other hint values were silently dropped by Parse to Tree; they're now reported.
  - **Count child records (`rowaggregate`):** needs an alias, works only on the root entity, and doesn't work in aggregate queries.
  - **Ignored, not errors:** settings Dataverse accepts but ignores are reported as information only. Examples: `aggregatelimit` or date grouping outside aggregate queries, and `distinct` on aggregates other than `countcolumn`.
- **Boolean spellings Dataverse accepts are read correctly.**
  - `usertimezone="1"` used to be read as **false** (inverted meaning after Parse to Tree).
  - `groupby="1"`, `descending="1"`, `distinct="1"`, `returntotalrecordcount="1"` and `enableprefiltering="1"` (the documented form) were dropped.
  - `descending="True"`, which Dataverse rejects (`0x80041119`), is now an error instead of silently sorting ascending.
  - `aggregate` only makes an aggregate query when it's exactly `"true"`, as Dataverse does.
- **Report prefiltering is written as `enableprefiltering="1"`**, the documented value ([Use data filtering](https://learn.microsoft.com/en-us/dynamics365/customerengagement/on-premises/analytics/improve-report-performance-by-using-filters?view=op-9-1)).
- **Choosing "None" no longer writes `aggregate="none"` / `dategrouping="none"` (#88).** The Attribute and Condition editors clear the value instead, and the serializer never writes values outside the documented sets. The invalid "Row Aggregate" aggregate option is removed (`0x8004111a`).

### 🏗️ Technical

- `model/fetchxmlRules.ts`: query-level rules shared by the parser and (next) the property editors. Findings carry the `nodeId` they refer to.
- `model/attributeCapabilities.ts`: the metadata-driven capability matrix for the property panel. It records which attribute types support sort, group by and each aggregate function. It came from a 912-query live matrix over every attribute type, identical through `fetchXmlQuery` and `queryData`.
  - Example: Money attributes can't be counted through the Web API.
  - Example: multi-select option sets can't be sorted or grouped.
- `AttributeNode.aggregate` no longer allows `"rowaggregate"`.
- 280 unit tests.
- `npm-shrinkwrap.json` removed, and `finalize-package` no longer runs `npm shrinkwrap` (npm 12 dropped that command). The local `.claude/` workspace folder is git-ignored.

## [1.4.1-beta.5] - 2026-10-13

### 🔧 Fixed

- **FetchXML now runs against the entity's real entity set name (#61).** Queries used to go through the host's `fetchXmlQuery`, which guesses the Web API entity set name with English plural rules. Measured on the sandbox org, the guess is wrong for **67 of 1,612** Advanced Find entities, so every query on them failed. Examples: `feedback` (host requested `feedbacks`) and `msdyn_conversationdata` (actual set `msdyn_conversationsdata`).
  - Execution now uses `dataverseAPI.queryData(`${EntitySetName}?fetchXml=…`)` with the `EntitySetName` from entity metadata (cached). Microsoft requires the entity set name for the entity in the FetchXML's `entity` element ([Retrieve data with FetchXML](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/fetchxml/retrieve-data?tabs=webapi)).
  - The request is otherwise identical: GET with `Prefer: odata.include-annotations="*"`. Results were the same as before across 1,047 audit queries on entities the host names correctly.
  - The entity set comes from the FetchXML being executed, so editor-mode XML and paged requests (Load more, Retrieve all) use the right entity too.
  - Two system entities (`archivecleanupinfo`, `delegatedauthorization`) report an `EntitySetName` the service doesn't route. When Dataverse answers "Resource not found for the segment", the query is retried once with the entity's `LogicalCollectionName`.
  - `fetchXmlQuery` remains only as a fallback when entity metadata can't be loaded.
- Record delete still goes through the host, which only accepts a logical name. The metadata-based fix needs PPTB 1.2.7's `executeBatch` and moves to the v1.5.0 upgrade (#82).

## [1.4.1-beta.4] - 2026-10-13

### 📦 Dependencies

- **Fluent UI React v9 upgraded (#104)** ahead of the property-panel work in #90b:
  - `@fluentui/react-components` 9.72.4 → 9.74.9;
  - `@fluentui/react-icons` 2.0.313 → 2.0.343;
  - `@fluentui/react-calendar-compat` 0.3.16 → 0.4.7 (required by the date picker);
  - `@fluentui/react-datepicker-compat` 0.6.19 → 0.6.39;
  - `@fluentui/react-timepicker-compat` 0.4.24 → 0.4.41;
  - `@fluentui-contrib/react-data-grid-react-window` 1.4.1 → 1.4.2.
- Every new version was published at least two weeks ago. `react-icons` is pinned to 2.0.343 instead of 2.0.344 (published 2026-10-09) for that reason.
- The dependency tree has a single copy of each Fluent package. `npm audit` drops from 29 findings to 26 (three fewer high); the rest are tracked in #77.

### 🏗️ Technical

- `npm-shrinkwrap.json` was regenerated with npm 11.20.0. npm 12 no longer has `npm shrinkwrap`, and it writes a `package-lock.json` (without integrity hashes) instead of updating the shrinkwrap. Use npm 11 for dependency changes until the release tooling in #75 handles this.

## [1.4.1-beta.3] - 2026-10-13

### 🔧 Fixed

- **Parse to Tree is now lossless (#90a).** Previously the tree model couldn't hold several documented FetchXML attributes, so Parse to Tree (and editing in tree mode) silently dropped them or changed the query's meaning. Measured on all 60 FetchXML examples in the Microsoft Learn FetchXML articles: 25 of them changed after Parse to Tree. Now all 60 round-trip without loss.
  - **`<fetch>`:** `aggregatelimit`, `datasource`, `latematerialize` (was parsed but never written), `options` (query hints, kept exactly as written) and `useraworderby`.
  - **`<attribute>`:** `distinct` (for `countcolumn`) and `rowaggregate="CountChildren"`.
  - **`<order>`:** `alias`, which aggregate queries require.
  - **`<filter>`:** `isquickfindfields`, `overridequickfindrecordlimitenabled` and `overridequickfindrecordlimitdisabled`.
  - **`<entity>`:** `enableprefiltering` and `prefilterparametername` were read but never written.
  - **`<link-entity>`:** empty `from` / `to` are now omitted instead of being written as `from="" to=""`, which made Dataverse silently return no rows. The documented "let Dataverse choose" join for system many-to-many relationships now works after Parse to Tree.
  - **Everything else that works is kept verbatim:** unknown attributes, namespaced attributes, namespace declarations (`xmlns:generator`) and legacy attributes (`version`, `output-format`, `mapping`, `uiname`, `uitype`). A default `xmlns`, which Dataverse rejects, is still removed.
- **New validation, verified against a live Dataverse environment:**
  - `aggregatelimit` must be 1–50,000;
  - `datasource` must be `retained` (documented) or `bin` (accepted by Dataverse);
  - `aggregate="rowaggregate"` is an error (use `rowaggregate="CountChildren"`);
  - aggregate queries must order by `alias` (`0x80041131`), and non-aggregate queries by `attribute` (`0x80041132`);
  - query hint names that aren't documented get a note, because Dataverse silently ignores them.

### 🏗️ Technical

- Model: `FetchNode.options` gained `aggregateLimit`, `dataSource`, `useRawOrderBy` and `queryHints` (replacing an unused `hints` object). `AttributeNode` gained `distinct` and `rowAggregate`. `OrderNode.attribute` is now optional, alongside a new `alias`. `FilterNode` gained the quick find flags. Every node gained `extraAttributes` for verbatim pass-through.
- New round-trip suite (`fetchxmlRoundTrip.test.ts`) over all Learn examples, committed as MIT-licensed fixtures with source URLs (`__fixtures__/learnFetchXml.ts`), plus real-world FetchXML (Advanced Find, saved views, SQL 4 CDS, report prefiltering). 194 unit tests.
- Live replay: every Learn example executed as written and as regenerated, through the PPTB `dataverseAPI` request path, with identical results for all 53 full queries.
- Small display fallbacks for alias-only orders: the tree label shows `alias (alias)`, and the grid shows sort arrows on aggregate columns ordered by alias. The full UI controls for the new attributes follow in #90b.

## [1.4.1-beta.2] - 2026-10-13

### 🔧 Fixed

- **Valid FetchXML is no longer blocked in the editor (#89, #48).** Previously *any* parser warning blocked Validate and Execute. That refused FetchXML Dataverse accepts, such as `<fetch xmlns:generator="MarkMpn.SQL4CDS">` from SQL 4 CDS, `useraworderby`, `aggregatelimit` and `<order alias>`.
  - **Principle:** everything the [FetchXML reference](https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/reference/) documents is supported. Undocumented behaviour verified to work is supported too. Only what is known not to work is blocked.
  - Every classification was checked against a live Dataverse environment through the PPTB `dataverseAPI` request path: 33 probes, 0 mismatches.
  - **Errors** (Execute is blocked) are things Dataverse is known to reject:
    - invalid attribute alias characters;
    - an unknown child element;
    - non-integer `top` / `count` / `page`;
    - `top` combined with `count`, `page` or `returntotalrecordcount`;
    - an unknown `link-type`;
    - an invalid filter `type`, aggregate or date grouping;
    - a missing `name` / `attribute` / `operator`;
    - an order with neither attribute nor alias;
    - a default `xmlns`.

    Parse to Tree can still build the tree and lists what it corrects or removes. Malformed XML, a missing `<entity>`, and a link-entity with empty `from=""` and `to=""` (Dataverse silently returns no rows) can't be parsed at all.
  - **Warnings** (with **Execute anyway**) are only for what can't be determined in the client: a link-entity without `from` / `to` (valid only for system many-to-many relationships), and an operator that isn't in the documented list.
  - **Notes** never block:
    - namespace declarations, namespaced attributes and unknown attributes (Dataverse ignores them);
    - documented attributes the visual builder doesn't support yet, including `datasource`;
    - `top` / `count` above 5,000 (Dataverse returns at most 5,000 rows);
    - the deprecated `neq` operator (works like `ne`);
    - extra `<entity>` elements (Dataverse uses the first).

    Common legacy attributes from Advanced Find and saved views (`version`, `output-format`, `mapping`, `uiname`, `uitype`) are accepted silently.
- **`link-type="natural"` is supported.** It's undocumented, but Dataverse accepts it; it's listed in Dataverse's own link-type error and was verified against a live org. It's preserved through Parse to Tree.
- **Parse to Tree no longer changes queries silently.** When it would remove or rewrite something, a confirmation dialog lists the changes under **Removed** and **Corrected**. Examples: `datasource="retained"`, which would otherwise read live data; `<order alias>`; an invalid alias.
  - Order elements that the tree can't represent are now dropped, with a note, instead of being rewritten as the invalid `<order attribute="" />`.
  - The misleading "Auto-corrected" label is gone.
- **Validate** shows at most one bar per level (Invalid FetchXML / "Dataverse might reject this query" / Notes) instead of one bar per finding. Lists are bulleted.

### 🏗️ Technical

- `ParseWarning` gained `severity` (`error` | `warning` | `info`) and `kind` (`invalid` | `ignored` | `dropped` | `corrected` | `advice`).
- New helpers: `getExecutionErrors()`, `getBlockingWarnings()` and `getParseToTreeChanges()`.
- Unknown-attribute checks now cover every element, using per-element attribute lists from the reference.
- New `ParseIssueList` component. The Parse to Tree confirmation uses a Fluent UI v9 `Dialog` (`modalType="alert"`, Cancel focused first).
- 44 new unit tests, 109 in total.

## [1.4.1-beta.1] - 2026-10-12

### 🔧 Fixed

- **Wrong attribute injected into the root entity (#54).** The root table was taken from the first entry of an alphabetically sorted list of the query's tables. That list was sorted *in place*, so a link-entity whose name sorts first (e.g. `bookableresource` before `msdyn_timeentry`) was treated as the root. Its primary key (`bookableresourceid`) was injected into the root `<entity>`, and its metadata also drove relationships, the layout and bulk delete.
  - The root now always comes from the query's `<entity>` element.
  - Metadata responses that arrive after the query changed are discarded.
  - Root metadata is only used when its `LogicalName` matches the current root.
- **FetchXML is no longer modified (#59).** The primary key used to be injected into the generated FetchXML. That broke aggregate queries (`0x8004111e: An attribute can not be requested when an aggregate operation has been specified…`), silently defeated `distinct`, and the injected attribute never appeared in the tree.
  - Validated on a live org through the PPTB `dataverseAPI` request path: Dataverse returns the root primary key for every non-aggregate, non-distinct query without it being selected ([Select columns](https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/select-columns?tabs=webapi)). Distinct queries return none ([Ordering and paging](https://learn.microsoft.com/power-apps/developer/data-platform/fetchxml/page-results?tabs=webapi#ordering-and-paging)).
  - What you see in the FetchXML pane, copy, save as a view, send to another tool or generate code from is now exactly what you built.
- **Record actions use real record IDs only.**
  - Record actions (Open, Copy URL, Delete, Bulk Delete, Run Workflow) are enabled only when the results contain the table's primary key.
  - For aggregate and distinct results they are disabled, and a "Record actions unavailable" indicator explains why. Previously, Open/Copy URL could be clicked for an aggregate row and used a random ID.
  - Grid row IDs are now unique and stable even when a 1:N join repeats a record. Synthetic row IDs are never passed to record actions.

### 🏗️ Technical

- `generateFetchXml(fetchNode)` no longer takes a `primaryIdAttribute` parameter.
- New `getQueryEntities()` (`model/treeUtils.ts`) and `buildRowIdentity()` (`ui/RightPane/rowIdentity.ts`), with unit tests: 65 tests in total.
- **Unit test baseline (#64).** Added Vitest (`npm test`, `npm run test:watch`, `npm run coverage`) with jsdom, plus 52 characterization tests for the FetchXML serializer, parser (including a parse → generate → parse round-trip of the #54 query), paging-attribute rewriting, alias utilities and the operator catalogue.
- **Lint cleanup, part 1 (#65).** ESLint errors reduced to zero with no behaviour change:
  - `useBuilder` / `BuilderContext` moved to `state/builderContext.ts`;
  - `useTheme` / `ThemeContext` moved to `shared/contexts/useTheme.ts`;
  - `getCellRenderer` moved to `RightPane/getCellRenderer.tsx` (React Fast Refresh: component modules export only components);
  - removed two `any` types in `ResultsGrid.tsx`;
  - `_`-prefixed bindings are now allowed as intentionally unused.
  - The remaining `react-hooks/exhaustive-deps` warnings can affect runtime behaviour and are handled separately.

## [1.4.0] - 2026-07-01

### ✨ Added

#### Tool-to-Tool (T2T) invocation

FetchXML Studio now participates in PPTB Tool-to-Tool (T2T) invocation in both directions. This feature was iterated through the `1.2.2-beta.*` and `1.2.3-beta.*` prereleases (detailed below); `1.4.0` is its first stable release. All T2T behavior is capability-gated and feature-detected, so standalone use and hosts without invocation/discovery support are unaffected. `features.minAPI` stays `1.2.2`.

- **Send to Tool (caller)** — Send the current FetchXML (plus root entity) to another PPTB tool. Targets are discovered automatically via the capability registry (`invocation.findToolsByCapability("fetchxml")`); the "Send to Tool" dropdown lists installed tools that declare the `fetchxml` capability, excluding FetchXML Studio itself (matched on the runtime tool id from `getToolContext()`). One-way, fire-and-forget handoff via `launchTool(..., { noReturn: true })`.
- **Callee (inbound prefill + return)** — When launched by another tool, FetchXML Studio consumes the inbound launch context to pre-populate the builder (resolution priority `fetchXml` → `viewRef` → `entityLogicalName`; the root entity is always derived from the FetchXML). A "Return FetchXML" button (shown only when launched as a callee) returns `{ fetchXml }` to the caller via `returnData()`.
- **Contract** — `pptb.config.json` declares `capabilities: ["fetchxml"]`, a `prefill` schema, and a `returnTopic`.

### 🏗️ Technical

- Depends on `@pptb/types` `1.2.3` (stable). New modules: `src/features/fetchxml/api/invocation.ts`, `src/shared/hooks/useLaunchContext.ts`, `src/shared/hooks/useSendToTools.ts`, `src/features/fetchxml/ui/Toolbar/SendToToolButton.tsx`. See the `1.2.x-beta.*` entries below for the full iteration history.

## [1.3.1] - 2026-05-30

### 🔧 Fixed

- **Double sort arrows on results grid column headers** (#22, #35) — The Fluent UI v9 `DataGrid` component renders its own sort indicator when `sortable` is set without a controlled `sortState`. This caused both Fluent's built-in arrow and the custom `renderHeaderCell` multi-sort arrow to render simultaneously. Fixed by passing a controlled `sortState` sentinel value (`sortColumn: "__sort_managed_externally__"`) that never matches any real column ID, preventing Fluent from rendering its internal indicator. The custom FetchXML-driven sort arrows in the column headers are now the sole source of truth.

- **"Parse to Tree" injects incorrect primary key for activity entities** (#37) — Standard entities follow the `${entityname}id` naming convention (e.g. `accountid`, `contactid`), but activity entities (`email`, `task`, `phonecall`, `fax`, `letter`, `appointment`, and custom activities) all inherit from `activitypointer` and use `activityid` as their primary key. The previous code hardcoded the `${entityname}id` pattern everywhere, causing `emailid`, `taskid`, etc. to be injected into the FetchXML query tree — attributes that do not exist in Dataverse. Fixed by threading `EntityMetadata.PrimaryIdAttribute` (the authoritative value from the Dataverse metadata API) through the full call chain. No fallback pattern or guessing — the primary key is only injected when the metadata is available.

### 🏗️ Technical

- `fetchxml.ts` — `generateFetchXml(fetchNode, primaryIdAttribute?)` accepts the PK from the caller; only injects the primary ID attribute when explicitly provided.
- `layoutxml.ts` — `generateLayoutFromFetchXml(fetchQuery, primaryIdAttribute?, attributeTypeMap?)` — PK is now optional; stored in `LayoutXmlConfig.primaryIdAttribute` when provided.
- `builderStore.tsx` — `ViewLoadInfo` now includes `originalFetchXml: string`; `SYNC_LAYOUT_WITH_FETCHXML` action and `syncLayoutWithFetchXml()` both accept `primaryIdAttribute?`; the store no longer derives or guesses the primary key itself.
- `ResultsGrid.tsx` — `primaryIdAttribute` prop replaces the old `${entityName}id` `useMemo`; `sortState` sentinel eliminates the double-arrow rendering.
- `PreviewTabs.tsx` — threads `primaryIdAttribute?` down to `ResultsGrid`.
- `AppShell.tsx` — passes `entityMetadata.PrimaryIdAttribute` to all call sites: `generateFetchXml`, `syncLayoutWithFetchXml`, `setLoadedView` (via `originalFetchXml`), and `<PreviewTabs>`.

---

## [1.3.0] - 2026-05-29

### ✨ Added

#### Code Generation Panel (#38)
- **Code tab** — New tab in the right pane (alongside FetchXML, LayoutXML, Results) with a tabbed panel that generates ready-to-use code from the current query in seven formats. Async formats (C# QueryExpression, SQL) run in parallel and cancel automatically when the query changes.

#### C# QueryExpression (#39, #40)
- Converts FetchXML to a full `QueryExpression` SDK object graph via the Dataverse `FetchXmlToQueryExpression` Web API function.
- Emits `ColumnSet`, `FilterExpression`, `ConditionExpression`, `LinkEntity`, `OrderExpression`, `XrmAttributeExpression`, `PagingInfo`, `TopCount`, `Distinct`, and `NoLock`.
- Full aggregate query support — `XrmAggregateType` (Count, CountColumn, Sum, Avg, Min, Max) and `XrmDateTimeGrouping` (Day, Week, Month, Quarter, Year, FiscalPeriod, FiscalYear).
- Correctly resolves all Dataverse API enum values returned as strings (`ConditionOperator`, `JoinOperator`, `LogicalOperator`, `OrderType`, `XrmAggregateType`, `XrmDateTimeGrouping`) via a shared `resolveEnum()` helper.
- Correctly unwraps .NET-serialized condition values (`{ "Type": "System.Int32", "Value": 0 }`) to C# integer / string / GUID literals via `unwrapODataValue()`.

#### C# FetchExpression (#43)
- Wraps the FetchXML in `new FetchExpression(@"...")` using a C# verbatim string literal for multi-line XML.

#### JavaScript (#43)
- Generates an `Xrm.WebApi.retrieveMultipleRecords` call for model-driven app JS, PCF components, and browser console.

#### pac CLI (#43)
- Generates a `pac org fetch --xml "..."` command for the Power Platform CLI.

#### Power Automate (#43)
- Field-by-field form mirroring the Dataverse "List rows" connector UI — not a plain code dump.
- Displays Table name, Select Columns, Filter Rows, Sort By, Top Count, and Fetch Xml Query fields with individual copy buttons and flash confirmation feedback.
- Table name resolved from `EntityDefinitions` metadata (already cached from entity selection) — accurate OData entity set name, not a heuristic pluralisation.

#### Web API (#43)
- Full OData URL with URL-encoded FetchXML, required request headers, a `curl` snippet, and a PowerShell `Invoke-RestMethod` example.
- Entity set name resolved from the same metadata cache as the Power Automate tab.

#### SQL (#39)
- T-SQL generated via the Dataverse `FetchXMLToSQL` Web API function (undocumented — labelled "Preview" with a tooltip warning).
- Robust response-property fallback parsing handles multiple possible response key names.

### 🏗️ Technical

- Added `src/features/fetchxml/engine/` — new code-generation module:
  - `queryExpressionTypes.ts` — TypeScript interfaces mirroring the Dataverse QE JSON schema; all enum fields typed as `number | string` to match actual API wire responses.
  - `queryExpressionCodegen.ts` — C# SDK code emitter with `resolveEnum()` and `unwrapODataValue()` helpers for robust handling of string-name enums and .NET-serialized value wrappers.
  - `fetchxmlCodeGenerators.ts` — Sync code generators (FetchExpression, JavaScript, pac CLI, Power Automate spec, Web API); pure functions with no API calls required.
- Added `src/features/fetchxml/ui/RightPane/PowerAutomatePane.tsx` — field-by-field form component (3-column grid: label | input | copy button) with "N of N populated" badge and "Copy all" action.
- Added `src/features/fetchxml/ui/RightPane/CodePanel.tsx` — 7-tab code generation panel; async tabs run in parallel with abort-on-change cancellation.
- `PreviewTabs.tsx` — Added Code tab with `Code20Regular` icon.
- `pptbClient.ts` — Added `fetchXmlToQueryExpression` (calls `FetchXmlToQueryExpression` Dataverse function) and `fetchXmlToSQL` (calls `FetchXMLToSQL`) with multi-property fallback response parsing.

## [1.2.3-beta.3] - 2026-07-01

### 🏗️ Technical

- Upgraded `@pptb/types` `1.2.3-beta.0` → `1.2.3` (stable) ahead of merging the T2T branch into `dev`. Types are compile-time only, so there is **no runtime change** — the API surface FetchXML Studio uses (capability discovery, `launchTool` `noReturn`, `getToolContext`) is identical in the stable release. `features.minAPI` stays at `1.2.2`; discovery remains feature-detected and degrades gracefully on older hosts.

## [1.2.3-beta.2] - 2026-07-01

### 🐛 Fixed

- **Send to Tool no longer spins forever.** The launch is now fire-and-forget — previously the button awaited `launchTool`, whose promise doesn't resolve until the callee window closes, so the spinner stayed up for the whole session (reported when sending FXS → Bulk Data Studio). This is purely a caller-side fix; a callee does **not** need to declare a `returnTopic` to avoid it.
- **Always shows a "Send to Tool" dropdown.** Previously a single discovered tool collapsed the toolbar control into a button labelled with that tool's name; it now consistently reads "Send to Tool" and lists the target(s) in the menu.
- **Each target shows its tool id on its own line** beneath the display name in the menu.
- **FetchXML Studio no longer lists itself** as a target. Self-exclusion now matches on the runtime tool id from `getToolContext()` (with the npm package id as a fallback), since discovery reports the runtime id (e.g. `npm-mohsinonxrm-pptb-fetchxml-studio`) rather than the npm package name.

## [1.2.3-beta.1] - 2026-06-17

### ✨ Added

#### Tool-to-Tool (T2T) — capability-based tool discovery

The "Send to Tool" target list is now populated automatically via the PPTB capability registry instead of a manually maintained list. Requires **`@pptb/types` ≥ 1.2.3-beta.0** and a host that exposes capability discovery.

- **Automatic discovery** — FetchXML Studio calls `toolboxAPI.invocation.findToolsByCapability("fetchxml")` to find installed tools that declare the `fetchxml` capability, excludes itself, and lists them in the Send to Tool button (single button for one match, dropdown for several). Hidden when no matches or when the host lacks discovery — feature-detected at runtime, so older hosts degrade gracefully.
- **One-way send** — Launches now pass `noReturn: true`, the dedicated flag for the "Send To" pattern, which suppresses the callee's "Return to [Caller]" banner since FXS isn't waiting for data back.

### 🔧 Changed

- **Removed the manual "Tool Integration" settings.** The Settings → Tool Integration section and the `targetTools` display setting are gone; discovery replaces them entirely.

### 🏗️ Technical

- Bumped `@pptb/types` `1.2.2-beta.1` → `1.2.3-beta.0`, which now types `invocation.findToolsByCapability` / `getKnownCapabilityTags`, the `capabilities` field on `InvocationConfig`, the `CapabilityTag`/`KnownCapabilityTag` types, and `launchTool`'s `noReturn` option. Removed the local `InvocationAPI` interface in `invocation.ts` in favor of the now-published host types.
- `src/features/fetchxml/api/invocation.ts` — Added `DiscoveredTool` + `discoverFetchXmlTools()` (feature-detected; filters out our own id; defaults `name` to `id`); added `noReturn: true` to `sendFetchXmlToTool`.
- `src/shared/hooks/useSendToTools.ts` — New hook; discovers send targets once on mount.
- `src/app/AppShell.tsx` — Uses `useSendToTools`; Send to Tool slot now gated on `isT2TSupported() && sendToTools.length > 0`.
- `src/features/fetchxml/ui/Toolbar/SendToToolButton.tsx` — Prop changed from `targetTools: string[]` to `tools: DiscoveredTool[]`; labels use the discovered tool name.
- `src/features/fetchxml/ui/Settings/SettingsDrawer.tsx` — Removed the Tool Integration section, its handlers/state/styles, and now-unused imports.
- `src/features/fetchxml/model/displaySettings.ts` — Removed `targetTools` from `DisplaySettings` and the defaults.

## [1.2.2-beta.2] - 2026-06-16

### ✨ Added

#### Tool-to-Tool (T2T) Invocation — Callee (prefill + return)

FetchXML Studio can now be *launched by* another PPTB tool, pre-populated with an inbound query, and hand a query back. Completes the round-trip alongside the existing caller support.

- **Inbound prefill** — On launch via T2T, FetchXML Studio reads its launch context and pre-populates the builder. Resolution priority is `fetchXml` → `viewRef` → `entityLogicalName`: a `fetchXml` string is loaded directly; a `viewRef` has its FetchXML retrieved from the referenced `savedquery`/`userquery`; and a bare `entityLogicalName` starts a fresh query on that entity. When `fetchXml` is present the root entity is **derived from the FetchXML itself** and any `entityLogicalName` hint is ignored, because a mismatched value would break this metadata-driven tool's lookups.
- **Return FetchXML button** — When launched as a callee, a "Return FetchXML" button appears in the FetchXML toolbar. It returns `{ fetchXml }` (the current editor-or-tree query) to the caller via `returnData()`, which the host resolves as the caller's `launchTool(...)` result. This is intentionally separate from the host-injected "Return to [Caller]" banner, which only navigates back and resolves the caller's promise with `null`.
- **`pptb.config.json`** — Added the `fetchxml` capability tag (for discovery via `findToolsByCapability`) and a `returnTopic` describing the `{ fetchXml }` return shape. Relaxed the prefill contract so `entityLogicalName` is optional/hint-only.

### 🏗️ Technical

- `src/features/fetchxml/api/invocation.ts` — Added callee helpers: `getLaunchContext()`, `resolveLaunchPrefill(context)` (returns a `{ kind: "fetchxml" | "entity" }` action following the `fetchXml` → `viewRef` → `entityLogicalName` priority; resolves `viewRef` by reusing the `dataverseAPI.queryData` view-read route filtered to a single record), `returnDataToInvokingTool(data)`, and `returnFetchXmlToInvokingTool(fetchXml)`. Added `FetchXmlStudioLaunchPrefill` type and `LaunchPrefillAction` union.
- `src/shared/hooks/useLaunchContext.ts` — New hook. Calls `getLaunchContext()` once on mount and exposes `{ loading, isCallee, context }` so detection happens in one place.
- `src/app/AppShell.tsx` — Consumes the prefill exactly once on launch (loads incoming FetchXML via `builder.loadFetchXml`), and passes `isCallee` to `PreviewTabs`.
- `src/features/fetchxml/ui/RightPane/PreviewTabs.tsx` — Added `isCallee?` prop and a `ReturnFetchXmlButton` (gated on `isCallee`) rendered next to Execute; uses a `getCurrentXml()` helper that returns the live editor buffer when in editor mode.

### 🔧 Changed

- **"Send to Tool" button visibility** — The caller button is now hidden entirely unless at least one target tool is configured under Settings → Tool Integration (previously it rendered as a disabled button with a tooltip). The two T2T toolbar actions are now strictly capability-gated and never change meaning by mode: **Return FetchXML** shows only when launched as a callee (`isCallee`); **Send to Tool** shows only when targets are configured.

## [1.2.2-beta.1] - 2026-05-25

### ✨ Added

#### Tool-to-Tool (T2T) Invocation — Caller

FetchXML Studio can now send the active query to any other PPTB tool that accepts a FetchXML prefill payload. Requires **PPTB host ≥ 1.2.2**.

- **Send to Tool button** — A new "Send to Tool" button appears in the toolbar (alongside Save View) whenever the PPTB host exposes the `toolboxAPI.invocation` API. Three interaction modes depending on how many target tools are configured:
  - *No tools configured* — Button is disabled with a tooltip pointing to Settings → Tool Integration.
  - *One tool configured* — Single button; click launches the tool directly.
  - *Multiple tools configured* — Dropdown menu listing all configured tools; click an item to launch.
- **Settings → Tool Integration section** — New section in the Settings drawer to manage the list of target tool npm package IDs (e.g. `@linked365/pptb-bulk-data-studio`). Supports add (text input + Enter/Add button) and remove (× button per item). The list is persisted via `toolboxAPI.settings` alongside other display preferences.
- **Active connection forwarding** — The caller automatically retrieves the currently active Dataverse connection and forwards its ID as `primaryConnectionId` when launching the target tool, so the callee opens against the same environment.
- **`pptb.config.json`** — Added PPTB callee contract file at the repository root. Declares the prefill schema this tool accepts when *receiving* a T2T invocation from another tool (see [Callee Contract](#-callee-contract-pptbconfigjson) in the README). `viewRef` is modelled as a Dataverse EntityReference: required fields `id` (UUID string) and `entityLogicalName` (enum: `"savedquery"` | `"userquery"`).

### 🏗️ Technical

- `src/features/fetchxml/api/invocation.ts` — New module. Defines a local `InvocationAPI` interface (mirrors the PPTB host API not yet in `@pptb/types`) and exposes `isT2TSupported()` and `sendFetchXmlToTool(targetToolId, { fetchXml, entityLogicalName })`.
- `src/features/fetchxml/ui/Toolbar/SendToToolButton.tsx` — New toolbar component. Handles the disabled / single / multi-tool rendering variants; calls `sendFetchXmlToTool`; surfaces errors via `toolboxAPI.utils.showNotification`.
- `src/features/fetchxml/model/displaySettings.ts` — Added `targetTools: string[]` (default `[]`) to `DisplaySettings` interface and `defaultDisplaySettings`.
- `src/features/fetchxml/ui/Settings/SettingsDrawer.tsx` — Added Tool Integration section with add/remove UI. Added `Input`, `Field`, `Add20Regular`, `Dismiss16Regular`, `PlugConnected20Regular` to imports.
- `src/features/fetchxml/ui/RightPane/PreviewTabs.tsx` — Added `sendToToolButton?: ReactNode` prop; rendered unconditionally (all tabs) next to `saveViewButton`.
- `src/app/AppShell.tsx` — Imports `SendToToolButton` + `isT2TSupported`; passes `sendToToolButton` prop to `PreviewTabs` gated on `isT2TSupported()`.
- `package.json` — `features.minAPI` bumped from `1.2.0` → `1.2.2` to reflect the new PPTB host requirement. `scheduler` added to `devDependencies` (required peer dep of `@fluentui/react-context-selector` that was missing from the install tree).

#### Packaging fixes (resolves #33)

- **`icon` path corrected** — `"icon"` field in `package.json` was missing the `icons/` directory prefix (`"icon-insider.svg"` → `"icons/icon-insider.svg"`). Icon was not resolvable by PPTB at install time.
- **`files` array expanded** — Added `"icons"`, `"index.html"`, `"LICENSE"`, `"README.md"`, `"CHANGELOG.md"`, `"SECURITY.md"` alongside the existing `"dist"` and `"npm-shrinkwrap.json"` entries. Previously the `icons/` folder (referenced by the `"icon"` field) and all root-level docs were absent from the published package.
- **Production source maps disabled** — Added `sourcemap: false` to `vite.config.ts` `build` options. Monaco worker source maps were silently adding ~17 MB to the package; disabling them brings the published size down to ~3–4 MB.

---

## [1.2.1] - 2026-04-07

### ✨ Added

- **Copy button in editor mode** — The FetchXML editor toolbar now includes a Copy button when in editor mode, making it consistent with the read-only toolbar. Previously Copy was only available when the editor was not in edit mode.

### 🔧 Fixed

- **Results grid column overlap** — Column widths are now estimated dynamically from header text (capped at 400 px) so adjacent columns no longer overlap on first render. All cells use `TableCellLayout truncate` for clean overflow.
- **Results grid header/row misalignment** — Removed a stray CSS class from `DataGridBody` that was causing header and row widths to drift out of sync when the grid had overflowing content.
- **Alias validation in property editors** — Typing an invalid alias character (space, hyphen, special character) in `AttributeEditor` or `LinkEntityEditor` now sanitizes the value in real time: invalid characters are stripped, and a leading digit is prefixed with `_`.
- **Alias validation in parser** — When parsing FetchXML (both *Parse to Tree* and *Execute*), invalid aliases are now automatically sanitized. A parse warning describes the correction (e.g. *"Alias 'this is id' had invalid characters and was corrected to 'thisisid'."*) instead of silently forwarding the invalid alias to Dataverse where it would cause an API error.
- **Execute blocked when alias warnings are present** — Clicking Execute in editor mode now validates the XML completely before sending it to Dataverse. If parse warnings exist (e.g. an invalid alias that wasn't auto-corrected via *Parse to Tree*), execution is blocked and the warning is surfaced in a message bar above the editor with a hint to use *Parse to Tree* to auto-correct. Previously the bad alias was silently sent to Dataverse and the error appeared in the Results tab.
- **Editor state preserved across tab switches** — Switching from the FetchXML tab to Results or LayoutXML and back no longer resets editor mode or discards the edited XML. The editor component is now always mounted (hidden via `display: none` when not active) so Monaco state — editor mode toggle, cursor position, edit buffer — is fully preserved.
- **Validate contradictory messages** — *Validate* no longer shows both a "Valid" success message and warnings simultaneously. When warnings are present, validate now shows each warning plus an "Action required" notice and stops — the "Valid" success message is only shown when there are zero warnings.
- **Parse to Tree corrections shown as informational** — Auto-corrected alias warnings from *Parse to Tree* are now shown with `intent="info"` (blue) rather than `intent="warning"` (yellow), correctly communicating that the tool has already resolved the problem.
- **Execute API errors surfaced** — Dataverse API errors that occur during query execution are now captured and displayed in a message bar in the Results tab. Previously they were only visible in the browser console.

### 🏗️ Technical

- Added `src/features/fetchxml/model/aliasUtils.ts` — `isValidAlias()` and `sanitizeAlias()` shared utilities enforcing the Dataverse alias constraint (`[A-Za-z_][A-Za-z0-9_]*`).
- `fetchxmlParser.ts` — `parseAttribute` and `parseLinkEntity` now import `sanitizeAlias`; invalid aliases are corrected in place and described in the parse warning rather than propagated as-is.
- `PreviewTabs.tsx` — `FetchXmlEditor` is always mounted; `handleExecute` blocks on parse warnings; navigating back to the FetchXML tab clears any stale editor validation error banner.
- `AppShell.tsx` — `handleExecute` accepts an optional `xmlOverride` (used when editor mode is active); `executeError` state threads Dataverse API errors back to the `PreviewTabs` message bar.

---

## [1.2.0] - 2026-04-03

### ✨ Added

#### Query Scope Settings
- **Entity Scope Mode** — New setting (persisted across sessions) to control which entities appear in the entity dropdown:
  - **Publisher + Solution** — Select a publisher, then narrow to specific solutions; only entities belonging to those solutions are shown
  - **Solution Only** — Skip the publisher step and pick solutions directly
  - **All Entities** — Show every entity in the environment (no solution filter)
- **Advanced Find Only toggle** — When enabled (default), entities and attributes are limited to those marked `IsValidForAdvancedFind = true`, matching the classic Advanced Find behavior. Disabling shows all entities and attributes — including system and developer-only tables — useful for building admin or integration queries. The filter is applied locally so toggling is instant with no additional API call.
- Scope mode and Advanced Find preference are persisted individually via `toolboxAPI.settings` and survive across sessions.

#### Monaco Editor — Local Bundling
- Monaco is now fully bundled in `dist/` instead of being fetched from a CDN at runtime.
- Eliminates CSP errors and ensures line numbers, syntax highlighting, and all editor features work correctly in the PPTB host environment without network access to external CDNs.

### 🔧 Fixed

- **Internal solutions in Solution-only mode** — Solutions from `isreadonly = true` publishers (Microsoft, system publishers) are now excluded from the solution picker, consistent with what Publisher + Solution mode shows. Previously some Microsoft-owned visible solutions appeared in the list.
- **Parse-to-tree no longer resets the entity** — Pasting FetchXML into the editor and clicking "Parse to Tree" no longer wipes the selected entity. The validation that auto-clears the entity selection now only fires when there is an active solution filter in place (i.e. specific solutions have been selected) and the entity has dropped out of scope — not when the entity was set programmatically via the XML editor.
- **Entity list cache race condition** — `loadAllEntities` no longer accepts an `advancedFindOnly` parameter. It always fetches all entities from the server (no `$filter=IsValidForAdvancedFind eq true`). The Advanced Find filter is now applied locally in the EntitySelector `memo`. This eliminates a bug where an earlier `advancedFindOnly=true` load could poison the cache and cause subsequent `advancedFindOnly=false` calls to silently return the wrong (filtered) set.
- **Privilege check console noise** — `checkPrivilegeByName` errors for privileges that don't exist in the environment (e.g. `prvDeleteGitorganization` for system tables) are now logged as `console.warn` instead of `console.error`. The UI behavior is unchanged.
- **CSP exception** — Removed the invalid `*.crm*.dynamics.com` wildcard from `cspExceptions` (browsers reject multi-depth subdomain wildcards). The only `connect-src` exception kept is `https://*.dynamics.com`.

### 🏗️ Technical

- `useAccessMode` preloads only the AF-valid entity metadata cache (`allEntityMetadataCache`) on startup — used by publisher-solution and solution-only modes. The all-entities cache is populated lazily the first time "All Entities" scope mode is used.
- `loadAllEntities` / `useLazyMetadata.loadEntities` signatures simplified (no `advancedFindOnly` param — always fetches everything).
- `vite.config.ts` — `manualChunks` splits Monaco into its own chunk (`monaco-editor-*.js`, ~3.7 MB; `monaco-editor-*.css`, ~145 kB).
- TypeScript strict compile: **zero errors** (`tsc -b --noEmit`).

---

## [1.1.0] - 2026-03-23

### ⬆️ Upgraded

- **`@pptb/types` 1.0.7 → 1.2.0** — now the authoritative source for all PPTB host API types (`window.dataverseAPI`, `window.toolboxAPI`). Added to `tsconfig.app.json` `types` array so global augmentations apply project-wide without per-file triple-slash references.
- **`features.minAPI`** set to `"1.2.0"` in `package.json` to enforce the correct PPTB host version at install time.

### ✨ Added

#### Native File Save Dialog
- Both export paths (local ExcelJS export and Dataverse `ExportToExcel` action) now use `window.toolboxAPI.fileSystem.saveFile` when running inside the PPTB desktop host, presenting a native OS save-file dialog instead of a forced browser blob download.
- Graceful fallback to browser blob/anchor download when running in standalone or dev context (i.e. when `window.toolboxAPI` is not available).

#### Connection Environment Awareness
- `PptbContext` now exposes `environment?: "Dev" | "Test" | "UAT" | "Production"` sourced from the active `DataverseConnection`.
- Subscribes to `connection:updated`, `connection:created`, and `connection:deleted` PPTB events to keep the field in sync dynamically.

#### Package Manifest Hardening
- Added top-level `"icon"` field pointing to `icons/icon.svg` (replacing deprecated `configurations.iconUrl`).
- `"features"` block added: `{ "multiConnection": "none", "minAPI": "1.2.0" }`.
- `cspExceptions` migrated from plain-string arrays to the required object format with `domain` + `exceptionReason` fields (+ `optional: true` on style-src).
- Added `"validate": "pptb-validate"` npm script for pre-publish manifest validation.
- Added `"finalize-package": "npm run build && npm shrinkwrap"` convenience script.

### ♻️ Refactored

#### `pptbClient.ts`
- Removed the entire hand-written `declare global { interface Window { dataverseAPI?: { ... } } }` block (~60 lines). The `window.dataverseAPI` global is now typed entirely by `@pptb/types`.
- Added local `DataverseFetchXmlResponse` interface to capture OData response annotations beyond what `@pptb/types` `FetchXmlResult` declares (`@Microsoft.Dynamics.CRM.totalrecordcount`, `morerecords`, `pagingcookie`, `totalrecordcountlimitexceeded`). These are OData wire annotations returned directly by Dataverse — not fabricated by PPTB — so the cast is safe at runtime.
- `downloadBase64File()` changed from `void` to `async Promise<void>`; uses `fileSystem.saveFile` when available.

#### `usePptbContext.ts`
- Removed the entire hand-written `declare global { interface Window { toolboxAPI?: { ... } } }` block. The `window.toolboxAPI` global is now typed entirely by `@pptb/types`.
- `PptbContext` interface: removed legacy `organizationId?: string` (not present in `DataverseConnection` v1.2.0 types); replaced with `environment?: "Dev" | "Test" | "UAT" | "Production"`.

#### `excelExport.ts`
- `downloadExcelFile()` changed from `void` to `async Promise<void>`; uses `fileSystem.saveFile` when available.

#### `AppShell.tsx`
- Both download call sites updated with `await` to match the new async signatures.

### 🔧 Technical

- TypeScript strict compile: **zero errors** (`tsc -b --noEmit`).
- `pptb-validate`: **✔ Validation passed**.

---

## [1.0.6] - 2026-01-14

### ✨ Added

#### Select Attributes Dialog (#12)
- **Bulk Attribute Selection**: New "Select Attributes" modal dialog for efficient multi-attribute selection
  - Accessible from entity and link-entity context menus in the tree view
  - Works on root entity, link-entities, and nested link-entities at any level
- **Smart Selection Grid**: DataGrid showing all available entity attributes
  - Three sortable columns: Logical Name, Display Name, and Data Type
  - Pre-selects currently selected attributes with checkboxes
  - Multi-select support for bulk add/remove operations
- **Search & Filter**: Integrated SearchBox for quick attribute filtering
  - Filters across all columns (logical name, display name, data type)
  - Real-time filtering as you type
- **Fixed Headers**: Column headers remain visible while scrolling through attributes
- **Confirmation Required**: Changes only applied when user clicks Apply button
  - Cancel button discards changes without affecting the tree
- **Smart Updates**: Intelligently adds new attributes and removes deselected ones
  - Preserves existing attributes that remain selected
  - Maintains attribute order and properties
- **Performance**: Leverages metadata cache for fast attribute loading
  - Falls back to API loading if attributes not cached
  - Shows only attributes valid for Advanced Find

### 🔧 Technical

- Added `SelectAttributesDialog` component with FluentUI DataGrid
- New `UPDATE_ATTRIBUTES` action in builderStore for bulk attribute operations
- Enhanced TreeView with dialog state management and attribute loading
- Integrated with existing metadata caching system

## [1.0.0] - 2024-12-15

### 🎉 Initial Release

FetchXML Studio v1.0.0 - A powerful FetchXML query builder for Power Platform ToolBox.

### ✨ Features

#### Query Builder
- Tree-based visual query builder with hierarchical FetchXML structure
- Full entity, attribute, filter, order, and link-entity support
- Context-aware properties panel for each node type
- Nested filter groups with AND/OR logic
- Support for all FetchXML operators (60+ operators)
- Aggregate queries with groupby and distinct
- Query hints for performance optimization

#### Relationships & Joins
- Relationship picker with 1:N, N:1, N:N categorization
- Inner and outer join support
- Filter link-entity for any/all/not any/not all scenarios
- Value-of conditions for cross-entity comparisons
- Entity name conditions for outer join filtering

#### Results Grid
- Virtualized DataGrid for large datasets (react-window)
- Rich cell rendering for lookups, option sets, dates, currency
- Multi-column sorting (click + Shift+click)
- Row selection (single and multi-select)
- Resizable and reorderable columns
- Formatted values with raw value toggle

#### FetchXML Editor
- Monaco editor with XML syntax highlighting
- Bi-directional editing (visual ↔ XML)
- Parse FetchXML to visual builder
- Copy to clipboard
- LayoutXML preview tab

#### Views
- Load system and personal views
- Optimized view execution via SavedQuery/UserQuery APIs
- Save queries as personal views
- Update existing views
- Solution-aware save (add to solution)

#### Data Operations
- Export to Excel with native data types
- Delete selected records
- Bulk delete jobs (async)
- Run on-demand workflows on selection
- Batch progress tracking with ETA

#### User Experience
- Dark/Light theme support (follows PPTB theme)
- Lazy metadata loading
- Intelligent caching (per-session)
- Resizable split panes
- Keyboard shortcuts (Ctrl+Enter to execute)

#### Security
- Privilege-aware operations
- Export/Delete privilege checks
- Bulk delete privilege validation
- Workflow execution privilege checks

### 🏗️ Technical

- Built with React 19 and TypeScript 5.9
- Fluent UI v9 components
- Monaco Editor integration
- ExcelJS for native Excel export
- Vite build tooling
- Power Platform ToolBox integration via @pptb/types

### 📚 Documentation

- Comprehensive README with feature overview
- Debug logging system documentation
- Project structure guide
- Contributing guidelines

---

## Development History

### Pre-release commits (dev branch)

- `feat: Beta release enhancements - Settings, Export, and UX improvements`
- `feat(preview): add LayoutXML tab to preview pane`
- `feat(commands): add record action commands - delete, bulk delete, workflow`
- `feat(columns): Add/Edit Columns panels with related entity support`
- `feat(export): add Export to Excel with status feedback and privilege check`
- `feat(paging): fix paging with cookies and page size support`
- `feat(grid): multi-entity metadata & column display name fixes`
- `feat(builder): Sprint 1 - Foundation & Layout improvements`
- `feat(save): implement Save View functionality`
- `feat(sort): Add multi-column sort with FetchXML integration`
- `feat(results): Add Column from Results Grid`
- `feat(views): Load view LayoutXML for column configuration`
- `feat(layout): Add column resize and reorder`
- `feat(layout): Add LayoutXML foundation`
- `feat(filter): Add filter link-entity support for any/not any/all scenarios`
- `feat(condition): Add valueof cross-entity comparison`
- `feat(condition): Add valueof same-row column comparison`
- `feat(condition): Add entityname support for outer join filtering`
- `feat(views): Add Load View picker and optimized view execution`
- `feat(parser): Add FetchXML parser with Monaco editor dialog`
- `feat: Implement Phases 1-4 - DataGrid UI polish`
- `feat: add filter consistency, cascading validation, and global metadata caching`
- `feat(entity-selector): implement advanced filtering with publisher/solution multiselect`
- `feat(ui): add resizable panes with visual grip indicators and command bar`
- `Initial commit - setup main branch`
