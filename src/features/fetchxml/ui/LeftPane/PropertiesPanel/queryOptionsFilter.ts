/**
 * Which query options the query node's inspector shows (#285): a search, and advanced options
 * behind "Show advanced". An advanced option that is set always shows, so nothing set is hidden.
 */

export interface QueryOptionEntry {
	key: string;
	/** Its section heading, in the order sections appear */
	section: string;
	label: string;
	/** More words the search finds it by: its FetchXML attribute name, for one */
	terms?: string;
	advanced?: boolean;
	/** Set in the query */
	set?: boolean;
	/** Was set while this editor was open: stays, so clearing it doesn't make the field vanish */
	kept?: boolean;
}

export interface QueryOptionsView<T extends QueryOptionEntry> {
	shown: T[];
	/** The sections with an option shown, in order */
	sections: string[];
	/** Advanced options not shown because Show advanced is off (0 while searching) */
	hiddenAdvanced: number;
}

const matches = (entry: QueryOptionEntry, query: string) =>
	`${entry.section} ${entry.label} ${entry.terms ?? ""}`.toLowerCase().includes(query);

/** Search finds advanced options too; without one, advanced options show only when on, set or kept. */
export function filterQueryOptions<T extends QueryOptionEntry>(
	entries: readonly T[],
	search: string,
	showAdvanced: boolean,
): QueryOptionsView<T> {
	const query = search.trim().toLowerCase();
	const visible = (e: T) => !e.advanced || showAdvanced || !!e.set || !!e.kept;
	const shown = query ? entries.filter((e) => matches(e, query)) : entries.filter(visible);
	return {
		shown,
		sections: [...new Set(shown.map((e) => e.section))],
		hiddenAdvanced: query ? 0 : entries.filter((e) => !visible(e)).length,
	};
}
