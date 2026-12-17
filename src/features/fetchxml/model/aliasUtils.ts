/**
 * Utilities for validating and sanitizing FetchXML alias values.
 *
 * Dataverse alias rules:
 *   - Allowed characters: [A-Za-z0-9_]
 *   - First character must be a letter or underscore: [A-Za-z_]
 */

import type { FetchNode, NodeId } from "./nodes";
import { collectAllLinkEntities } from "./treeUtils";

const ALIAS_INVALID_CHARS = /[^A-Za-z0-9_]/g;
const ALIAS_REGEX = /^[A-Za-z_][A-Za-z0-9_]*$/;

/**
 * Returns true when the alias is either empty (no alias) or matches the
 * Dataverse alias character rules.
 */
export function isValidAlias(alias: string): boolean {
	if (!alias) return true;
	return ALIAS_REGEX.test(alias);
}

/**
 * Strips characters not allowed in a Dataverse alias and fixes a leading
 * digit by prepending an underscore.  Returns an empty string when the
 * input was empty or consisted entirely of invalid characters.
 */
export function sanitizeAlias(raw: string): string {
	// Remove every character that is not [A-Za-z0-9_]
	let sanitized = raw.replace(ALIAS_INVALID_CHARS, "");

	// First character must not be a digit
	if (sanitized.length > 0 && /^\d/.test(sanitized)) {
		sanitized = `_${sanitized}`;
	}

	return sanitized;
}

/**
 * The names a new link-entity's alias can't have: other link-entities' aliases, the root entity's
 * name (entityname with it means the root entity, #401, so a self-join couldn't be filtered or sorted
 * by its columns, #451), and the names of link-entities without an alias, which that name refers to.
 * `exceptId` is the link-entity the alias is for.
 */
export function collectTakenAliases(fetch: FetchNode, exceptId?: NodeId): Set<string> {
	return new Set([
		fetch.entity.name,
		...collectAllLinkEntities(fetch)
			.filter((link) => link.id !== exceptId)
			.map((link) => link.alias || link.name)
			.filter(Boolean),
	]);
}

/**
 * Generate a unique alias for a link-entity or an attribute
 * Appends a short alphanumeric suffix if the base alias already exists, in any case: attribute
 * aliases that differ only by case clash (0x80041130)
 */
export function generateUniqueAlias(baseName: string, existingAliases: Set<string>): string {
	const taken = new Set([...existingAliases].map((alias) => alias.toLowerCase()));
	// If the base name isn't taken, use it
	if (!taken.has(baseName.toLowerCase())) {
		return baseName;
	}

	// Generate a unique suffix (e.g., contact_a1, contact_b2, etc.)
	const chars = "abcdefghijklmnopqrstuvwxyz";
	let suffix = 1;

	while (true) {
		// Generate suffixes like: _a1, _b1, ..., _z1, _a2, _b2, etc.
		const charIndex = (suffix - 1) % 26;
		const numPart = Math.floor((suffix - 1) / 26) + 1;
		const candidate = `${baseName}_${chars[charIndex]}${numPart}`;

		if (!taken.has(candidate.toLowerCase())) {
			return candidate;
		}

		suffix++;

		// Safety limit to prevent infinite loops
		if (suffix > 1000) {
			return `${baseName}_${Date.now()}`;
		}
	}
}
