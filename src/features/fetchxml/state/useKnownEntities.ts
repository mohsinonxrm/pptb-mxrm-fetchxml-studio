/**
 * Renders again when entity names arrive or change (#449): for components that read
 * metadataCache.knownEntity while rendering. Without it, a row drawn before the entity list loaded
 * kept the logical name until something else made it render.
 */
import { useSyncExternalStore } from "react";
import { metadataCache } from "./cache";

export function useKnownEntities(): void {
	useSyncExternalStore(metadataCache.subscribeNames, metadataCache.getNamesVersion);
}
