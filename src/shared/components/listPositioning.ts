/**
 * Where a picker's or dropdown's list opens (#453): below its field, or above it when there's no room
 * below, as wide as the field allows and as tall as fits. Never beside the field, where it covered
 * other content: Fluent's own fallbacks put a long list there when it fits neither above nor below.
 * Then it opens on the side with more room, as tall as that room. Measured against the window.
 */
import type { PositioningProps } from "@fluentui/react-components";

export const LIST_POSITIONING: PositioningProps = {
	position: "below",
	align: "start",
	fallbackPositions: ["above-start"],
	autoSize: "height",
	overflowBoundary: "window",
	flipBoundary: "window",
};
