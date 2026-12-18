/**
 * Where a picker's or dropdown's list opens (#453): below its field, or above it when there's no room
 * below, as wide as the field allows and as tall as fits. Never beside the field, where it covered
 * other content: Fluent's own fallbacks move a list there when the scrolling Properties panel or a
 * popover around the field is short. Measured against the window, as #280's entity picker is.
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
