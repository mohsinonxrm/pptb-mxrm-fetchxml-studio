/**
 * Moving query tree nodes (#213): dragging a row's gripper, picking a row up with Space, and
 * Alt+Up / Alt+Down. Where a node can go is model/treeMove.ts; the query changes only on the drop, so
 * nothing that loads meanwhile can get in the way. A change to the query cancels the move.
 *
 * Keys are taken before anything else on the page while a move is under way: Escape cancels it and
 * leaves the pane or dialog around the tree open.
 */
import {
	useCallback,
	useEffect,
	useLayoutEffect,
	useRef,
	useState,
	type ReactNode,
	type RefObject,
} from "react";
import { matches } from "../../../../app/shortcuts/registry";
import { useAnnouncer } from "../../../../shared/feedback/useAnnouncer";
import type { FetchNode, NodeId } from "../../model/nodes";
import {
	describePlace,
	dropPlace,
	isSamePlace,
	movedText,
	movingNoun,
	opensFor,
	siblingMove,
	siblingsAt,
	validPlaces,
	type MoveContext,
	type Place,
	type Refusal,
} from "../../model/treeMove";
import { TreeMoveOverlay, type MoveView, type TreeMoveOverlayHandle } from "./TreeMoveOverlay";

/** Pressing the gripper is a click until the pointer has gone this far */
const DRAG_THRESHOLD = 5;
/** Waiting this long over a closed filter opens it */
export const OPEN_AFTER_MS = 600;
/** Within this of the tree's top or bottom edge, it scrolls */
const SCROLL_EDGE = 28;
const SCROLL_STEP = 8;
/** At most this far from a row is still on it */
const ROW_GAP = 4;

const LAYOUT = ".fui-TreeItemLayout";

interface Move {
	id: NodeId;
	/** Its row as it read when it started: a change to the query can take the node away */
	label: string;
	mode: "pointer" | "keyboard";
	/** The query it started in */
	fetch: FetchNode;
	place?: Place;
	/** The keyboard's places, and where it is among them */
	places?: Place[];
	at?: number;
	pointer?: { x: number; y: number };
	stop: () => void;
}

export interface TreeMoveOptions {
	ctx: MoveContext;
	/** The rows that can move (movableNodes) */
	movable: ReadonlySet<NodeId>;
	treeRef: RefObject<HTMLDivElement>;
	openItems: ReadonlySet<NodeId>;
	openBranch: (id: NodeId) => void;
	/** The row's icon, beside the pointer */
	iconOf: (id: NodeId) => ReactNode;
	/** A drop: one undo step, with a toast that says `title` */
	onMove: (id: NodeId, place: Place, title: string) => void;
	/** Alt+Up / Alt+Down: steps close together are one undo step, without a toast */
	onStep: (id: NodeId, place: Place) => void;
}

export interface TreeMove {
	/** The row that's being moved, and how */
	moving: { id: NodeId; mode: "pointer" | "keyboard" } | null;
	/** Pressing a row's gripper */
	startDrag: (id: NodeId, event: React.PointerEvent<HTMLElement>) => void;
	/** The click that ends a drag isn't one on the gripper */
	wasDragged: () => boolean;
	/** The focused row's keys; true when the key was one of these */
	onKeyDown: (id: NodeId, event: React.KeyboardEvent<HTMLElement>) => boolean;
	/** Alt+Up / Alt+Down with focus on the row's gripper, whose menu lists them */
	onGripperKeyDown: (id: NodeId, event: React.KeyboardEvent<HTMLElement>) => void;
	overlay: ReactNode;
}

export function useTreeMove(options: TreeMoveOptions): TreeMove {
	const latest = useRef(options);
	useLayoutEffect(() => {
		latest.current = options;
	});
	const announce = useAnnouncer();
	const say = (message: string) => announce(message, { batchId: "tree-move" });

	const [moving, setMoving] = useState<TreeMove["moving"]>(null);
	const move = useRef<Move | null>(null);
	const overlay = useRef<TreeMoveOverlayHandle>(null);
	const dragged = useRef(false);
	/** Stops listening for a press that isn't a drag yet */
	const released = useRef(() => {});

	const rowOf = (id: NodeId) =>
		latest.current.treeRef.current?.querySelector<HTMLElement>(
			`[role="treeitem"][data-fui-tree-item-value="${CSS.escape(id)}"]`,
		) ?? null;
	const layoutOf = (id: NodeId) =>
		rowOf(id)?.querySelector<HTMLElement>(`:scope > ${LAYOUT}`) ?? null;

	/** Where the line or the filter's outline goes, in the tree's scrolled content */
	const markOf = (id: NodeId, place: Place): Pick<MoveView, "line" | "into"> => {
		const tree = latest.current.treeRef.current;
		if (!tree) return {};
		const origin = tree.getBoundingClientRect();
		const x = (clientX: number) => clientX - origin.left - tree.clientLeft + tree.scrollLeft;
		const y = (clientY: number) => clientY - origin.top - tree.clientTop + tree.scrollTop;
		const siblings = siblingsAt(latest.current.ctx.fetch, id, place);
		const parent = layoutOf(place.parentId);
		if ((place.into || !siblings.length) && parent) {
			const r = parent.getBoundingClientRect();
			return { into: { top: y(r.top), left: x(r.left), width: r.width, height: r.height } };
		}
		const next = siblings[place.index];
		const beside = next ?? siblings[siblings.length - 1];
		const row = beside && rowOf(beside)?.getBoundingClientRect();
		if (!row) return {};
		const icon = layoutOf(beside)
			?.querySelector(":scope > .fui-TreeItemLayout__iconBefore")
			?.getBoundingClientRect();
		return {
			// A row is measured with everything shown inside it: below the last one is below all of that
			line: {
				top: y(next ? row.top : row.bottom) - 1,
				left: x(icon?.left ?? row.left + 24) + 6,
			},
		};
	};

	const show = (current: Move, to: Place | Refusal | undefined) => {
		const { ctx, iconOf } = latest.current;
		const refused = to && "reason" in to ? to.reason : undefined;
		const place = to && !("reason" in to) ? to : undefined;
		current.place = place;
		const still = !!place && isSamePlace(ctx.fetch, current.id, place);
		overlay.current?.show({
			mode: current.mode,
			noun: movingNoun(ctx.fetch, current.id),
			label: ctx.names.row(current.id),
			icon: iconOf(current.id),
			where: place && describePlace(ctx, current.id, place),
			reason: refused,
			pointer: current.pointer,
			...(place && !still && markOf(current.id, place)),
		});
	};

	const end = () => {
		const current = move.current;
		move.current = null;
		current?.stop();
		overlay.current?.show(null);
		setMoving(null);
		return current;
	};
	const cancel = () => {
		const current = end();
		if (!current) return;
		say(`Move cancelled. "${current.label}" is where it was.`);
		keepFocus(current);
	};
	/** The gripper that had focus goes with the pointer: its row takes it, so it isn't lost */
	const keepFocus = ({ id, mode }: Move) => {
		if (mode !== "pointer") return;
		requestAnimationFrame(() => {
			const { activeElement } = document;
			if (!activeElement || activeElement === document.body) rowOf(id)?.focus();
		});
	};
	const drop = () => {
		const current = end();
		if (!current) return;
		if (!current.place) {
			keepFocus(current);
			return;
		}
		const { ctx, onMove } = latest.current;
		if (isSamePlace(ctx.fetch, current.id, current.place)) {
			if (current.mode === "keyboard") say("Dropped where it was.");
			keepFocus(current);
			return;
		}
		onMove(current.id, current.place, movedText(ctx, current.id, current.place));
	};
	const latestCancel = useRef(cancel);
	latestCancel.current = cancel;
	// Another change to the query: what was planned may not hold any more
	const { fetch } = options.ctx;
	useEffect(() => {
		if (move.current && move.current.fetch !== fetch) latestCancel.current();
	}, [fetch]);
	useEffect(
		() => () => {
			move.current?.stop();
			released.current();
		},
		[],
	);

	// ---- dragging

	/** The row under the pointer, by where rows are: the drag's own layer is over them */
	const hit = (current: Move): Place | Refusal | undefined => {
		const { ctx, treeRef, openItems } = latest.current;
		const tree = treeRef.current;
		if (!tree || !current.pointer) return undefined;
		const { x, y } = current.pointer;
		const area = tree.getBoundingClientRect();
		if (x < area.left || x > area.right || y < area.top || y > area.bottom) return undefined;
		// The nearest row: there's a gap between rows, which is where the line is drawn
		let nearest: { id: NodeId; at: number; away: number } | undefined;
		for (const layout of tree.querySelectorAll<HTMLElement>(LAYOUT)) {
			const r = layout.getBoundingClientRect();
			const id = layout.parentElement?.getAttribute("data-fui-tree-item-value");
			const away = Math.max(r.top - y, y - r.bottom, 0);
			if (!id || away > ROW_GAP || (nearest && nearest.away <= away)) continue;
			nearest = { id, at: Math.min(1, Math.max(0, (y - r.top) / r.height)), away };
			if (!away) break;
		}
		return (
			nearest &&
			dropPlace(ctx, current.id, {
				targetId: nearest.id,
				at: nearest.at,
				inUpperHalf: (other) => {
					const whole = rowOf(other)?.getBoundingClientRect();
					return !!whole && y < (whole.top + whole.bottom) / 2;
				},
				isOpen: (other) => openItems.has(other),
			})
		);
	};
	/** The closed branch under the pointer, if it is on one */
	const closedBranchAt = ({ x, y }: { x: number; y: number }): NodeId | null => {
		const tree = latest.current.treeRef.current;
		const area = tree?.getBoundingClientRect();
		if (!area || x < area.left || x > area.right) return null;
		for (const row of tree?.querySelectorAll<HTMLElement>(
			'[role="treeitem"][aria-expanded="false"]',
		) ?? []) {
			const r = row.getBoundingClientRect();
			if (y >= r.top && y < r.bottom) return row.getAttribute("data-fui-tree-item-value");
		}
		return null;
	};

	const startDrag = (id: NodeId, event: React.PointerEvent<HTMLElement>) => {
		dragged.current = false;
		if (event.button !== 0 || !event.isPrimary) return;
		// One that's picked up is let go
		if (move.current) cancel();
		released.current();
		const start = { x: event.clientX, y: event.clientY };
		const { pointerId } = event;
		let current: Move | null = null;
		let frame = 0;
		let openTimer: ReturnType<typeof setTimeout> | undefined;
		let waitingOn: NodeId | null = null;

		const update = () => {
			if (!current?.pointer || move.current !== current) return;
			show(current, hit(current));
			const branch = closedBranchAt(current.pointer);
			const over = branch && opensFor(latest.current.ctx.fetch, id, branch) ? branch : null;
			if (over === waitingOn) return;
			waitingOn = over;
			clearTimeout(openTimer);
			if (over)
				openTimer = setTimeout(() => {
					if (move.current !== current) return;
					latest.current.openBranch(over);
				}, OPEN_AFTER_MS);
		};
		/**
		 * Scrolls near the edges, for as long as the pointer stays there. With reduced motion too: it's
		 * how a drag gets further than what shows, and remote desktops often have animations off.
		 */
		const scroll = () => {
			frame = requestAnimationFrame(scroll);
			const tree = latest.current.treeRef.current;
			if (!tree || !current?.pointer) return;
			const { x, y } = current.pointer;
			const area = tree.getBoundingClientRect();
			if (x < area.left || x > area.right) return;
			const before = tree.scrollTop;
			if (y < area.top + SCROLL_EDGE && y > area.top - SCROLL_EDGE)
				tree.scrollTop -= SCROLL_STEP;
			else if (y > area.bottom - SCROLL_EDGE && y < area.bottom + SCROLL_EDGE)
				tree.scrollTop += SCROLL_STEP;
			if (tree.scrollTop !== before) update();
		};
		const onMove = (e: PointerEvent) => {
			if (e.pointerId !== pointerId) return;
			// Let go where the page didn't hear it: the next click isn't the drop
			if (e.buttons === 0) {
				dragged.current = false;
				onCancel();
				return;
			}
			if (!current) {
				if (Math.hypot(e.clientX - start.x, e.clientY - start.y) < DRAG_THRESHOLD) return;
				dragged.current = true;
				// Only the click that comes with letting go isn't one: the next opens the menu, and so
				// do Enter and Space
				window.addEventListener(
					"pointerup",
					() => setTimeout(() => (dragged.current = false), 0),
					{ once: true },
				);
				current = {
					id,
					label: latest.current.ctx.names.row(id),
					mode: "pointer",
					fetch: latest.current.ctx.fetch,
					stop: stopListening,
				};
				move.current = current;
				setMoving({ id, mode: "pointer" });
				say(`Moving "${latest.current.ctx.names.row(id)}".`);
				frame = requestAnimationFrame(scroll);
			}
			if (move.current !== current) return;
			current.pointer = { x: e.clientX, y: e.clientY };
			update();
		};
		const onUp = (e: PointerEvent) => {
			if (e.pointerId !== pointerId) return;
			if (current && move.current === current) drop();
			else stopListening();
		};
		const onCancel = () => (current ? cancel() : stopListening());
		const onPointerCancel = (e: PointerEvent) => {
			if (e.pointerId === pointerId) onCancel();
		};
		const onKey = (e: KeyboardEvent) => {
			if (e.key !== "Escape" || !current) return;
			e.preventDefault();
			e.stopPropagation();
			cancel();
		};
		const onScroll = () => update();
		const tree = latest.current.treeRef.current;
		function stopListening() {
			window.removeEventListener("pointermove", onMove);
			window.removeEventListener("pointerup", onUp);
			window.removeEventListener("pointercancel", onPointerCancel);
			window.removeEventListener("keydown", onKey, true);
			window.removeEventListener("blur", onCancel);
			tree?.removeEventListener("scroll", onScroll);
			cancelAnimationFrame(frame);
			clearTimeout(openTimer);
		}
		window.addEventListener("pointermove", onMove);
		window.addEventListener("pointerup", onUp);
		window.addEventListener("pointercancel", onPointerCancel);
		window.addEventListener("keydown", onKey, true);
		window.addEventListener("blur", onCancel);
		tree?.addEventListener("scroll", onScroll);
		released.current = stopListening;
	};

	// A branch opened under the pointer, or the rows moved: what's under it is different now
	const { openItems } = options;
	const refresh = useRef(() => {});
	refresh.current = () => {
		const current = move.current;
		if (!current) return;
		show(current, current.mode === "pointer" ? hit(current) : current.place);
	};
	useEffect(() => refresh.current(), [openItems]);

	// ---- the keyboard

	/** "Before Annual Revenue, in Any of these (or). 2 of 5." */
	const sayPlace = (current: Move, atEnd: boolean) =>
		say(
			`${describePlace(latest.current.ctx, current.id, current.place!)}. ` +
				`${current.at! + 1} of ${current.places!.length}.${atEnd ? " No more places this way." : ""}`,
		);
	const step = (current: Move, by: 1 | -1) => {
		const next = Math.min(current.places!.length - 1, Math.max(0, current.at! + by));
		const atEnd = next === current.at;
		current.at = next;
		show(current, current.places![next]);
		keepMarkInView();
		sayPlace(current, atEnd);
	};
	/** Scrolls the tree so the place shows, clear of the bar at its end */
	const keepMarkInView = () =>
		requestAnimationFrame(() => {
			const tree = latest.current.treeRef.current;
			const mark = tree?.querySelector("[data-move-line], [data-move-into]");
			const bar = tree?.querySelector("[data-move-bar]");
			if (!tree || !mark) return;
			const m = mark.getBoundingClientRect();
			const area = tree.getBoundingClientRect();
			const bottom = area.bottom - (bar?.getBoundingClientRect().height ?? 0) - 16;
			if (m.top < area.top + 16) tree.scrollTop -= area.top + 16 - m.top;
			else if (m.bottom > bottom) tree.scrollTop += m.bottom - bottom;
		});

	const pickUp = (id: NodeId, row: HTMLElement) => {
		const { ctx, openItems } = latest.current;
		const name = ctx.names.row(id);
		const { places, current: at } = validPlaces(ctx, id, (other) => openItems.has(other));
		if (places.length < 2) {
			say(`There's nowhere to move "${name}".`);
			return;
		}
		const onKey = (e: KeyboardEvent) => {
			if (["Shift", "Control", "Alt", "Meta"].includes(e.key)) return;
			// Tab and the app's own keys do what they do, and the move is off
			if (e.key === "Tab" || e.ctrlKey || e.metaKey || e.altKey || /^F\d/.test(e.key)) {
				cancel();
				return;
			}
			e.preventDefault();
			e.stopPropagation();
			if (e.key === "ArrowUp") step(current, -1);
			else if (e.key === "ArrowDown") step(current, 1);
			else if (e.key === "Escape") cancel();
			else if ((e.key === "Enter" || e.key === " ") && !e.repeat) drop();
		};
		const onLeave = () => cancel();
		const current: Move = {
			id,
			label: name,
			mode: "keyboard",
			fetch: ctx.fetch,
			places,
			at,
			stop: () => {
				window.removeEventListener("keydown", onKey, true);
				row.removeEventListener("blur", onLeave);
			},
		};
		window.addEventListener("keydown", onKey, true);
		row.addEventListener("blur", onLeave);
		move.current = current;
		setMoving({ id, mode: "keyboard" });
		show(current, places[at]);
		say(
			`Picked up ${movingNoun(ctx.fetch, id)} "${name}". ` +
				"Use the arrow keys to move, Enter to drop, Escape to cancel.",
		);
	};

	const onKeyDown: TreeMove["onKeyDown"] = (id, event) => {
		const up = matches(event, "moveUp");
		const down = !up && matches(event, "moveDown");
		const space = !up && !down && matches(event, "pickUp");
		if (!up && !down && !space) return false;
		event.preventDefault();
		const { ctx, movable, onStep } = latest.current;
		if (!movable.has(id)) {
			if (!event.repeat) say("This row can't be moved.");
			return true;
		}
		if (space) {
			if (!event.repeat) pickUp(id, event.currentTarget);
			return true;
		}
		const to = siblingMove(ctx, id, up ? "up" : "down");
		if ("reason" in to) {
			if (!event.repeat) say(`${to.reason}.`);
			return true;
		}
		const siblings = siblingsAt(ctx.fetch, id, to);
		const at = siblings.indexOf(id) + (up ? 0 : 2);
		onStep(id, to);
		say(`Moved "${ctx.names.row(id)}" ${up ? "up" : "down"}. ${at} of ${siblings.length}.`);
		return true;
	};

	const onGripperKeyDown: TreeMove["onGripperKeyDown"] = (id, event) => {
		const on = event.target as HTMLElement;
		if (
			!on.matches?.("[data-gripper]") ||
			on.closest('[role="treeitem"]') !== event.currentTarget
		)
			return;
		if (!matches(event, "moveUp") && !matches(event, "moveDown")) return;
		// Before the menu button and the tree take the arrows
		event.stopPropagation();
		onKeyDown(id, event);
	};

	const onWheel = useCallback((deltaY: number) => {
		const tree = latest.current.treeRef.current;
		if (tree) tree.scrollTop += deltaY;
	}, []);

	return {
		moving,
		startDrag,
		wasDragged: () => dragged.current,
		onKeyDown,
		onGripperKeyDown,
		overlay: <TreeMoveOverlay handle={overlay} onWheel={onWheel} />,
	};
}
