/**
 * The root entity row's "Change entity…" (#280): opens the entity picker in a popover beside the row.
 * The popover is portalled, but React events still bubble through the Tree: keys and clicks stop at
 * the surface so the Tree's arrow keys, Enter and row selection don't act on them.
 */
import {
	Button,
	Popover,
	PopoverSurface,
	PopoverTrigger,
	Tooltip,
	makeStyles,
} from "@fluentui/react-components";
import { ArrowSwap20Regular } from "@fluentui/react-icons";
import { useEntityScope } from "../../state/entityScopeContext";
import { EntityPicker } from "./EntityPicker";

const useStyles = makeStyles({
	surface: {
		width: "320px",
		maxWidth: "calc(100vw - 32px)",
	},
});

export function ChangeEntityButton({
	entityName,
	open,
	onOpenChange,
}: {
	entityName: string;
	/** Held by the tree, which keeps the row's commands shown while it's open (#280 review) */
	open: boolean;
	onOpenChange: (open: boolean) => void;
}) {
	const styles = useStyles();
	const { changeEntity } = useEntityScope();
	const setOpen = onOpenChange;
	return (
		<Popover
			open={open}
			onOpenChange={(_, data) => setOpen(data.open)}
			positioning="below-end"
			trapFocus
		>
			<PopoverTrigger disableButtonEnhancement>
				<Tooltip content="Change entity…" relationship="label">
					<Button
						appearance="subtle"
						size="small"
						icon={<ArrowSwap20Regular />}
						// Named like the row's Add and Delete (review)
						aria-label="Change entity…"
						aria-haspopup="dialog"
						onClick={(e) => e.stopPropagation()}
					/>
				</Tooltip>
			</PopoverTrigger>
			<PopoverSurface
				className={styles.surface}
				onKeyDown={(e) => e.stopPropagation()}
				onClick={(e) => e.stopPropagation()}
				// Through the portal it would open the row's menu over the picker (#282)
				onContextMenu={(e) => e.stopPropagation()}
			>
				<EntityPicker
					value={entityName}
					ariaLabel="Entity"
					// Focused, not opened: a list opened as the popover mounts is placed before the
					// popover is, and lands over the app bar (PPTB check)
					autoFocus
					onPick={(logicalName) => {
						setOpen(false);
						changeEntity(logicalName);
					}}
				/>
			</PopoverSurface>
		</Popover>
	);
}
