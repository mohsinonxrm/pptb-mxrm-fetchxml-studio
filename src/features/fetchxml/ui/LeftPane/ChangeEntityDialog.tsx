/**
 * "Change entity to Contact?" (#280): asked before a query with content starts over for another
 * entity (owner decisions 1 and 2 on #280). Change entity is Undo-able, so it's the primary action;
 * a toast with Undo follows.
 */
import {
	Button,
	Dialog,
	DialogActions,
	DialogBody,
	DialogContent,
	DialogSurface,
	DialogTitle,
} from "@fluentui/react-components";
import { entityDisplayName, useEntityScope } from "../../state/entityScopeContext";

export interface ChangeEntityDialogProps {
	/** The entity to change to (logical name); null when the dialog is closed */
	target: string | null;
	onConfirm: (displayName: string) => void;
	onCancel: () => void;
}

export function ChangeEntityDialog({ target, onConfirm, onCancel }: ChangeEntityDialogProps) {
	const { entities } = useEntityScope();
	const name = target
		? entityDisplayName(
				entities.find((e) => e.LogicalName === target),
				target,
			)
		: "";
	return (
		<Dialog
			modalType="alert"
			open={target !== null}
			onOpenChange={(_, data) => {
				if (!data.open) onCancel();
			}}
		>
			<DialogSurface>
				<DialogBody>
					<DialogTitle>Change entity to {name}?</DialogTitle>
					<DialogContent>
						The query starts over for {name}: its attributes, filters, sorts and
						link-entities are removed. You can undo this.
					</DialogContent>
					<DialogActions>
						<Button appearance="primary" onClick={() => onConfirm(name)}>
							Change entity
						</Button>
						<Button appearance="secondary" onClick={onCancel}>
							Cancel
						</Button>
					</DialogActions>
				</DialogBody>
			</DialogSurface>
		</Dialog>
	);
}
