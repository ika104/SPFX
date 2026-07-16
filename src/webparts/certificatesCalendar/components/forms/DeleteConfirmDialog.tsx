import * as React from 'react';
import { Dialog, DialogType, DialogFooter } from '@fluentui/react/lib/Dialog';
import { PrimaryButton, DefaultButton } from '@fluentui/react/lib/Button';
import { ICertificate } from '../../models/ICertificate';

export interface IDeleteConfirmDialogProps {
  hidden: boolean; item?: ICertificate; deleting: boolean;
  onConfirm: () => void; onCancel: () => void;
}
export const DeleteConfirmDialog: React.FC<IDeleteConfirmDialogProps> = (p) => (
  <Dialog hidden={p.hidden} onDismiss={p.onCancel}
    dialogContentProps={{ type: DialogType.normal, title: 'Delete certificate',
      subText: p.item ? `Are you sure you want to delete '${p.item.certificateName}'?` : '' }}>
    <DialogFooter>
      <PrimaryButton text={p.deleting ? 'Deleting…' : 'Delete'} onClick={p.onConfirm} disabled={p.deleting} />
      <DefaultButton text="Cancel" onClick={p.onCancel} disabled={p.deleting} />
    </DialogFooter>
  </Dialog>
);
