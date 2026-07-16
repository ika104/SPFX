import * as React from 'react';
import styles from './CertificatesCalendar.module.scss';
import { ICertificatesCalendarProps } from './ICertificatesCalendarProps';
import { Pivot, PivotItem } from '@fluentui/react/lib/Pivot';
import { PrimaryButton } from '@fluentui/react/lib/Button';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { CertificateService } from '../services/CertificateService';
import { ICertificate, ICertificateInput, IDepartmentOption, ISectionOption } from '../models/ICertificate';
import { TableView } from './views/TableView';
import { CalendarView } from './views/CalendarView';
import { CertificateFormPanel } from './forms/CertificateFormPanel';
import { DeleteConfirmDialog } from './forms/DeleteConfirmDialog';
import { canModify } from '../utils/permissions';

type ViewKey = 'calendar' | 'table';

export const CertificatesCalendar: React.FC<ICertificatesCalendarProps> = (props) => {
  const service = React.useMemo(() => new CertificateService(props.context), [props.context]);
  const [items, setItems] = React.useState<ICertificate[]>([]);
  const [currentUserId, setCurrentUserId] = React.useState<number>(0);
  const [departments, setDepartments] = React.useState<IDepartmentOption[]>([]);
  const [sections, setSections] = React.useState<ISectionOption[]>([]);
  const [view, setView] = React.useState<ViewKey>('calendar');
  const [loading, setLoading] = React.useState<boolean>(true);
  const [error, setError] = React.useState<string | undefined>(undefined);

  const [panelOpen, setPanelOpen] = React.useState<boolean>(false);
  const [panelMode, setPanelMode] = React.useState<'add' | 'edit'>('add');
  const [editing, setEditing] = React.useState<ICertificate | undefined>(undefined);
  const [saving, setSaving] = React.useState<boolean>(false);
  const [saveError, setSaveError] = React.useState<string | undefined>(undefined);
  const [editingAttachments, setEditingAttachments] = React.useState<string[]>([]);
  const [canEditCurrent, setCanEditCurrent] = React.useState<boolean>(true);

  const [deleteHidden, setDeleteHidden] = React.useState<boolean>(true);
  const [deleteTarget, setDeleteTarget] = React.useState<ICertificate | undefined>(undefined);
  const [deleting, setDeleting] = React.useState<boolean>(false);

  const reload = React.useCallback(async () => {
    setLoading(true); setError(undefined);
    try {
      const [uid, list, depts, secs] = await Promise.all([
        service.getCurrentUserId(), service.getAll(), service.getDepartments(), service.getSections()
      ]);
      setCurrentUserId(uid); setItems(list); setDepartments(depts); setSections(secs);
    } catch {
      setError('Could not load certificates. Please refresh and try again.');
    } finally {
      setLoading(false);
    }
  }, [service]);

  React.useEffect(() => { reload().catch(() => undefined); }, [reload]);

  const openAdd = (): void => {
    setEditing(undefined); setPanelMode('add'); setSaveError(undefined);
    setEditingAttachments([]); setCanEditCurrent(true); setPanelOpen(true);
  };
  // Clicking a row/event opens the record; editable only for its owner or creator.
  const openItem = (item: ICertificate): void => {
    setEditing(item); setPanelMode('edit'); setSaveError(undefined);
    setEditingAttachments([]); setCanEditCurrent(canModify(item, currentUserId)); setPanelOpen(true);
    service.getAttachments(item.id).then(setEditingAttachments).catch(() => undefined);
  };
  const requestDeleteCurrent = (): void => {
    if (editing) { setDeleteTarget(editing); setDeleteHidden(false); }
  };

  const uploadNewFiles = async (itemId: number, files: File[]): Promise<void> => {
    for (const f of files) {
      const buffer = await f.arrayBuffer();
      await service.addAttachment(itemId, f.name, buffer);
    }
  };

  const handleSave = async (input: ICertificateInput, newFiles: File[]): Promise<void> => {
    setSaving(true); setSaveError(undefined);
    try {
      let itemId: number | undefined;
      if (panelMode === 'add') { itemId = await service.create(input); }
      else if (editing) { itemId = editing.id; await service.update(editing.id, input); }
      if (itemId && newFiles.length > 0) { await uploadNewFiles(itemId, newFiles); }
      setPanelOpen(false); await reload();
    } catch {
      setSaveError('Could not save. Please check your entries and try again.');
    } finally {
      setSaving(false);
    }
  };

  const handleDeleteExisting = async (fileName: string): Promise<void> => {
    if (!editing) { return; }
    try {
      await service.deleteAttachment(editing.id, fileName);
      setEditingAttachments(prev => prev.filter(n => n !== fileName));
    } catch {
      setSaveError('Could not remove the attachment. Please try again.');
    }
  };

  const confirmDelete = async (): Promise<void> => {
    if (!deleteTarget) { return; }
    setDeleting(true);
    try {
      await service.delete(deleteTarget.id); setDeleteHidden(true); setPanelOpen(false); await reload();
    } catch {
      setError('Could not delete. Please try again.');
    } finally {
      setDeleting(false);
    }
  };

  return (
    <div className={styles.certificatesCalendar}>
      <div className={styles.header}>
        <div className={styles.titleBlock}>
          <span className={styles.accentBar} />
          <div>
            <h2 className={styles.title}>Licenses and Certifications Calendar</h2>
            <p className={styles.subtitle}>Track certificates and licenses and their expiry dates.</p>
          </div>
        </div>
        <PrimaryButton iconProps={{ iconName: 'Add' }} text="Add certificate" disabled={loading} onClick={openAdd} />
      </div>
      {error && <MessageBar messageBarType={MessageBarType.error} styles={{ root: { marginBottom: 12 } }}>{error}</MessageBar>}
      <div className={styles.card}>
        <Pivot selectedKey={view} onLinkClick={(i) => setView((i?.props.itemKey as ViewKey) ?? 'calendar')}>
          <PivotItem headerText="Calendar" itemKey="calendar" />
          <PivotItem headerText="Table" itemKey="table" />
        </Pivot>
        {loading
          ? <Spinner size={SpinnerSize.large} label="Loading certificates…" />
          : items.length === 0
            ? <MessageBar>No certificates yet. Use “Add certificate” to create one.</MessageBar>
            : <div className={styles.viewHost}>
                {view === 'table'
                  ? <TableView items={items} onOpen={openItem} />
                  : <CalendarView items={items} currentUserId={currentUserId} onSelectEvent={openItem} />}
              </div>}
      </div>

      <CertificateFormPanel
        isOpen={panelOpen} mode={panelMode} initial={editing}
        departments={departments} sections={sections} context={props.context}
        existingAttachments={editingAttachments}
        onDeleteExisting={(name) => { handleDeleteExisting(name).catch(() => undefined); }}
        canEdit={canEditCurrent} onRequestDelete={requestDeleteCurrent}
        saving={saving} saveError={saveError}
        onSave={(input, files) => { handleSave(input, files).catch(() => undefined); }}
        onDismiss={() => setPanelOpen(false)} />

      <DeleteConfirmDialog
        hidden={deleteHidden} item={deleteTarget} deleting={deleting}
        onConfirm={() => { confirmDelete().catch(() => undefined); }}
        onCancel={() => setDeleteHidden(true)} />
    </div>
  );
};

export default CertificatesCalendar;
