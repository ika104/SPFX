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

  const openAdd = (): void => { setEditing(undefined); setPanelMode('add'); setSaveError(undefined); setPanelOpen(true); };
  const openEdit = (item: ICertificate): void => { setEditing(item); setPanelMode('edit'); setSaveError(undefined); setPanelOpen(true); };
  const requestDelete = (item: ICertificate): void => { setDeleteTarget(item); setDeleteHidden(false); };

  const handleSave = async (input: ICertificateInput): Promise<void> => {
    setSaving(true); setSaveError(undefined);
    try {
      if (panelMode === 'add') { await service.create(input); }
      else if (editing) { await service.update(editing.id, input); }
      setPanelOpen(false); await reload();
    } catch {
      setSaveError('Could not save. Please try again.');
    } finally {
      setSaving(false);
    }
  };

  const confirmDelete = async (): Promise<void> => {
    if (!deleteTarget) { return; }
    setDeleting(true);
    try {
      await service.delete(deleteTarget.id); setDeleteHidden(true); await reload();
    } catch {
      setError('Could not delete. Please try again.');
    } finally {
      setDeleting(false);
    }
  };

  return (
    <div className={styles.certificatesCalendar}>
      <div className={styles.header}>
        <h2 className={styles.title}>Licenses and Certifications Calendar</h2>
        <PrimaryButton iconProps={{ iconName: 'Add' }} text="Add certificate" disabled={loading} onClick={openAdd} />
      </div>
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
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
                ? <TableView items={items} currentUserId={currentUserId} onEdit={openEdit} onDelete={requestDelete} />
                : <CalendarView items={items} currentUserId={currentUserId} onSelectEvent={openEdit} />}
            </div>}

      <CertificateFormPanel
        isOpen={panelOpen} mode={panelMode} initial={editing}
        departments={departments} sections={sections} context={props.context}
        saving={saving} saveError={saveError}
        onSave={(input) => { handleSave(input).catch(() => undefined); }}
        onDismiss={() => setPanelOpen(false)} />

      <DeleteConfirmDialog
        hidden={deleteHidden} item={deleteTarget} deleting={deleting}
        onConfirm={() => { confirmDelete().catch(() => undefined); }}
        onCancel={() => setDeleteHidden(true)} />
    </div>
  );
};

export default CertificatesCalendar;
