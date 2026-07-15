import * as React from 'react';
import styles from './CertificatesCalendar.module.scss';
import { ICertificatesCalendarProps } from './ICertificatesCalendarProps';
import { Pivot, PivotItem } from '@fluentui/react/lib/Pivot';
import { PrimaryButton } from '@fluentui/react/lib/Button';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { CertificateService } from '../services/CertificateService';
import { ICertificate } from '../models/ICertificate';
import { TableView } from './views/TableView';
import { CalendarView } from './views/CalendarView';

type ViewKey = 'calendar' | 'table';

export const CertificatesCalendar: React.FC<ICertificatesCalendarProps> = (props) => {
  const service = React.useMemo(() => new CertificateService(props.context), [props.context]);
  const [items, setItems] = React.useState<ICertificate[]>([]);
  const [currentUserId, setCurrentUserId] = React.useState<number>(0);
  const [view, setView] = React.useState<ViewKey>('calendar');
  const [loading, setLoading] = React.useState<boolean>(true);
  const [error, setError] = React.useState<string | undefined>(undefined);

  const reload = React.useCallback(async () => {
    setLoading(true); setError(undefined);
    try {
      const [uid, list] = await Promise.all([service.getCurrentUserId(), service.getAll()]);
      setCurrentUserId(uid); setItems(list);
    } catch {
      setError('Could not load certificates. Please refresh and try again.');
    } finally {
      setLoading(false);
    }
  }, [service]);

  React.useEffect(() => { reload().catch(() => undefined); }, [reload]);

  // Full add/edit/delete wiring is added in Task 11.
  const openEdit = (item: ICertificate): void => { /* wired in Task 11 */ };
  const requestDelete = (item: ICertificate): void => { /* wired in Task 11 */ };

  return (
    <div className={styles.certificatesCalendar}>
      <div className={styles.header}>
        <h2 className={styles.title}>Licenses and Certifications Calendar</h2>
        <PrimaryButton iconProps={{ iconName: 'Add' }} text="Add certificate" disabled={loading} />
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
    </div>
  );
};

export default CertificatesCalendar;
