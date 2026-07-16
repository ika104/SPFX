import * as React from 'react';
import { Calendar, dateFnsLocalizer, Event as RbcEvent, EventProps, ToolbarProps, View } from 'react-big-calendar';
import { format, parse, startOfWeek, getDay } from 'date-fns';
import { enUS } from 'date-fns/locale';
import { IconButton, DefaultButton } from '@fluentui/react/lib/Button';
import 'react-big-calendar/lib/css/react-big-calendar.css';
import styles from './CalendarView.module.scss';
import { ICertificate } from '../../models/ICertificate';
import { daysUntil, getExpiryTier, TIER_COLORS } from '../../utils/expiry';

const localizer = dateFnsLocalizer({ format, parse, startOfWeek, getDay, locales: { 'en-US': enUS } });

export interface ICalendarViewProps {
  items: ICertificate[];
  currentUserId: number;
  onSelectEvent: (item: ICertificate) => void;
}

interface ICertEvent extends RbcEvent { resource: ICertificate; }

const VIEW_LABELS: { [k: string]: string } = { month: 'Month', week: 'Week', day: 'Day', agenda: 'Agenda', work_week: 'Work week' };

// Custom toolbar: month label flanked by ‹ › arrows, Today on the left, view switch on the right.
const CalendarToolbar: React.FC<ToolbarProps<ICertEvent, object>> = (tb) => {
  const views = Array.isArray(tb.views) ? tb.views : (Object.keys(tb.views) as View[]);
  return (
    <div className={styles.toolbar}>
      <DefaultButton text="Today" onClick={() => tb.onNavigate('TODAY')} />
      <div className={styles.toolbarCenter}>
        <IconButton iconProps={{ iconName: 'ChevronLeft' }} ariaLabel="Previous" title="Previous" onClick={() => tb.onNavigate('PREV')} />
        <span className={styles.toolbarLabel}>{tb.label}</span>
        <IconButton iconProps={{ iconName: 'ChevronRight' }} ariaLabel="Next" title="Next" onClick={() => tb.onNavigate('NEXT')} />
      </div>
      <div className={styles.toolbarRight}>
        {views.map(v => (
          <DefaultButton key={v} text={VIEW_LABELS[v] ?? v} primary={v === tb.view} onClick={() => tb.onView(v)} />
        ))}
      </div>
    </div>
  );
};

// Event tile: certificate name + a compact days-left chip.
const CertEvent: React.FC<EventProps<ICertEvent>> = ({ event }) => {
  const cert = event.resource;
  const d = cert.expiryDate ? daysUntil(cert.expiryDate) : undefined;
  const daysLabel = d === undefined ? '' : (d < 0 ? 'Expired' : `${d}d`);
  return (
    <div className={styles.eventInner}>
      <span className={styles.eventTitle}>{cert.certificateName}</span>
      {daysLabel && <span className={styles.eventDays}>{daysLabel}</span>}
    </div>
  );
};

export const CalendarView: React.FC<ICalendarViewProps> = ({ items, onSelectEvent }) => {
  const events: ICertEvent[] = React.useMemo(() =>
    items.filter(i => !!i.expiryDate).map(i => ({
      title: i.certificateName,
      start: i.expiryDate as Date,
      end: i.expiryDate as Date,
      allDay: true,
      resource: i
    })), [items]);

  const eventPropGetter = (event: ICertEvent): { style: React.CSSProperties } => {
    const tier = getExpiryTier(event.resource.expiryDate);
    const bg = tier === 'none' ? '#8a8886' : TIER_COLORS[tier];
    return { style: { backgroundColor: bg, borderColor: bg, color: '#fff' } };
  };

  return (
    <div className={styles.calendarWrap}>
      <Calendar
        localizer={localizer}
        events={events}
        startAccessor="start"
        endAccessor="end"
        views={['month', 'week', 'day', 'agenda']}
        popup
        eventPropGetter={eventPropGetter}
        components={{ event: CertEvent, toolbar: CalendarToolbar }}
        onSelectEvent={(e) => onSelectEvent((e as ICertEvent).resource)}
      />
    </div>
  );
};
