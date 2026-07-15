import * as React from 'react';
import { Calendar, dateFnsLocalizer, Event as RbcEvent } from 'react-big-calendar';
import { format, parse, startOfWeek, getDay } from 'date-fns';
import { enUS } from 'date-fns/locale';
import 'react-big-calendar/lib/css/react-big-calendar.css';
import { ICertificate } from '../../models/ICertificate';
import { getExpiryTier, TIER_COLORS } from '../../utils/expiry';

const localizer = dateFnsLocalizer({ format, parse, startOfWeek, getDay, locales: { 'en-US': enUS } });

export interface ICalendarViewProps {
  items: ICertificate[];
  currentUserId: number;
  onSelectEvent: (item: ICertificate) => void;
}

interface ICertEvent extends RbcEvent { resource: ICertificate; }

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
    <div style={{ height: 600 }}>
      <Calendar
        localizer={localizer}
        events={events}
        startAccessor="start"
        endAccessor="end"
        views={['month', 'week', 'day']}
        eventPropGetter={eventPropGetter}
        onSelectEvent={(e) => onSelectEvent((e as ICertEvent).resource)}
        popup
      />
    </div>
  );
};
