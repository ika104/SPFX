import * as React from 'react';
import { DetailsList, IColumn, SelectionMode } from '@fluentui/react/lib/DetailsList';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { IconButton } from '@fluentui/react/lib/Button';
import { ICertificate } from '../../models/ICertificate';
import { canModify } from '../../utils/permissions';
import { daysUntil, getExpiryTier, TIER_COLORS } from '../../utils/expiry';

export interface ITableViewProps {
  items: ICertificate[];
  currentUserId: number;
  onEdit: (item: ICertificate) => void;
  onDelete: (item: ICertificate) => void;
}

function DaysLeftBadge({ expiry }: { expiry: Date | undefined }): JSX.Element {
  const tier = getExpiryTier(expiry);
  if (tier === 'none') { return <span>—</span>; }
  const label = tier === 'expired' ? 'Expired' : `${daysUntil(expiry as Date)} days`;
  return <span style={{ color: '#fff', background: TIER_COLORS[tier], padding: '2px 8px', borderRadius: 10, fontSize: 12 }}>{label}</span>;
}

export const TableView: React.FC<ITableViewProps> = ({ items, currentUserId, onEdit, onDelete }) => {
  const [query, setQuery] = React.useState('');
  const filtered = React.useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) { return items; }
    return items.filter(i =>
      i.certificateName.toLowerCase().indexOf(q) >= 0 ||
      i.documentRef.toLowerCase().indexOf(q) >= 0);
  }, [items, query]);

  const columns: IColumn[] = [
    { key: 'name', name: 'Certificate', fieldName: 'certificateName', minWidth: 160, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.certificateName}</span> },
    { key: 'ref', name: 'Document Ref #', fieldName: 'documentRef', minWidth: 120, isResizable: true },
    { key: 'owner', name: 'Owner', minWidth: 140, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.owner?.title ?? '—'}</span> },
    { key: 'dept', name: 'Department', minWidth: 130, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.department?.title ?? '—'}</span> },
    { key: 'section', name: 'Section', minWidth: 150, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.section?.title ?? '—'}</span> },
    { key: 'expiry', name: 'Expiry', minWidth: 110, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.expiryDate ? i.expiryDate.toLocaleDateString() : '—'}</span> },
    { key: 'daysleft', name: 'Days left', minWidth: 90, isResizable: true,
      onRender: (i: ICertificate) => <DaysLeftBadge expiry={i.expiryDate} /> },
    { key: 'actions', name: 'Actions', minWidth: 90,
      onRender: (i: ICertificate) => canModify(i, currentUserId)
        ? <>
            <IconButton iconProps={{ iconName: 'Edit' }} title="Edit" onClick={() => onEdit(i)} />
            <IconButton iconProps={{ iconName: 'Delete' }} title="Delete" onClick={() => onDelete(i)} />
          </>
        : <span>—</span> }
  ];

  return (
    <div>
      <SearchBox placeholder="Search name or document ref…" onChange={(_, v) => setQuery(v ?? '')} styles={{ root: { maxWidth: 320, marginBottom: 8 } }} />
      <DetailsList items={filtered} columns={columns} selectionMode={SelectionMode.none} setKey="certs" />
    </div>
  );
};
