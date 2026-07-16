import * as React from 'react';
import { DetailsList, IColumn, SelectionMode, DetailsRow, IDetailsRowProps } from '@fluentui/react/lib/DetailsList';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { Pagination } from '@pnp/spfx-controls-react/lib/Pagination';
import { ICertificate } from '../../models/ICertificate';
import { DEPT_SECTION_SEPARATOR } from '../../models/fields';
import { daysUntil, getExpiryTier, TIER_COLORS } from '../../utils/expiry';

const PAGE_SIZE = 12;

// Section lookups store the combined "Department - Section"; show only the section part.
function sectionShortName(combined: string | undefined): string {
  if (!combined) { return '—'; }
  const idx = combined.indexOf(DEPT_SECTION_SEPARATOR);
  return idx >= 0 ? combined.slice(idx + DEPT_SECTION_SEPARATOR.length).trim() : combined;
}

export interface ITableViewProps {
  items: ICertificate[];
  onOpen: (item: ICertificate) => void;
}

function DaysLeftBadge({ expiry }: { expiry: Date | undefined }): JSX.Element {
  const tier = getExpiryTier(expiry);
  if (tier === 'none') { return <span>—</span>; }
  const label = tier === 'expired' ? 'Expired' : `${daysUntil(expiry as Date)} days`;
  return <span style={{ color: '#fff', background: TIER_COLORS[tier], padding: '2px 8px', borderRadius: 10, fontSize: 12 }}>{label}</span>;
}

export const TableView: React.FC<ITableViewProps> = ({ items, onOpen }) => {
  const [query, setQuery] = React.useState('');
  const [page, setPage] = React.useState(1); // 1-based
  const filtered = React.useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) { return items; }
    return items.filter(i =>
      i.certificateName.toLowerCase().indexOf(q) >= 0 ||
      i.documentRef.toLowerCase().indexOf(q) >= 0);
  }, [items, query]);

  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  // Keep the current page in range when the result set shrinks (e.g. after a search).
  React.useEffect(() => { if (page > totalPages) { setPage(1); } }, [totalPages, page]);
  const paged = React.useMemo(
    () => filtered.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE),
    [filtered, page]);

  const columns: IColumn[] = [
    { key: 'ref', name: 'Document Reference Number', fieldName: 'documentRef', minWidth: 150, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.documentRef}</span> },
    { key: 'name', name: 'Certificate', fieldName: 'certificateName', minWidth: 160, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.certificateName}</span> },
    { key: 'dept', name: 'Department', minWidth: 130, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.department?.title ?? '—'}</span> },
    { key: 'section', name: 'Section', minWidth: 150, isResizable: true,
      onRender: (i: ICertificate) => <span>{sectionShortName(i.section?.title)}</span> },
    { key: 'owner', name: 'Owner', minWidth: 140, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.owner?.title ?? '—'}</span> },
    { key: 'cc', name: 'CC', minWidth: 160, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.cc.length > 0 ? i.cc.map(c => c.title).join(', ') : '—'}</span> },
    { key: 'expiry', name: 'Expiry', minWidth: 110, isResizable: true,
      onRender: (i: ICertificate) => <span>{i.expiryDate ? i.expiryDate.toLocaleDateString() : '—'}</span> },
    { key: 'daysleft', name: 'Days left', minWidth: 90, isResizable: true,
      onRender: (i: ICertificate) => <DaysLeftBadge expiry={i.expiryDate} /> }
  ];

  const onRenderRow = (rowProps?: IDetailsRowProps): JSX.Element | null => {
    if (!rowProps) { return null; }
    return (
      <div style={{ cursor: 'pointer' }} onClick={() => onOpen(rowProps.item as ICertificate)}>
        <DetailsRow {...rowProps} />
      </div>
    );
  };

  return (
    <div>
      <SearchBox placeholder="Search name or document ref…" onChange={(_, v) => { setQuery(v ?? ''); setPage(1); }} styles={{ root: { maxWidth: 320, marginBottom: 8 } }} />
      <DetailsList items={paged} columns={columns} selectionMode={SelectionMode.none} setKey="certs" onRenderRow={onRenderRow} />
      {totalPages > 1 && (
        <div style={{ marginTop: 8 }}>
          <Pagination currentPage={page} totalPages={totalPages} onChange={setPage} limiter={5} />
        </div>
      )}
      <p style={{ fontSize: 12, color: '#605e5c', marginTop: 4 }}>
        Click a row to view or edit. Showing {paged.length} of {filtered.length} certificate{filtered.length === 1 ? '' : 's'}.
      </p>
    </div>
  );
};
