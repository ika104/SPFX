import * as React from 'react';
import { Modal } from '@fluentui/react/lib/Modal';
import { TextField } from '@fluentui/react/lib/TextField';
import { Dropdown, IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { PrimaryButton, DefaultButton, IconButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { DatePicker } from '@fluentui/react/lib/DatePicker';
import { PeoplePicker, PrincipalType, IPeoplePickerContext } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { ICertificate, ICertificateInput, IDepartmentOption, ISectionOption } from '../../models/ICertificate';

export interface ICertificateFormPanelProps {
  isOpen: boolean; mode: 'add' | 'edit'; initial?: ICertificate;
  departments: IDepartmentOption[]; sections: ISectionOption[]; context: WebPartContext;
  existingAttachments: string[]; onDeleteExisting: (fileName: string) => void;
  canEdit: boolean; onRequestDelete: () => void;
  saving: boolean; saveError?: string;
  onSave: (input: ICertificateInput, newFiles: File[]) => void; onDismiss: () => void;
}

export const CertificateFormPanel: React.FC<ICertificateFormPanelProps> = (p) => {
  // The PeoplePicker needs a specific context shape (not the raw WebPartContext).
  // Cast bridges duplicate nested @microsoft/sp-http type copies pulled by the control.
  const peopleContext = React.useMemo(() => ({
    absoluteUrl: p.context.pageContext.web.absoluteUrl,
    spHttpClient: p.context.spHttpClient,
    msGraphClientFactory: p.context.msGraphClientFactory
  } as unknown as IPeoplePickerContext), [p.context]);

  const [name, setName] = React.useState('');
  const [docRef, setDocRef] = React.useState('');
  const [ownerId, setOwnerId] = React.useState<number | undefined>(undefined);
  const [ccIds, setCcIds] = React.useState<number[]>([]);
  const [expiry, setExpiry] = React.useState<Date | undefined>(undefined);
  const [created, setCreated] = React.useState<Date | undefined>(undefined);
  const [deptId, setDeptId] = React.useState<number | undefined>(undefined);
  const [sectionId, setSectionId] = React.useState<number | undefined>(undefined);
  const [description, setDescription] = React.useState('');
  const [newFiles, setNewFiles] = React.useState<File[]>([]);

  React.useEffect(() => {
    if (p.isOpen) {
      setName(p.initial?.certificateName ?? '');
      setDocRef(p.initial?.documentRef ?? '');
      setOwnerId(p.initial?.owner?.id);
      setCcIds(p.initial?.cc.map(c => c.id) ?? []);
      setExpiry(p.initial?.expiryDate);
      setCreated(p.initial?.createdDate);
      setDeptId(p.initial?.department?.id);
      setSectionId(p.initial?.section?.id);
      setDescription(p.initial?.description ?? '');
      setNewFiles([]);
    }
  }, [p.isOpen, p.initial]);

  // Currently selected department's name, used to filter sections (cascade).
  const selectedDeptName = React.useMemo(
    () => p.departments.filter(d => d.id === deptId)[0]?.name,
    [p.departments, deptId]);

  const deptOptions: IDropdownOption[] = p.departments.map(d => ({ key: d.id, text: d.name }));
  const sectionOptions: IDropdownOption[] = React.useMemo(() =>
    p.sections
      .filter(s => selectedDeptName !== undefined && s.departmentName === selectedDeptName)
      .map(s => ({ key: s.id, text: s.section || s.combined })),
    [p.sections, selectedDeptName]);

  const onDeptChange = (id: number | undefined): void => {
    setDeptId(id);
    const newDeptName = p.departments.filter(d => d.id === id)[0]?.name;
    const stillValid = p.sections.some(s => s.id === sectionId && s.departmentName === newDeptName);
    if (!stillValid) { setSectionId(undefined); }
  };

  const requiredMissing = !name.trim() || !docRef.trim() || ownerId === undefined
    || !expiry || !created || deptId === undefined || sectionId === undefined;

  const submit = (): void => {
    p.onSave({ certificateName: name.trim(), documentRef: docRef.trim(), ownerId, ccIds,
      expiryDate: expiry, createdDate: created, departmentId: deptId, sectionId, description }, newFiles);
  };

  const onFilesPicked = (e: React.ChangeEvent<HTMLInputElement>): void => {
    const fl = e.target.files;
    const picked: File[] = [];
    if (fl) { for (let i = 0; i < fl.length; i++) { picked.push(fl[i]); } }
    if (picked.length > 0) { setNewFiles(prev => [...prev, ...picked]); }
    e.target.value = ''; // allow re-picking the same file
  };
  const removeNewFile = (idx: number): void => {
    setNewFiles(prev => prev.filter((_, i) => i !== idx));
  };

  const ro = !p.canEdit; // read-only when the current user cannot edit this item
  const headerText = p.mode === 'add' ? 'Add certificate' : (p.canEdit ? 'Edit certificate' : 'Certificate details');

  return (
    <Modal isOpen={p.isOpen} onDismiss={p.onDismiss} isBlocking={p.saving}
      styles={{ main: { width: 680, maxWidth: '92vw', maxHeight: '88vh', borderRadius: 12, overflow: 'hidden' } }}>
      <div style={{ display: 'flex', flexDirection: 'column', maxHeight: '88vh' }}>
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between',
          padding: '18px 24px', borderBottom: '1px solid #edebe9' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
            <span style={{ width: 4, height: 22, borderRadius: 2, background: '#0f6cbd', display: 'inline-block' }} />
            <h2 style={{ margin: 0, fontSize: 18, fontWeight: 600 }}>{headerText}</h2>
          </div>
          <IconButton iconProps={{ iconName: 'Cancel' }} ariaLabel="Close" onClick={p.onDismiss} disabled={p.saving} />
        </div>

        <div style={{ padding: '16px 24px', overflowY: 'auto', flex: '1 1 auto', minHeight: 0 }}>
          {p.saveError && <MessageBar messageBarType={MessageBarType.error} styles={{ root: { marginBottom: 12 } }}>{p.saveError}</MessageBar>}
          <TextField label="Certificate name" required value={name} disabled={ro} onChange={(_, v) => setName(v ?? '')} />
          <TextField label="Document Reference Number" required value={docRef} disabled={ro} onChange={(_, v) => setDocRef(v ?? '')} />
          <PeoplePicker context={peopleContext} titleText="Owner" required personSelectionLimit={1} disabled={ro}
            principalTypes={[PrincipalType.User]} ensureUser
            defaultSelectedUsers={p.initial?.owner?.email ? [p.initial.owner.email] : []}
            onChange={(items) => setOwnerId(items && items[0] && (items[0] as { id?: string }).id ? Number((items[0] as { id?: string }).id) : undefined)} />
          <PeoplePicker context={peopleContext} titleText="CC" personSelectionLimit={10} disabled={ro}
            principalTypes={[PrincipalType.User]} ensureUser
            defaultSelectedUsers={p.initial?.cc.map(c => c.email) ?? []}
            onChange={(items) => setCcIds((items ?? []).map(i => Number((i as { id?: string }).id)).filter(n => !isNaN(n)))} />
          <DatePicker label="Expiry date *" value={expiry} disabled={ro} onSelectDate={(d) => setExpiry(d ?? undefined)} placeholder="Select a date" />
          <DatePicker label="Created date *" value={created} disabled={ro} onSelectDate={(d) => setCreated(d ?? undefined)} placeholder="Select a date" />
          <Dropdown label="Department" required options={deptOptions} disabled={ro}
            selectedKey={deptId ?? null} onChange={(_, o) => onDeptChange(o ? Number(o.key) : undefined)} />
          <Dropdown label="Section" required options={sectionOptions}
            selectedKey={sectionId ?? null} disabled={ro || deptId === undefined}
            placeholder={deptId === undefined ? 'Select a department first' : 'Select a section'}
            onChange={(_, o) => setSectionId(o ? Number(o.key) : undefined)} />
          <TextField label="Description" multiline rows={4} value={description} disabled={ro} onChange={(_, v) => setDescription(v ?? '')} />

          <div style={{ marginTop: 16 }}>
            <label style={{ display: 'block', fontWeight: 600, marginBottom: 6 }}>Attachments</label>
            {p.existingAttachments.length > 0 && (
              <ul style={{ listStyle: 'none', padding: 0, margin: '0 0 8px' }}>
                {p.existingAttachments.map(fileName => (
                  <li key={fileName} style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                    <span>📎 {fileName}</span>
                    {p.canEdit && (
                      <IconButton iconProps={{ iconName: 'Delete' }} title={`Remove ${fileName}`}
                        disabled={p.saving} onClick={() => p.onDeleteExisting(fileName)} />
                    )}
                  </li>
                ))}
              </ul>
            )}
            {newFiles.length > 0 && (
              <ul style={{ listStyle: 'none', padding: 0, margin: '0 0 8px' }}>
                {newFiles.map((f, idx) => (
                  <li key={`${f.name}-${idx}`} style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                    <span>🆕 {f.name}</span>
                    <IconButton iconProps={{ iconName: 'Cancel' }} title={`Remove ${f.name}`}
                      disabled={p.saving} onClick={() => removeNewFile(idx)} />
                  </li>
                ))}
              </ul>
            )}
            {p.canEdit && <input type="file" multiple onChange={onFilesPicked} disabled={p.saving} />}
            {ro && p.existingAttachments.length === 0 && <span style={{ color: '#605e5c' }}>No attachments.</span>}
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '14px 24px', borderTop: '1px solid #edebe9' }}>
          {p.canEdit && (
            <PrimaryButton text={p.saving ? 'Saving…' : 'Save'} onClick={submit} disabled={requiredMissing || p.saving} />
          )}
          {p.canEdit && p.mode === 'edit' && (
            <DefaultButton text="Delete" iconProps={{ iconName: 'Delete' }} onClick={p.onRequestDelete}
              disabled={p.saving} styles={{ root: { color: '#d13438', borderColor: '#d13438' } }} />
          )}
          <div style={{ flex: 1 }} />
          <DefaultButton text={p.canEdit ? 'Cancel' : 'Close'} onClick={p.onDismiss} disabled={p.saving} />
        </div>
      </div>
    </Modal>
  );
};
