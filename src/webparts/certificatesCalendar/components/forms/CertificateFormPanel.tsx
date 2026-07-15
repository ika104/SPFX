import * as React from 'react';
import { Panel, PanelType } from '@fluentui/react/lib/Panel';
import { TextField } from '@fluentui/react/lib/TextField';
import { Dropdown, IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { PrimaryButton, DefaultButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { DatePicker } from '@fluentui/react/lib/DatePicker';
import { PeoplePicker, PrincipalType } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { ICertificate, ICertificateInput, IDepartmentOption, ISectionOption } from '../../models/ICertificate';

export interface ICertificateFormPanelProps {
  isOpen: boolean; mode: 'add' | 'edit'; initial?: ICertificate;
  departments: IDepartmentOption[]; sections: ISectionOption[]; context: WebPartContext;
  saving: boolean; saveError?: string;
  onSave: (input: ICertificateInput) => void; onDismiss: () => void;
}

export const CertificateFormPanel: React.FC<ICertificateFormPanelProps> = (p) => {
  const [name, setName] = React.useState('');
  const [docRef, setDocRef] = React.useState('');
  const [ownerId, setOwnerId] = React.useState<number | undefined>(undefined);
  const [ccIds, setCcIds] = React.useState<number[]>([]);
  const [expiry, setExpiry] = React.useState<Date | undefined>(undefined);
  const [created, setCreated] = React.useState<Date | undefined>(undefined);
  const [deptId, setDeptId] = React.useState<number | undefined>(undefined);
  const [sectionId, setSectionId] = React.useState<number | undefined>(undefined);
  const [description, setDescription] = React.useState('');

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
      expiryDate: expiry, createdDate: created, departmentId: deptId, sectionId, description });
  };

  const onFooter = (): JSX.Element => (
    <div>
      <PrimaryButton text={p.saving ? 'Saving…' : 'Save'} onClick={submit} disabled={requiredMissing || p.saving} styles={{ root: { marginRight: 8 } }} />
      <DefaultButton text="Cancel" onClick={p.onDismiss} disabled={p.saving} />
    </div>
  );

  return (
    <Panel isOpen={p.isOpen} onDismiss={p.onDismiss} type={PanelType.medium}
      headerText={p.mode === 'add' ? 'Add certificate' : 'Edit certificate'}
      onRenderFooterContent={onFooter} isFooterAtBottom>
      {p.saveError && <MessageBar messageBarType={MessageBarType.error}>{p.saveError}</MessageBar>}
      <TextField label="Certificate name" required value={name} onChange={(_, v) => setName(v ?? '')} />
      <TextField label="Document Reference Number" required value={docRef} onChange={(_, v) => setDocRef(v ?? '')} />
      <PeoplePicker context={p.context as never} titleText="Owner" required personSelectionLimit={1}
        principalTypes={[PrincipalType.User]} ensureUser
        defaultSelectedUsers={p.initial?.owner?.email ? [p.initial.owner.email] : []}
        onChange={(items) => setOwnerId(items && items[0] && (items[0] as { id?: string }).id ? Number((items[0] as { id?: string }).id) : undefined)} />
      <PeoplePicker context={p.context as never} titleText="CC" personSelectionLimit={10}
        principalTypes={[PrincipalType.User]} ensureUser
        defaultSelectedUsers={p.initial?.cc.map(c => c.email) ?? []}
        onChange={(items) => setCcIds((items ?? []).map(i => Number((i as { id?: string }).id)).filter(n => !isNaN(n)))} />
      <DatePicker label="Expiry date" isRequired value={expiry} onSelectDate={(d) => setExpiry(d ?? undefined)} />
      <DatePicker label="Created date" isRequired value={created} onSelectDate={(d) => setCreated(d ?? undefined)} />
      <Dropdown label="Department" required options={deptOptions}
        selectedKey={deptId ?? null} onChange={(_, o) => onDeptChange(o ? Number(o.key) : undefined)} />
      <Dropdown label="Section" required options={sectionOptions}
        selectedKey={sectionId ?? null} disabled={deptId === undefined}
        placeholder={deptId === undefined ? 'Select a department first' : 'Select a section'}
        onChange={(_, o) => setSectionId(o ? Number(o.key) : undefined)} />
      <TextField label="Description" multiline rows={4} value={description} onChange={(_, v) => setDescription(v ?? '')} />
    </Panel>
  );
};
