# Licenses & Certifications Calendar Web Part — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build an SPFx React web part that lets users add/edit/delete items in the "Licenses and Certifications Calendar" SharePoint list, viewable as either a calendar (by expiry date) or a table, with owner/creator-only editing and days-to-expiry color tiers.

**Architecture:** A single client-side web part. A `CertificateService` (wrapping PnPjs) is the only module that talks to SharePoint. Pure logic (permission check, days-left tiering, field mapping) lives in small, unit-tested utils. Fluent UI renders the shell, table, form panel, and dialogs; `react-big-calendar` renders the calendar. State lives in the root component; views and forms are presentational.

**Tech Stack:** SPFx 1.21.1 (gulp toolchain), React 17.0.1, TypeScript 5.3, Fluent UI React v8, PnPjs v4 (`@pnp/sp`), `@pnp/spfx-controls-react` (PeoplePicker), `react-big-calendar` + `date-fns`, Jest + ts-jest for unit tests.

## Global Constraints

- **SPFx version:** `@microsoft/generator-sharepoint@1.21.1` (gulp toolchain).
- **Node.js:** v22 LTS (confirmed installed: v22.17.0). SPFx 1.21.x supports Node v22 only.
- **React:** 17.0.1 / react-dom 17.0.1 — **SPFx-provided; never upgrade or add a second copy.**
- **TypeScript:** ~5.3.3 (SPFx 1.21 default). Do not bump.
- **Target list:** referenced by **server-relative URL `Lists/Global Calendar`** (the display name is "Licenses and Certifications Calendar"; the URL kept the original name). Never reference by display name.
- **Fields in scope (9):** CertificateName*, Document Reference Number*, Owner* (single person), ExpiryDate* (date), CreatedDate* (date), **Department*** (lookup → CC Departments1), **Section*** (lookup → CC Sections), CC (multi person), Description (multiline). (* = required; 7 required total.)
- **Department/Section cascading:** two lookup columns on the calendar list — **Department** (→ list `CC Departments1`, field `DepartmentName`) and **Section** (→ list `CC Sections`, field `SectionName`, which stores the combined "Dept - Section"). CC Sections has no parent-department column: filter sections for a chosen department by `SectionName` starting with `"<DepartmentName> - "`; the section label shown is the text after the first " - ". Save writes the department item id → calendar Department, section item id → calendar Section.
- **Out of scope entirely:** EnvironmentType, DaysLeft (calculated), Total days left (number), and the deprecated combined `Department - Section` lookup column (do NOT write to it). Not shown, not written.
- **Permission rule:** anyone can add; edit/delete only when current user is the item's **Owner** OR its **Created By (Author)**.
- **Color tiers (computed = ExpiryDate − today):** Expired (past) = grey `#605e5c`; ≤30 days = red `#d13438`; 31–90 days = amber `#ff8c00`; >90 days = green `#107c10`.
- **Internal field names are confirmed in Task 3 before any service code uses them.** The names below in `fields.ts` are placeholders **to be overwritten with verified values from Task 3.**
- **Commits:** small and frequent. **Do not `git push` without asking the user.** Work happens on branch `Licenses-and-Certifications-Calendar`.

---

### Task 1: Install toolchain and scaffold the SPFx web part

**Files:**
- Create: entire SPFx project scaffold at repo root `C:\SPFX Webparts\CC Calendar List\`
- Preserve existing: `.git/`, `.gitignore`, `README.md`, `docs/`

**Interfaces:**
- Produces: a buildable SPFx solution with web part alias `CertificatesCalendar`, and `gulp serve` working against the hosted workbench.

- [ ] **Step 1: Install global scaffolding tools**

The scaffold generator, Yeoman, and gulp CLI are not installed. Install them (versions pinned so scaffolding matches this plan):

```powershell
npm install --global yo gulp-cli @microsoft/generator-sharepoint@1.21.1
```

- [ ] **Step 2: Verify the tools resolve**

```powershell
yo --version; gulp --version; npm ls -g @microsoft/generator-sharepoint
```
Expected: `yo` prints a version, `gulp` prints "CLI version …", and the generator shows `@microsoft/generator-sharepoint@1.21.1`.

- [ ] **Step 3: Scaffold into a temp folder (the repo root is non-empty)**

The Yeoman generator will not scaffold cleanly into a folder that already has `README.md`/`docs`. Scaffold into a temp folder, then move files in.

```powershell
$scaffold = "$env:TEMP\cc-cal-scaffold"
if (Test-Path $scaffold) { Remove-Item -Recurse -Force $scaffold }
New-Item -ItemType Directory $scaffold | Out-Null
Set-Location $scaffold
yo @microsoft/sharepoint `
  --solution-name "licenses-certifications-calendar" `
  --component-type webpart `
  --component-name "CertificatesCalendar" `
  --component-description "Add, edit, and delete Licenses and Certifications Calendar items" `
  --framework react `
  --skip-install `
  --quick-start false
```
Expected: generator completes with "Congratulations! Solution … is created."

- [ ] **Step 4: Move scaffold into the repo root, keeping our git/docs/gitignore**

```powershell
$proj = "C:\SPFX Webparts\CC Calendar List"
# Copy everything except the scaffold's README (keep ours) and any .gitignore (keep ours)
Get-ChildItem -Force $scaffold | Where-Object { $_.Name -notin @('README.md','.gitignore') } |
  ForEach-Object { Copy-Item -Recurse -Force $_.FullName (Join-Path $proj $_.Name) }
Set-Location $proj
git status --short
```
Expected: new SPFx files (`package.json`, `gulpfile.js`, `config/`, `src/`, `tsconfig.json`, etc.) appear as untracked. `docs/`, `README.md`, `.gitignore` unchanged.

- [ ] **Step 5: Install dependencies**

```powershell
Set-Location "C:\SPFX Webparts\CC Calendar List"
npm install
```
Expected: completes; `node_modules/` created (already git-ignored).

- [ ] **Step 6: Trust the dev certificate and confirm the build serves**

```powershell
gulp trust-dev-cert
gulp bundle
```
Expected: `gulp bundle` finishes with "Finished 'bundle'" and no errors. (Skip `gulp serve` here; runtime verification is Task 12.)

- [ ] **Step 7: Commit**

```powershell
git add -A
git commit -m "Scaffold SPFx 1.21.1 React web part (CertificatesCalendar)"
```

---

### Task 2: Add project dependencies (PnPjs, controls, calendar, Jest)

**Files:**
- Modify: `package.json` (dependencies + devDependencies + test scripts)
- Create: `jest.config.js`, `tsconfig.jest.json`, `src/__mocks__/scss.js`

**Interfaces:**
- Produces: `npm test` runs Jest against `*.test.ts(x)` files; runtime libs available for later tasks.

- [ ] **Step 1: Install runtime dependencies**

```powershell
Set-Location "C:\SPFX Webparts\CC Calendar List"
npm install @pnp/sp@^4 @pnp/spfx-controls-react@^3 react-big-calendar@^1.15.0 date-fns@^3
```

- [ ] **Step 2: Install dev/test dependencies**

```powershell
npm install --save-dev jest@^29 ts-jest@^29 @types/jest@^29 jest-environment-jsdom@^29 @testing-library/react@^12 @testing-library/jest-dom@^6 @types/react-big-calendar@^1
```
(`@testing-library/react@^12` is the React 17-compatible line.)

- [ ] **Step 3: Create `tsconfig.jest.json`**

```json
{
  "extends": "./tsconfig.json",
  "compilerOptions": {
    "module": "commonjs",
    "jsx": "react",
    "esModuleInterop": true,
    "types": ["jest", "node"]
  }
}
```

- [ ] **Step 4: Create `src/__mocks__/scss.js`** (so imported `.module.scss` files don't break tests)

```js
module.exports = {};
```

- [ ] **Step 5: Create `jest.config.js`**

```js
module.exports = {
  preset: 'ts-jest',
  testEnvironment: 'jsdom',
  roots: ['<rootDir>/src'],
  testMatch: ['**/*.test.ts', '**/*.test.tsx'],
  moduleNameMapper: {
    '\\.(scss|css)$': '<rootDir>/src/__mocks__/scss.js'
  },
  transform: {
    '^.+\\.(ts|tsx)$': ['ts-jest', { tsconfig: 'tsconfig.jest.json' }]
  },
  setupFilesAfterEnv: ['@testing-library/jest-dom']
};
```

- [ ] **Step 6: Add test scripts to `package.json`**

In the `"scripts"` block add:
```json
    "test": "jest",
    "test:watch": "jest --watch"
```

- [ ] **Step 7: Verify Jest runs (no tests yet is a pass)**

```powershell
npm test -- --passWithNoTests
```
Expected: "No tests found, exiting with code 0" / passes.

- [ ] **Step 8: Commit**

```powershell
git add -A
git commit -m "Add PnPjs, spfx-controls-react, react-big-calendar, and Jest test harness"
```

---

### Task 3: Confirm the list's exact internal field names

**Files:**
- Create: `docs/superpowers/notes/field-names.md` (record verified internal names)

**Interfaces:**
- Produces: the verified internal names consumed by Task 4 (`fields.ts`).

- [ ] **Step 1: Retrieve field internal names from the live list**

Run this in a browser tab already signed in to the site, or via any REST client, and record the JSON:
```
https://citycementcompany.sharepoint.com/sites/DigitalHUBSupportSite/_api/web/lists/getByTitle('Licenses and Certifications Calendar')/fields?$select=Title,InternalName,TypeAsString,LookupList,LookupField&$filter=Hidden eq false
```
If `getByTitle` with the display name 404s (rename edge cases), use the URL segment instead:
```
.../_api/web/GetList('/sites/DigitalHUBSupportSite/Lists/Global Calendar')/fields?$select=Title,InternalName,TypeAsString
```

- [ ] **Step 2: Record the mapping**

Create `docs/superpowers/notes/field-names.md` with a table of Display → InternalName → TypeAsString for the calendar list: CertificateName, Document Reference Number, Owner, CC, ExpiryDate, CreatedDate, **Department** (lookup), **Section** (lookup). For the two lookups record `LookupList` (source list id) and `LookupField`. Person fields are written via the `<InternalName>Id` property and expanded via `<InternalName>/Title,EMail,Id`; lookup fields likewise write `<InternalName>Id` and expand `<InternalName>/Id,Title`.

Also record the master lists' field internal names (they may differ from display):
```
.../_api/web/lists/getByTitle('CC Departments1')/fields?$select=Title,InternalName,TypeAsString&$filter=Hidden eq false
.../_api/web/lists/getByTitle('CC Sections')/fields?$select=Title,InternalName,TypeAsString&$filter=Hidden eq false
```
Confirm the internal names for `DepartmentName` (CC Departments1) and `SectionName` (CC Sections). Do NOT record anything for the deprecated combined "Department - Section" column — it is out of scope.

- [ ] **Step 3: Commit**

```powershell
git add docs/superpowers/notes/field-names.md
git commit -m "Record verified internal field names for the calendar list"
```

---

### Task 4: Field-name constants and the certificate model

**Files:**
- Create: `src/webparts/certificatesCalendar/models/fields.ts`
- Create: `src/webparts/certificatesCalendar/models/ICertificate.ts`

**Interfaces:**
- Produces: `FIELDS` constant (internal names), `IPersonRef`, `ILookupRef`, `ICertificate`, `ICertificateInput` — consumed by the service, forms, and views.

- [ ] **Step 1: Create `fields.ts`** (replace the string values with Task 3's verified internal names)

```ts
// Internal SharePoint field names. VERIFY against docs/superpowers/notes/field-names.md.
export const FIELDS = {
  certificateName: 'CertificateName',
  documentRef: 'Document_x0020_Reference_x0020_Number',
  owner: 'Owner',
  cc: 'CC',
  expiryDate: 'ExpiryDate',
  createdDate: 'CreatedDate',
  department: 'Department', // lookup -> CC Departments1
  section: 'Section',       // lookup -> CC Sections
  description: 'Description'
} as const;

// Calendar list (referenced by stable server-relative URL, not display name).
export const LIST_SERVER_RELATIVE_URL = '/sites/DigitalHUBSupportSite/Lists/Global Calendar';

// Master lists for the cascading dropdowns (by display title; verify in Task 3).
export const DEPARTMENTS_LIST_TITLE = 'CC Departments1';
export const SECTIONS_LIST_TITLE = 'CC Sections';
export const DEPARTMENT_NAME_FIELD = 'DepartmentName'; // in CC Departments1
export const SECTION_NAME_FIELD = 'SectionName';       // in CC Sections (combined "Dept - Section")
export const DEPT_SECTION_SEPARATOR = ' - ';           // split SectionName on FIRST occurrence
```

- [ ] **Step 2: Create `ICertificate.ts`**

```ts
export interface IPersonRef { id: number; title: string; email: string; }
export interface ILookupRef { id: number; title: string; }

export interface ICertificate {
  id: number;
  certificateName: string;
  documentRef: string;
  owner: IPersonRef | undefined;
  cc: IPersonRef[];
  expiryDate: Date | undefined;
  createdDate: Date | undefined;
  department: ILookupRef | undefined; // -> CC Departments1
  section: ILookupRef | undefined;    // -> CC Sections (title = combined "Dept - Section")
  description: string;
  authorId: number; // SharePoint Author (Created By) user id, for permission checks
}

// Shape the form produces; service maps it to SharePoint payload.
export interface ICertificateInput {
  certificateName: string;
  documentRef: string;
  ownerId: number | undefined;
  ccIds: number[];
  expiryDate: Date | undefined;
  createdDate: Date | undefined;
  departmentId: number | undefined; // CC Departments1 item id
  sectionId: number | undefined;    // CC Sections item id
  description: string;
}

// Master-list option rows for the cascading dropdowns.
export interface IDepartmentOption { id: number; name: string; }               // name = DepartmentName
export interface ISectionOption { id: number; combined: string; departmentName: string; section: string; } // parsed from SectionName
```

- [ ] **Step 3: Commit**

```powershell
git add src/webparts/certificatesCalendar/models
git commit -m "Add field-name constants and certificate model types"
```

---

### Task 5: Days-to-expiry tier utility (TDD)

**Files:**
- Create: `src/webparts/certificatesCalendar/utils/expiry.ts`
- Test: `src/webparts/certificatesCalendar/utils/expiry.test.ts`

**Interfaces:**
- Produces: `type ExpiryTier = 'expired' | 'critical' | 'warning' | 'healthy'`; `daysUntil(expiry: Date, today?: Date): number`; `getExpiryTier(expiry: Date | undefined, today?: Date): ExpiryTier | 'none'`; `TIER_COLORS: Record<ExpiryTier, string>`.

- [ ] **Step 1: Write the failing test**

```ts
import { daysUntil, getExpiryTier, TIER_COLORS } from './expiry';

const today = new Date(2026, 6, 15); // 2026-07-15, local midnight-ish

describe('daysUntil', () => {
  it('is 0 when expiry is today', () => {
    expect(daysUntil(new Date(2026, 6, 15), today)).toBe(0);
  });
  it('is positive in the future and negative in the past', () => {
    expect(daysUntil(new Date(2026, 6, 25), today)).toBe(10);
    expect(daysUntil(new Date(2026, 6, 5), today)).toBe(-10);
  });
  it('ignores time-of-day (whole calendar days)', () => {
    expect(daysUntil(new Date(2026, 6, 16, 23, 59), new Date(2026, 6, 15, 0, 1))).toBe(1);
  });
});

describe('getExpiryTier', () => {
  it('returns none when no date', () => {
    expect(getExpiryTier(undefined, today)).toBe('none');
  });
  it('expired for any past date', () => {
    expect(getExpiryTier(new Date(2026, 6, 14), today)).toBe('expired');
  });
  it('critical from 0 through 30 days', () => {
    expect(getExpiryTier(new Date(2026, 6, 15), today)).toBe('critical'); // 0
    expect(getExpiryTier(new Date(2026, 7, 14), today)).toBe('critical'); // 30
  });
  it('warning from 31 through 90 days', () => {
    expect(getExpiryTier(new Date(2026, 7, 15), today)).toBe('warning');  // 31
    expect(getExpiryTier(new Date(2026, 9, 13), today)).toBe('warning');  // 90
  });
  it('healthy beyond 90 days', () => {
    expect(getExpiryTier(new Date(2026, 9, 14), today)).toBe('healthy');  // 91
  });
  it('exposes a color per tier', () => {
    expect(TIER_COLORS.critical).toBe('#d13438');
  });
});
```

- [ ] **Step 2: Run the test to verify it fails**

```powershell
npm test -- expiry.test.ts
```
Expected: FAIL — "Cannot find module './expiry'".

- [ ] **Step 3: Implement `expiry.ts`**

```ts
export type ExpiryTier = 'expired' | 'critical' | 'warning' | 'healthy';

export const TIER_COLORS: Record<ExpiryTier, string> = {
  expired: '#605e5c',
  critical: '#d13438',
  warning: '#ff8c00',
  healthy: '#107c10'
};

const MS_PER_DAY = 24 * 60 * 60 * 1000;

function atMidnight(d: Date): number {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
}

export function daysUntil(expiry: Date, today: Date = new Date()): number {
  return Math.round((atMidnight(expiry) - atMidnight(today)) / MS_PER_DAY);
}

export function getExpiryTier(expiry: Date | undefined, today: Date = new Date()): ExpiryTier | 'none' {
  if (!expiry) { return 'none'; }
  const d = daysUntil(expiry, today);
  if (d < 0) { return 'expired'; }
  if (d <= 30) { return 'critical'; }
  if (d <= 90) { return 'warning'; }
  return 'healthy';
}
```

- [ ] **Step 4: Run the test to verify it passes**

```powershell
npm test -- expiry.test.ts
```
Expected: PASS (all cases green).

- [ ] **Step 5: Commit**

```powershell
git add src/webparts/certificatesCalendar/utils/expiry.ts src/webparts/certificatesCalendar/utils/expiry.test.ts
git commit -m "Add days-to-expiry tier utility with tests"
```

---

### Task 6: Permission utility `canModify` (TDD)

**Files:**
- Create: `src/webparts/certificatesCalendar/utils/permissions.ts`
- Test: `src/webparts/certificatesCalendar/utils/permissions.test.ts`

**Interfaces:**
- Produces: `canModify(item: ICertificate, currentUserId: number): boolean`.

- [ ] **Step 1: Write the failing test**

```ts
import { canModify } from './permissions';
import { ICertificate } from '../models/ICertificate';

function make(partial: Partial<ICertificate>): ICertificate {
  return {
    id: 1, certificateName: 'x', documentRef: 'x',
    owner: undefined, cc: [], expiryDate: undefined, createdDate: undefined,
    department: undefined, description: '', authorId: 0, ...partial
  };
}

describe('canModify', () => {
  it('true when current user is the Owner', () => {
    const item = make({ owner: { id: 5, title: 'A', email: 'a@x' }, authorId: 9 });
    expect(canModify(item, 5)).toBe(true);
  });
  it('true when current user is the creator (Author)', () => {
    const item = make({ owner: { id: 5, title: 'A', email: 'a@x' }, authorId: 7 });
    expect(canModify(item, 7)).toBe(true);
  });
  it('false when user is neither owner nor creator', () => {
    const item = make({ owner: { id: 5, title: 'A', email: 'a@x' }, authorId: 7 });
    expect(canModify(item, 3)).toBe(false);
  });
  it('false when owner is empty and user is not the creator', () => {
    const item = make({ owner: undefined, authorId: 7 });
    expect(canModify(item, 3)).toBe(false);
  });
});
```

- [ ] **Step 2: Run the test to verify it fails**

```powershell
npm test -- permissions.test.ts
```
Expected: FAIL — "Cannot find module './permissions'".

- [ ] **Step 3: Implement `permissions.ts`**

```ts
import { ICertificate } from '../models/ICertificate';

export function canModify(item: ICertificate, currentUserId: number): boolean {
  const isOwner = item.owner !== undefined && item.owner.id === currentUserId;
  const isCreator = item.authorId === currentUserId;
  return isOwner || isCreator;
}
```

- [ ] **Step 4: Run the test to verify it passes**

```powershell
npm test -- permissions.test.ts
```
Expected: PASS.

- [ ] **Step 5: Commit**

```powershell
git add src/webparts/certificatesCalendar/utils/permissions.ts src/webparts/certificatesCalendar/utils/permissions.test.ts
git commit -m "Add canModify permission utility with tests"
```

---

### Task 7: CertificateService (data layer)

**Files:**
- Create: `src/webparts/certificatesCalendar/services/CertificateService.ts`
- Test: `src/webparts/certificatesCalendar/services/CertificateService.test.ts`

**Interfaces:**
- Consumes: `FIELDS`, `LIST_SERVER_RELATIVE_URL`, `ICertificate`, `ICertificateInput`.
- Produces: class `CertificateService` with
  `constructor(context: WebPartContext)`,
  `getCurrentUserId(): Promise<number>`,
  `getAll(): Promise<ICertificate[]>`,
  `getDepartments(): Promise<IDepartmentOption[]>`,
  `getSections(): Promise<ISectionOption[]>`,
  `create(input: ICertificateInput): Promise<void>`,
  `update(id: number, input: ICertificateInput): Promise<void>`,
  `delete(id: number): Promise<void>`, plus the exported pure functions `parseSectionName(combined)`, `mapItemToCertificate(raw): ICertificate`, and `mapInputToPayload(input): Record<string, unknown>`.

- [ ] **Step 1: Write the failing test for the pure mappers**

The mappers are pure and testable without SharePoint. Test them directly.

```ts
import { mapItemToCertificate, mapInputToPayload, parseSectionName } from './CertificateService';
import { FIELDS } from '../models/fields';

describe('parseSectionName', () => {
  it('splits on the FIRST " - " into department and section', () => {
    expect(parseSectionName('Supply Chain - Procurement')).toEqual({ departmentName: 'Supply Chain', section: 'Procurement' });
  });
  it('keeps later dashes inside the section part', () => {
    expect(parseSectionName('Industrial - Health, Safety and Environment')).toEqual({ departmentName: 'Industrial', section: 'Health, Safety and Environment' });
  });
  it('handles department names that themselves contain no separator', () => {
    expect(parseSectionName('Financial & IT - IT')).toEqual({ departmentName: 'Financial & IT', section: 'IT' });
  });
  it('returns whole string as department and empty section when no separator', () => {
    expect(parseSectionName('Executive')).toEqual({ departmentName: 'Executive', section: '' });
  });
});

describe('mapItemToCertificate', () => {
  it('maps raw PnP item (with expanded person/lookups) to ICertificate', () => {
    const raw: any = {
      Id: 12,
      [FIELDS.certificateName]: 'ISO 9001',
      [FIELDS.documentRef]: 'DOC-1',
      [FIELDS.owner]: { Id: 5, Title: 'Alice', EMail: 'alice@x' },
      [FIELDS.cc]: [{ Id: 6, Title: 'Bob', EMail: 'bob@x' }],
      [FIELDS.expiryDate]: '2026-12-31T00:00:00Z',
      [FIELDS.createdDate]: '2026-01-01T00:00:00Z',
      [FIELDS.department]: { Id: 3, Title: 'Supply Chain' },
      [FIELDS.section]: { Id: 8, Title: 'Supply Chain - Procurement' },
      [FIELDS.description]: 'desc',
      AuthorId: 9
    };
    const c = mapItemToCertificate(raw);
    expect(c.id).toBe(12);
    expect(c.certificateName).toBe('ISO 9001');
    expect(c.owner).toEqual({ id: 5, title: 'Alice', email: 'alice@x' });
    expect(c.cc).toEqual([{ id: 6, title: 'Bob', email: 'bob@x' }]);
    expect(c.department).toEqual({ id: 3, title: 'Supply Chain' });
    expect(c.section).toEqual({ id: 8, title: 'Supply Chain - Procurement' });
    expect(c.expiryDate instanceof Date).toBe(true);
    expect(c.authorId).toBe(9);
  });

  it('tolerates missing optional person/lookup values', () => {
    const raw: any = {
      Id: 1, [FIELDS.certificateName]: 'x', [FIELDS.documentRef]: 'd',
      [FIELDS.owner]: null, [FIELDS.cc]: null,
      [FIELDS.expiryDate]: null, [FIELDS.createdDate]: null,
      [FIELDS.department]: null, [FIELDS.section]: null, [FIELDS.description]: null, AuthorId: 2
    };
    const c = mapItemToCertificate(raw);
    expect(c.owner).toBeUndefined();
    expect(c.cc).toEqual([]);
    expect(c.expiryDate).toBeUndefined();
    expect(c.department).toBeUndefined();
    expect(c.section).toBeUndefined();
    expect(c.description).toBe('');
  });
});

describe('mapInputToPayload', () => {
  it('writes person via <field>Id, multi via <field>Id: {results}, lookups via <field>Id', () => {
    const payload = mapInputToPayload({
      certificateName: 'ISO', documentRef: 'DOC-1',
      ownerId: 5, ccIds: [6, 7], expiryDate: new Date(Date.UTC(2026, 11, 31)),
      createdDate: new Date(Date.UTC(2026, 0, 1)), departmentId: 3, sectionId: 8, description: 'd'
    });
    expect(payload[FIELDS.certificateName]).toBe('ISO');
    expect(payload[`${FIELDS.owner}Id`]).toBe(5);
    expect(payload[`${FIELDS.cc}Id`]).toEqual({ results: [6, 7] });
    expect(payload[`${FIELDS.department}Id`]).toBe(3);
    expect(payload[`${FIELDS.section}Id`]).toBe(8);
    expect(typeof payload[FIELDS.expiryDate]).toBe('string'); // ISO string
  });

  it('omits person/lookup ids when undefined', () => {
    const payload = mapInputToPayload({
      certificateName: 'ISO', documentRef: 'DOC-1',
      ownerId: undefined, ccIds: [], expiryDate: undefined,
      createdDate: undefined, departmentId: undefined, sectionId: undefined, description: ''
    });
    expect(`${FIELDS.owner}Id` in payload).toBe(false);
    expect(payload[`${FIELDS.cc}Id`]).toEqual({ results: [] });
    expect(`${FIELDS.department}Id` in payload).toBe(false);
    expect(`${FIELDS.section}Id` in payload).toBe(false);
  });
});
```

- [ ] **Step 2: Run the test to verify it fails**

```powershell
npm test -- CertificateService.test.ts
```
Expected: FAIL — "Cannot find module './CertificateService'".

- [ ] **Step 3: Implement `CertificateService.ts`**

```ts
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { spfi, SPFI, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/site-users/web';
import {
  FIELDS, LIST_SERVER_RELATIVE_URL,
  DEPARTMENTS_LIST_TITLE, SECTIONS_LIST_TITLE,
  DEPARTMENT_NAME_FIELD, SECTION_NAME_FIELD, DEPT_SECTION_SEPARATOR
} from '../models/fields';
import { ICertificate, ICertificateInput, IDepartmentOption, ISectionOption } from '../models/ICertificate';

function toPerson(raw: any): ICertificate['owner'] {
  if (!raw || raw.Id === undefined || raw.Id === null) { return undefined; }
  return { id: raw.Id, title: raw.Title ?? '', email: raw.EMail ?? '' };
}
function toLookup(raw: any): ICertificate['department'] {
  if (!raw || raw.Id === undefined || raw.Id === null) { return undefined; }
  return { id: raw.Id, title: raw.Title ?? '' };
}
function toDate(raw: any): Date | undefined {
  return raw ? new Date(raw) : undefined;
}

// Pure: split a combined "Department - Section" on the FIRST separator.
export function parseSectionName(combined: string): { departmentName: string; section: string } {
  const idx = combined.indexOf(DEPT_SECTION_SEPARATOR);
  if (idx < 0) { return { departmentName: combined.trim(), section: '' }; }
  return {
    departmentName: combined.slice(0, idx).trim(),
    section: combined.slice(idx + DEPT_SECTION_SEPARATOR.length).trim()
  };
}

export function mapItemToCertificate(raw: any): ICertificate {
  const ccRaw: any[] = Array.isArray(raw[FIELDS.cc]) ? raw[FIELDS.cc] : [];
  return {
    id: raw.Id,
    certificateName: raw[FIELDS.certificateName] ?? '',
    documentRef: raw[FIELDS.documentRef] ?? '',
    owner: toPerson(raw[FIELDS.owner]),
    cc: ccRaw.map(p => ({ id: p.Id, title: p.Title ?? '', email: p.EMail ?? '' })),
    expiryDate: toDate(raw[FIELDS.expiryDate]),
    createdDate: toDate(raw[FIELDS.createdDate]),
    department: toLookup(raw[FIELDS.department]),
    section: toLookup(raw[FIELDS.section]),
    description: raw[FIELDS.description] ?? '',
    authorId: raw.AuthorId
  };
}

export function mapInputToPayload(input: ICertificateInput): Record<string, unknown> {
  const payload: Record<string, unknown> = {
    [FIELDS.certificateName]: input.certificateName,
    [FIELDS.documentRef]: input.documentRef,
    [FIELDS.description]: input.description,
    [`${FIELDS.cc}Id`]: { results: input.ccIds }
  };
  if (input.ownerId !== undefined) { payload[`${FIELDS.owner}Id`] = input.ownerId; }
  if (input.departmentId !== undefined) { payload[`${FIELDS.department}Id`] = input.departmentId; }
  if (input.sectionId !== undefined) { payload[`${FIELDS.section}Id`] = input.sectionId; }
  if (input.expiryDate) { payload[FIELDS.expiryDate] = input.expiryDate.toISOString(); }
  if (input.createdDate) { payload[FIELDS.createdDate] = input.createdDate.toISOString(); }
  return payload;
}

export class CertificateService {
  private sp: SPFI;
  constructor(context: WebPartContext) {
    this.sp = spfi().using(SPFx(context));
  }
  private list() {
    return this.sp.web.getList(LIST_SERVER_RELATIVE_URL);
  }
  public async getCurrentUserId(): Promise<number> {
    const u = await this.sp.web.currentUser();
    return u.Id;
  }
  public async getAll(): Promise<ICertificate[]> {
    const items = await this.list().items
      .select(
        'Id', 'AuthorId',
        FIELDS.certificateName, FIELDS.documentRef, FIELDS.expiryDate, FIELDS.createdDate, FIELDS.description,
        `${FIELDS.owner}/Id`, `${FIELDS.owner}/Title`, `${FIELDS.owner}/EMail`,
        `${FIELDS.cc}/Id`, `${FIELDS.cc}/Title`, `${FIELDS.cc}/EMail`,
        `${FIELDS.department}/Id`, `${FIELDS.department}/Title`,
        `${FIELDS.section}/Id`, `${FIELDS.section}/Title`
      )
      .expand(FIELDS.owner, FIELDS.cc, FIELDS.department, FIELDS.section)
      .top(4999)();
    return items.map(mapItemToCertificate);
  }
  // Cascading source #1: all departments (id + DepartmentName).
  public async getDepartments(): Promise<IDepartmentOption[]> {
    const src = await this.sp.web.lists.getByTitle(DEPARTMENTS_LIST_TITLE).items
      .select('Id', DEPARTMENT_NAME_FIELD).top(4999)();
    return src
      .map((i: any) => ({ id: i.Id, name: (i[DEPARTMENT_NAME_FIELD] ?? '').toString().trim() }))
      .filter(d => d.name.length > 0)
      .sort((a, b) => a.name.localeCompare(b.name));
  }
  // Cascading source #2: all sections, parsed from the combined SectionName.
  public async getSections(): Promise<ISectionOption[]> {
    const src = await this.sp.web.lists.getByTitle(SECTIONS_LIST_TITLE).items
      .select('Id', SECTION_NAME_FIELD).top(4999)();
    return src.map((i: any) => {
      const combined = (i[SECTION_NAME_FIELD] ?? '').toString().trim();
      const parsed = parseSectionName(combined);
      return { id: i.Id, combined, departmentName: parsed.departmentName, section: parsed.section };
    });
  }
  public async create(input: ICertificateInput): Promise<void> {
    await this.list().items.add(mapInputToPayload(input));
  }
  public async update(id: number, input: ICertificateInput): Promise<void> {
    await this.list().items.getById(id).update(mapInputToPayload(input));
  }
  public async delete(id: number): Promise<void> {
    await this.list().items.getById(id).delete();
  }
}
```
> Section filtering (which sections belong to the selected department) happens in the
> form using `ISectionOption.departmentName === selectedDepartmentName`; the service
> returns the full parsed set once.

- [ ] **Step 4: Run the test to verify it passes**

```powershell
npm test -- CertificateService.test.ts
```
Expected: PASS (mapper tests green; the class methods are exercised manually in Task 12).

- [ ] **Step 5: Commit**

```powershell
git add src/webparts/certificatesCalendar/services
git commit -m "Add CertificateService with tested pure mappers"
```

---

### Task 8: Root component shell + view toggle + data load

**Files:**
- Modify: `src/webparts/certificatesCalendar/CertificatesCalendarWebPart.ts` (pass `context`, set heading)
- Modify: `src/webparts/certificatesCalendar/components/CertificatesCalendar.tsx`
- Modify: `src/webparts/certificatesCalendar/components/ICertificatesCalendarProps.ts`
- Modify: `src/webparts/certificatesCalendar/components/CertificatesCalendar.module.scss`

**Interfaces:**
- Consumes: `CertificateService`, `ICertificate`, `canModify`.
- Produces: root component holding `items`, `currentUserId`, `view`, `loading`, `error`, and handlers `reload()`, `openAdd()`, `openEdit(item)`, `requestDelete(item)` — passed down to views/forms in later tasks. Renders heading "Licenses and Certifications Calendar", a Fluent `Pivot` (Calendar | Table), an "Add certificate" button, `Spinner` while loading, and a `MessageBar` on error.

- [ ] **Step 1: Update `ICertificatesCalendarProps.ts`**

```ts
import { WebPartContext } from '@microsoft/sp-webpart-base';
export interface ICertificatesCalendarProps {
  context: WebPartContext;
}
```

- [ ] **Step 2: Pass context from the web part** — in `CertificatesCalendarWebPart.ts` `render()`, build the element with `{ context: this.context }` and remove unused default props. Confirm the web part `title` display text used by the page is "Licenses and Certifications Calendar" (set the manifest `preconfiguredEntries[0].title.default` and `properties.description` accordingly).

- [ ] **Step 3: Implement the root component**

```tsx
import * as React from 'react';
import styles from './CertificatesCalendar.module.scss';
import { ICertificatesCalendarProps } from './ICertificatesCalendarProps';
import { Pivot, PivotItem } from '@fluentui/react/lib/Pivot';
import { PrimaryButton } from '@fluentui/react/lib/Button';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { CertificateService } from '../services/CertificateService';
import { ICertificate } from '../models/ICertificate';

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
    } catch (e) {
      setError('Could not load certificates. Please refresh and try again.');
    } finally {
      setLoading(false);
    }
  }, [service]);

  React.useEffect(() => { void reload(); }, [reload]);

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
          : <div className={styles.viewHost}>{/* views wired in Tasks 9 & 10 */}</div>}
    </div>
  );
};
```

- [ ] **Step 4: Add minimal styles** to `CertificatesCalendar.module.scss`:

```scss
.certificatesCalendar { .header { display:flex; align-items:center; justify-content:space-between; margin-bottom:8px; }
  .title { margin:0; font-weight:600; } .viewHost { margin-top:12px; } }
```

- [ ] **Step 5: Verify it builds**

```powershell
gulp bundle
```
Expected: "Finished 'bundle'" with no TypeScript errors.

- [ ] **Step 6: Commit**

```powershell
git add -A
git commit -m "Add root shell: heading, view toggle, data load, loading/empty/error states"
```

---

### Task 9: Table view with colored days-left badge and row actions

**Files:**
- Create: `src/webparts/certificatesCalendar/components/views/TableView.tsx`
- Modify: `src/webparts/certificatesCalendar/components/CertificatesCalendar.tsx` (render TableView when `view === 'table'`)

**Interfaces:**
- Consumes: `ICertificate`, `canModify`, `getExpiryTier`, `TIER_COLORS`, `daysUntil`.
- Produces: `TableView` props `{ items, currentUserId, onEdit(item), onDelete(item) }`.

- [ ] **Step 1: Implement `TableView.tsx`**

```tsx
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
```

- [ ] **Step 2: Render it from the root** — in `CertificatesCalendar.tsx`, inside `viewHost`, add `view === 'table'` branch: `<TableView items={items} currentUserId={currentUserId} onEdit={openEdit} onDelete={requestDelete} />`. Add placeholder handlers `openEdit`/`requestDelete` (wired fully in Task 11).

- [ ] **Step 3: Verify build**

```powershell
gulp bundle
```
Expected: no errors.

- [ ] **Step 4: Commit**

```powershell
git add -A
git commit -m "Add table view with colored days-left badge and permission-gated actions"
```

---

### Task 10: Calendar view with colored events

**Files:**
- Create: `src/webparts/certificatesCalendar/components/views/CalendarView.tsx`
- Modify: `src/webparts/certificatesCalendar/components/CertificatesCalendar.tsx` (render when `view === 'calendar'`)
- Modify: `config/config.json` if needed for CSS bundling (react-big-calendar CSS import).

**Interfaces:**
- Consumes: `ICertificate`, `getExpiryTier`, `TIER_COLORS`, `canModify`.
- Produces: `CalendarView` props `{ items, currentUserId, onSelectEvent(item) }`.

- [ ] **Step 1: Implement `CalendarView.tsx`**

```tsx
import * as React from 'react';
import { Calendar, dateFnsLocalizer, Event as RbcEvent } from 'react-big-calendar';
import format from 'date-fns/format';
import parse from 'date-fns/parse';
import startOfWeek from 'date-fns/startOfWeek';
import getDay from 'date-fns/getDay';
import enUS from 'date-fns/locale/en-US';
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
```

- [ ] **Step 2: Render it from the root** — in `CertificatesCalendar.tsx`, `view === 'calendar'` branch: `<CalendarView items={items} currentUserId={currentUserId} onSelectEvent={openEdit} />`.

- [ ] **Step 3: Verify build** (confirm the react-big-calendar CSS import compiles under the SPFx gulp pipeline)

```powershell
gulp bundle
```
Expected: no errors. If the `.css` import raises a bundler warning, it is non-fatal; confirm the bundle still completes.

- [ ] **Step 4: Commit**

```powershell
git add -A
git commit -m "Add calendar view (react-big-calendar) with expiry-colored events"
```

---

### Task 11: Add/Edit form panel, delete dialog, and full CRUD wiring

**Files:**
- Create: `src/webparts/certificatesCalendar/components/forms/CertificateFormPanel.tsx`
- Create: `src/webparts/certificatesCalendar/components/forms/DeleteConfirmDialog.tsx`
- Modify: `src/webparts/certificatesCalendar/components/CertificatesCalendar.tsx` (state + handlers)

**Interfaces:**
- Consumes: `CertificateService`, `ICertificate`, `ICertificateInput`, `IDepartmentOption`, `ISectionOption`, `PeoplePicker`.
- Produces: `CertificateFormPanel` props `{ isOpen, mode, initial?, departments, sections, context, onSave(input), onDismiss, saving, saveError }`; `DeleteConfirmDialog` props `{ hidden, item?, onConfirm, onCancel, deleting }`.

- [ ] **Step 1: Implement `DeleteConfirmDialog.tsx`**

```tsx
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
      subText: p.item ? `Delete “${p.item.certificateName}”? This cannot be undone.` : '' }}>
    <DialogFooter>
      <PrimaryButton text={p.deleting ? 'Deleting…' : 'Delete'} onClick={p.onConfirm} disabled={p.deleting} />
      <DefaultButton text="Cancel" onClick={p.onCancel} disabled={p.deleting} />
    </DialogFooter>
  </Dialog>
);
```

- [ ] **Step 2: Implement `CertificateFormPanel.tsx`** (all 8 fields, required validation, people pickers, lookup dropdown)

```tsx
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
    () => p.departments.find(d => d.id === deptId)?.name,
    [p.departments, deptId]);

  const deptOptions: IDropdownOption[] = p.departments.map(d => ({ key: d.id, text: d.name }));
  const sectionOptions: IDropdownOption[] = React.useMemo(() =>
    p.sections
      .filter(s => selectedDeptName !== undefined && s.departmentName === selectedDeptName)
      .map(s => ({ key: s.id, text: s.section || s.combined })),
    [p.sections, selectedDeptName]);

  const onDeptChange = (id: number | undefined): void => {
    setDeptId(id);
    // Reset section unless the current section still belongs to the newly chosen department.
    const stillValid = p.sections.some(s => s.id === sectionId && s.departmentName === p.departments.find(d => d.id === id)?.name);
    if (!stillValid) { setSectionId(undefined); }
  };

  const requiredMissing = !name.trim() || !docRef.trim() || ownerId === undefined
    || !expiry || !created || deptId === undefined || sectionId === undefined;

  const submit = (): void => {
    p.onSave({ certificateName: name.trim(), documentRef: docRef.trim(), ownerId, ccIds,
      expiryDate: expiry, createdDate: created, departmentId: deptId, sectionId, description });
  };

  return (
    <Panel isOpen={p.isOpen} onDismiss={p.onDismiss} type={PanelType.medium}
      headerText={p.mode === 'add' ? 'Add certificate' : 'Edit certificate'}
      onRenderFooterContent={() => (
        <div>
          <PrimaryButton text={p.saving ? 'Saving…' : 'Save'} onClick={submit} disabled={requiredMissing || p.saving} styles={{ root: { marginRight: 8 } }} />
          <DefaultButton text="Cancel" onClick={p.onDismiss} disabled={p.saving} />
        </div>
      )} isFooterAtBottom>
      {p.saveError && <MessageBar messageBarType={MessageBarType.error}>{p.saveError}</MessageBar>}
      <TextField label="Certificate name" required value={name} onChange={(_, v) => setName(v ?? '')} />
      <TextField label="Document Reference Number" required value={docRef} onChange={(_, v) => setDocRef(v ?? '')} />
      <PeoplePicker context={p.context as any} titleText="Owner" required personSelectionLimit={1}
        principalTypes={[PrincipalType.User]} ensureUser
        defaultSelectedUsers={p.initial?.owner?.email ? [p.initial.owner.email] : []}
        onChange={(items) => setOwnerId((items && items[0] && (items[0] as any).id) ? Number((items[0] as any).id) : undefined)} />
      <PeoplePicker context={p.context as any} titleText="CC" personSelectionLimit={10}
        principalTypes={[PrincipalType.User]} ensureUser
        defaultSelectedUsers={p.initial?.cc.map(c => c.email) ?? []}
        onChange={(items) => setCcIds((items ?? []).map(i => Number((i as any).id)).filter(n => !isNaN(n)))} />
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
```
> Note: PeoplePicker returns `id` only after `ensureUser` resolves the login to a site-user id. Confirm the returned `id` is the numeric site-user id during Task 12; if it returns a login string, resolve it via `sp.web.ensureUser(loginName)` in the service before save.

- [ ] **Step 3: Wire state and handlers into the root** `CertificatesCalendar.tsx`:

Add state: `panelOpen`, `panelMode`, `editing?: ICertificate`, `departments: IDepartmentOption[]`, `sections: ISectionOption[]`, `saving`, `saveError`, `deleteHidden`, `deleteTarget?`, `deleting`. In `reload()`, also load the cascade sources alongside the items (extend the existing `Promise.all` to include `service.getDepartments()` and `service.getSections()`, then `setDepartments(...)`/`setSections(...)`). Pass `departments={departments}` and `sections={sections}` to `<CertificateFormPanel />`. Implement:
```tsx
const openAdd = () => { setEditing(undefined); setPanelMode('add'); setSaveError(undefined); setPanelOpen(true); };
const openEdit = (item: ICertificate) => { setEditing(item); setPanelMode('edit'); setSaveError(undefined); setPanelOpen(true); };
const requestDelete = (item: ICertificate) => { setDeleteTarget(item); setDeleteHidden(false); };
const handleSave = async (input: ICertificateInput) => {
  setSaving(true); setSaveError(undefined);
  try {
    if (panelMode === 'add') { await service.create(input); }
    else if (editing) { await service.update(editing.id, input); }
    setPanelOpen(false); await reload();
  } catch { setSaveError('Could not save. Please try again.'); }
  finally { setSaving(false); }
};
const confirmDelete = async () => {
  if (!deleteTarget) { return; }
  setDeleting(true);
  try { await service.delete(deleteTarget.id); setDeleteHidden(true); await reload(); }
  catch { setError('Could not delete. Please try again.'); }
  finally { setDeleting(false); }
};
```
Wire the "Add certificate" button `onClick={openAdd}`, and render `<CertificateFormPanel .../>` and `<DeleteConfirmDialog .../>` at the end of the root JSX.

- [ ] **Step 4: Verify build**

```powershell
gulp bundle
```
Expected: no errors.

- [ ] **Step 5: Run all unit tests**

```powershell
npm test
```
Expected: all suites (expiry, permissions, CertificateService mappers) PASS.

- [ ] **Step 6: Commit**

```powershell
git add -A
git commit -m "Add certificate form panel, delete dialog, and full CRUD wiring"
```

---

### Task 12: Runtime verification in the hosted workbench

**Files:** none (verification only). Record results in `docs/superpowers/notes/verification.md`.

- [ ] **Step 1: Serve against the hosted workbench**

```powershell
gulp serve --nobrowser
```
Then open: `https://citycementcompany.sharepoint.com/sites/DigitalHUBSupportSite/_layouts/15/workbench.aspx` and add the "CertificatesCalendar" web part.

- [ ] **Step 2: Verify read + views** — certificates load; Calendar tab shows events on their ExpiryDate with correct tier colors; Table tab shows rows with the colored Days-left badge and search filters by name/ref.

- [ ] **Step 3: Verify permission gating** — signed in as a non-owner/non-creator, Edit/Delete are hidden; as owner or creator they appear.

- [ ] **Step 4: Verify create** — Add certificate, fill the 6 required fields (Save stays disabled until all valid), save; the item appears in the list and both views. Confirm Owner/CC people and Department lookup persisted correctly (this validates the PeoplePicker `id` assumption in Task 11).

- [ ] **Step 5: Verify edit + delete** — edit a value and confirm persistence; delete via the dialog and confirm removal. Confirm ExpiryDate lands on the correct calendar day (UTC/local off-by-one check).

- [ ] **Step 6: Record results and commit**

```powershell
git add docs/superpowers/notes/verification.md
git commit -m "Record hosted-workbench verification results"
```

---

### Task 13: Package for deployment

**Files:**
- Modify: `config/package-solution.json` (solution/version, `skipFeatureDeployment` as desired)

**Interfaces:**
- Produces: a `.sppkg` in `sharepoint/solution/` ready for the App Catalog.

- [ ] **Step 1: Set solution metadata** — in `config/package-solution.json`, confirm `solution.name` "Licenses and Certifications Calendar", a sensible `version`, and `isDomainIsolated: false`.

- [ ] **Step 2: Build the production package**

```powershell
gulp bundle --ship
gulp package-solution --ship
```
Expected: `sharepoint/solution/licenses-certifications-calendar.sppkg` produced.

- [ ] **Step 3: Commit**

```powershell
git add -A
git commit -m "Produce production package (sppkg) for App Catalog deployment"
```

> Deployment to the App Catalog / adding the app to the site is a manual SharePoint admin step performed by the user; document the sppkg path in the PR description.

---

## Self-Review

**Spec coverage:**
- Both views + toggle → Tasks 8/9/10. ✔
- 9 fields with 7 required + validation → Task 11. ✔
- Department/Section cascading (two lookups → CC Departments1 / CC Sections, split SectionName on first " - ", section dropdown filtered by chosen department, deprecated combined column not written) → Tasks 3, 4, 7 (`getDepartments`/`getSections`/`parseSectionName`), 11 (cascading UI). ✔
- Owner-or-creator edit/delete gating → Tasks 6, 9, 11, verified 12. ✔
- Days-to-expiry 4-tier colors (table badge + calendar events) → Tasks 5, 9, 10. ✔
- List referenced by URL, internal names verified → Tasks 3, 4, 7. ✔
- Dropped columns never referenced → confirmed across models/service. ✔
- Error/loading/empty states → Task 8; save/delete errors → Task 11. ✔
- Unit tests for service mappers, permission logic, tier calc → Tasks 5, 6, 7. ✔
- Manual workbench verification → Task 12. ✔

**Placeholder scan:** `fields.ts` values and `getDepartmentOptions` source list are explicitly flagged to be replaced from Task 3 output — intentional, not a hidden TODO. No other placeholders.

**Type consistency:** `ICertificate`/`ICertificateInput`/`IPersonRef`/`ILookupRef` used identically across service, views, and forms; `getExpiryTier`/`daysUntil`/`TIER_COLORS` signatures match their usage in Tasks 9/10; `canModify(item, userId)` matches Tasks 9/11.
