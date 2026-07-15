# Design: Licenses & Certifications Calendar Web Part

**Date:** 2026-07-15
**Status:** Approved (brainstorm complete)
**Type:** SPFx client-side web part, React + TypeScript, SharePoint Online

## 1. Purpose

A SharePoint Framework (SPFx) web part that lets users **add, edit, and delete**
items in the "Licenses and Certifications Calendar" list (a certificate/license
expiry tracking list). Users can view the data as either a **calendar** (plotted by
expiry date) or a **table**, and switch between them with a toggle.

## 2. Target list

- **Display name:** Licenses and Certifications Calendar (renamed).
- **URL (unchanged by rename):**
  `https://citycementcompany.sharepoint.com/sites/DigitalHUBSupportSite/Lists/Global%20Calendar/AllItems.aspx`
- **Site:** `/sites/DigitalHUBSupportSite`
- **Reference strategy:** the web part references the list by its **stable
  server-relative URL (`Lists/Global Calendar`) or GUID**, never the display name,
  so a rename cannot break it. The list identity is hard-coded (not configurable in
  the property pane) — this web part serves this one list only.

### Internal column names caveat
SharePoint display names differ from internal names (spaces become `_x0020_`, and
renamed columns keep their original internal name). **The first implementation task
is to query `/_api/web/lists/getByTitle(...)/fields` (or via PnPjs) to confirm the
exact internal names** before wiring the data service. Do not guess them.

## 3. Fields

| Field (display) | Type | In form? | Required |
|---|---|---|---|
| CertificateName | Single line of text | Yes | **Required** |
| Document Reference Number | Single line of text | Yes | **Required** |
| Owner | Person or Group (single) | Yes | **Required** |
| ExpiryDate | Date and Time | Yes | **Required** |
| CreatedDate | Date and Time | Yes | **Required** |
| Department - Section | Lookup | Yes | **Required** |
| CC | Person or Group (multiple) | Yes | Optional |
| Description | Multiple lines of text | Yes | Optional |

**Explicitly out of scope** (removed from the web part entirely — no form field, no
display): `EnvironmentType` (Choice), `DaysLeft` (Calculated), `Total days left`
(Number).

The Save button stays disabled until all six required fields are valid; each shows an
inline error when empty.

## 4. Tech stack

- **Framework:** React + TypeScript (SPFx).
- **UI:** Fluent UI React (Office UI Fabric) — matches SharePoint's native look.
- **Calendar:** `react-big-calendar` (month/week/day views).
- **Data access:** PnPjs (`@pnp/sp`), scoped to the SPFx page context.
- **People picker:** `PeoplePicker` from `@pnp/spfx-controls-react` for Owner (single)
  and CC (multiple).

## 5. Architecture & components

- **`GlobalCalendar` (root component)** — loads data via `CertificateService`, holds
  view/state, renders the heading "Licenses and Certifications Calendar", the
  view toggle, and the always-visible **Add certificate** button.
- **View toggle** — Fluent UI Pivot/toggle: **Calendar** | **Table**.
- **`CalendarView`** — `react-big-calendar`; each certificate is an event positioned
  by **ExpiryDate**, labeled with CertificateName, colored by the expiry color scheme
  (§7). Clicking an event opens the form panel (edit) if permitted, else read-only
  detail.
- **`TableView`** — Fluent UI `DetailsList`: columns CertificateName, Document Ref #,
  Owner, Department - Section, ExpiryDate, and a colored **Days left** badge (§7).
  Sortable; a search box filters by CertificateName / Document Reference Number. Each
  row has an actions menu (Edit / Delete) shown only when permitted.
- **`CertificateFormPanel`** — Fluent UI `Panel` (slide-out) used for both Add and
  Edit. Contains all 8 fields: text inputs, date pickers, PeoplePickers (Owner single,
  CC multiple), lookup dropdown for Department - Section (options loaded from the
  lookup source list), multiline Description. Inline validation on the 6 required
  fields; Save disabled until valid.
- **`DeleteConfirmDialog`** — Fluent UI `Dialog` confirming before delete.
- **`CertificateService`** — the only module that talks to SharePoint (wraps PnPjs).
  Exposes `getAll()`, `create()`, `update()`, `delete()`, plus loading the Department
  lookup options. Owns field mapping between the UI model and SharePoint internal
  field names.

## 6. Permission model

- **Add:** any authenticated site user. The Add button is always visible.
- **Edit / Delete:** allowed only when
  `canModify = (currentUser is the item's Owner) OR (currentUser is the item's Created By/Author)`.
  Edit and Delete controls (table row menu + calendar event actions) are rendered only
  when `canModify` is true; otherwise the item is read-only for that user.
- This is a **UX guard**. SharePoint list permissions remain the authoritative
  backstop — the web part does not grant access beyond what SharePoint allows.
- The current user's identity comes from the SPFx page context; each item's Owner and
  Author are compared by user id/login.

## 7. Days-to-expiry color indicator

Computed on the fly at render time as `daysLeft = ExpiryDate − today` (no stored
column involved). Four tiers:

| Condition | Tier | Color |
|---|---|---|
| ExpiryDate is in the past | Expired | ⚫ grey/dark |
| 0–30 days left | Critical | 🔴 red |
| 31–90 days left | Warning | 🟠 amber |
| more than 90 days left | Healthy | 🟢 green |

Applied to **both** the table's "Days left" badge and the calendar event background
color.

## 8. Error handling & edge cases

- All service calls are wrapped; failures surface a Fluent UI `MessageBar` (e.g.
  "Couldn't save — please try again") instead of failing silently.
- Loading state uses a Fluent UI `Spinner`.
- Empty list shows a friendly "No certificates yet" message.
- Lookup/option-load failures are handled independently so the form still opens.
- **Date handling** accounts for SharePoint storing dates in UTC vs. local time, so an
  item lands on the correct calendar day and the days-left math is not off by one.

## 9. Testing

- **Unit tests (Jest, mocked PnPjs):**
  - `CertificateService` — CRUD payload shaping and field mapping (person/lookup fields
    are the error-prone parts).
  - `canModify` permission logic.
  - Days-left tier calculation (boundary cases: 0, 30, 31, 90, 91 days, and past dates).
- **Manual verification:** SPFx local workbench and the **hosted workbench** on
  `/sites/DigitalHUBSupportSite` against the real list — people and lookup fields can't
  be fully validated with mocks.

## 10. Out of scope (YAGNI)

- Email reminders / expiry notifications (this web part is CRUD + views only).
- Recurrence, attachments, drag-to-reschedule.
- Configurable list selection in the property pane.
- The removed columns in §3.
