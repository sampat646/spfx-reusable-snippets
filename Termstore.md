# 📘 SPFx Term Store Utility — SharePoint REST API

> **Reusable utility** for SharePoint Framework (SPFx) Web Parts using **No Framework** (vanilla TypeScript).
> Fetches Term Sets and Terms from the SharePoint Term Store via the modern `_api/v2.1/termStore` REST endpoint.
> No MSAL. No digest tokens. Just `credentials: "same-origin"`.

---

## 📁 File Structure

```
src/
├── webparts/
│   └── yourWebPart/
│       └── YourWebPartWebPart.ts        ← Your main WebPart entry file
└── utils/
    └── termStoreUtils.ts                ← ✅ Reusable utility (all Term Store logic here)
```

---

## 📦 Interfaces

```ts
// src/utils/termStoreUtils.ts

/** A single term (leaf node in the term store) */
export interface ITerm {
  Id: string;     // GUID — use as option key or for saving to list columns
  Name: string;   // Display label (from localizedNames[0].name)
}

/** A term set — one logical group of terms (e.g. "Departments", "Regions") */
export interface ITermSet {
  Id: string;
  Name: string;
  Terms: ITerm[];  // Populated after fetching — empty by default
}

/** Ready-to-use shape for dropdowns / select lists */
export interface IDropdownOption {
  key: string;   // Term GUID
  text: string;  // Term display name
}
```

> ℹ️ **Why these three?**
> - `ITerm` / `ITermSet` mirror the Term Store hierarchy.
> - `IDropdownOption` is the flat shape most UI components (Fluent UI, HTML `<select>`, etc.) consume directly.

---

## 🔐 No Special Permissions Needed

Unlike Graph API calls, the `_api/v2.1/termStore` endpoint uses SharePoint's **same-origin cookie auth**.
No `webApiPermissionRequests` in `package-solution.json` required.

```ts
// ✅ This is all the auth you need — SPFx handles the rest
fetch(endpoint, {
  method: "GET",
  credentials: "same-origin",       // sends SharePoint session cookie
  headers: { "Accept": "application/json" },
})
```

---

## 🔍 Internal Fetch Helpers

These are private — not exported. They handle one REST call each.

### `_fetchTermSetsByGroupId`

Fetches all Term Sets under a given Term Store Group ID.

```ts
// src/utils/termStoreUtils.ts

async function _fetchTermSetsByGroupId(
  siteUrl: string,
  groupId: string
): Promise<ITermSet[]> {

  const endpoint = `${siteUrl}/_api/v2.1/termStore/groups/${groupId}/sets`;

  const res = await fetch(endpoint, {
    method: "GET",
    credentials: "same-origin",
    headers: { "Accept": "application/json" },
  });

  if (!res.ok) throw new Error(`GetTermSets failed [${res.status}]: ${res.statusText}`);

  const data = await res.json();

  return (data?.value || []).map((ts: any) => ({
    Id: ts.id,
    Name: ts.localizedNames?.[0]?.name || ts.id,
    Terms: [],   // filled in a subsequent call
  }));
}
```

> ⚠️ `ts.localizedNames?.[0]?.name` — Term Set names are locale-aware. Index `[0]` gives the first (usually default) locale name. Falls back to the raw GUID if missing.

---

### `_fetchTermsByTermSetId`

Fetches all Terms under a given Term Set ID.

```ts
async function _fetchTermsByTermSetId(
  siteUrl: string,
  termSetId: string
): Promise<ITerm[]> {

  const endpoint = `${siteUrl}/_api/v2.1/termStore/sets/${termSetId}/terms`;

  const res = await fetch(endpoint, {
    method: "GET",
    credentials: "same-origin",
    headers: { "Accept": "application/json" },
  });

  if (!res.ok) throw new Error(`GetTerms failed [${res.status}]: ${res.statusText}`);

  const data = await res.json();

  return (data?.value || []).map((term: any) => ({
    Id: term.id,
    Name: term.labels?.[0]?.name || term.id,
  }));
}
```

> ⚠️ `term.labels?.[0]?.name` — Term labels are also locale-aware. Same pattern as term set names. Falls back to GUID if no label found.

---

## ⚡ Public API — Three Functions

### 1. `getNavDropdownsFromGroup`

**Use case:** Navigation menus, mega-menus, grouped dropdowns.
Returns the full nested structure: each Term Set = one dropdown group, each Term = one item.

```ts
/**
 * Group ID → TermSets with their Terms nested inside.
 * Each TermSet = one nav section / dropdown group.
 * Each Term    = one dropdown option.
 */
export async function getNavDropdownsFromGroup(
  siteUrl: string,
  groupTermId: string
): Promise<ITermSet[]> {

  // Step 1 — fetch all term sets under the group
  const termSets: ITermSet[] = await _fetchTermSetsByGroupId(siteUrl, groupTermId);

  // Step 2 — fetch terms for each term set in parallel
  const termSetsWithTerms: ITermSet[] = await Promise.all(
    termSets.map(async (ts) => {
      const terms = await _fetchTermsByTermSetId(siteUrl, ts.Id);
      return { ...ts, Terms: terms };
    })
  );

  return termSetsWithTerms;
}
```

**Returns:**
```json
[
  {
    "Id": "aaa-111",
    "Name": "Departments",
    "Terms": [
      { "Id": "t1", "Name": "Engineering" },
      { "Id": "t2", "Name": "Finance" }
    ]
  },
  {
    "Id": "bbb-222",
    "Name": "Regions",
    "Terms": [
      { "Id": "t3", "Name": "APAC" },
      { "Id": "t4", "Name": "EMEA" }
    ]
  }
]
```

---

### 2. `getTermSets`

**Use case:** When you only need the Term Set list first (e.g. to let users pick which Term Set to load).

```ts
/**
 * Returns all Term Sets under a Group — Terms array is empty.
 * Use when you want a two-step "pick term set → load terms" flow.
 */
export async function getTermSets(
  siteUrl: string,
  groupTermId: string
): Promise<ITermSet[]> {
  return await _fetchTermSetsByGroupId(siteUrl, groupTermId);
}
```

---

### 3. `getDropdownOptionsFromGroup`

**Use case:** A single flat dropdown that shows ALL terms from ALL term sets in a group.
Ideal for simple `<select>` or Fluent UI `Dropdown` components.

```ts
/**
 * Group ID → flat IDropdownOption[] (all terms from all term sets merged).
 * Use for a single dropdown showing every term in the group.
 */
export async function getDropdownOptionsFromGroup(
  siteUrl: string,
  groupTermId: string
): Promise<IDropdownOption[]> {

  // Step 1 — get term sets
  const termSets: ITermSet[] = await _fetchTermSetsByGroupId(siteUrl, groupTermId);

  // Step 2 — get terms from all term sets in parallel
  const termArrays: ITerm[][] = await Promise.all(
    termSets.map((ts) => _fetchTermsByTermSetId(siteUrl, ts.Id))
  );

  // Step 3 — flatten all term arrays into one list
  const allTerms: ITerm[] = termArrays.flat();

  // Step 4 — map to dropdown option shape
  return allTerms.map((term) => ({
    key: term.Id,
    text: term.Name,
  }));
}
```

**Returns:**
```json
[
  { "key": "t1", "text": "Engineering" },
  { "key": "t2", "text": "Finance" },
  { "key": "t3", "text": "APAC" },
  { "key": "t4", "text": "EMEA" }
]
```

---

## ⚡ Complete Utility File (Copy-Paste Ready)

```ts
// src/utils/termStoreUtils.ts

// ============================================================
// INTERFACES
// ============================================================

export interface ITerm {
  Id: string;
  Name: string;
}

export interface ITermSet {
  Id: string;
  Name: string;
  Terms: ITerm[];
}

export interface IDropdownOption {
  key: string;
  text: string;
}

// ============================================================
// PRIVATE HELPERS
// ============================================================

async function _fetchTermSetsByGroupId(
  siteUrl: string,
  groupId: string
): Promise<ITermSet[]> {
  const endpoint = `${siteUrl}/_api/v2.1/termStore/groups/${groupId}/sets`;

  const res = await fetch(endpoint, {
    method: "GET",
    credentials: "same-origin",
    headers: { "Accept": "application/json" },
  });

  if (!res.ok) throw new Error(`GetTermSets failed [${res.status}]: ${res.statusText}`);

  const data = await res.json();

  return (data?.value || []).map((ts: any) => ({
    Id: ts.id,
    Name: ts.localizedNames?.[0]?.name || ts.id,
    Terms: [],
  }));
}

async function _fetchTermsByTermSetId(
  siteUrl: string,
  termSetId: string
): Promise<ITerm[]> {
  const endpoint = `${siteUrl}/_api/v2.1/termStore/sets/${termSetId}/terms`;

  const res = await fetch(endpoint, {
    method: "GET",
    credentials: "same-origin",
    headers: { "Accept": "application/json" },
  });

  if (!res.ok) throw new Error(`GetTerms failed [${res.status}]: ${res.statusText}`);

  const data = await res.json();

  return (data?.value || []).map((term: any) => ({
    Id: term.id,
    Name: term.labels?.[0]?.name || term.id,
  }));
}

// ============================================================
// PUBLIC API
// ============================================================

export async function getNavDropdownsFromGroup(
  siteUrl: string,
  groupTermId: string
): Promise<ITermSet[]> {
  const termSets = await _fetchTermSetsByGroupId(siteUrl, groupTermId);
  return Promise.all(
    termSets.map(async (ts) => ({
      ...ts,
      Terms: await _fetchTermsByTermSetId(siteUrl, ts.Id),
    }))
  );
}

export async function getTermSets(
  siteUrl: string,
  groupTermId: string
): Promise<ITermSet[]> {
  return await _fetchTermSetsByGroupId(siteUrl, groupTermId);
}

export async function getDropdownOptionsFromGroup(
  siteUrl: string,
  groupTermId: string
): Promise<IDropdownOption[]> {
  const termSets = await _fetchTermSetsByGroupId(siteUrl, groupTermId);
  const termArrays = await Promise.all(
    termSets.map((ts) => _fetchTermsByTermSetId(siteUrl, ts.Id))
  );
  return termArrays.flat().map((term) => ({
    key: term.Id,
    text: term.Name,
  }));
}
```

---

## 🧩 Usage in Your WebPart

```ts
// src/webparts/yourWebPart/YourWebPartWebPart.ts

import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  getNavDropdownsFromGroup,
  getTermSets,
  getDropdownOptionsFromGroup,
  ITermSet,
  IDropdownOption,
} from '../../utils/termStoreUtils';

const SITE_URL   = "https://yourcompany.sharepoint.com/sites/yoursite";
const GROUP_ID   = "your-term-store-group-guid";

export default class YourWebPartWebPart extends BaseClientSideWebPart<{}> {

  public async render(): Promise<void> {

    // ── Option A: Full nested structure (for nav menus) ──────────────
    const navDropdowns: ITermSet[] = await getNavDropdownsFromGroup(SITE_URL, GROUP_ID);
    console.log("Nav structure:", navDropdowns);
    // navDropdowns[0].Name       → "Departments"
    // navDropdowns[0].Terms[0]   → { Id: "...", Name: "Engineering" }


    // ── Option B: Just Term Sets (for lazy loading) ──────────────────
    const termSets: ITermSet[] = await getTermSets(SITE_URL, GROUP_ID);
    console.log("Term Sets only:", termSets);
    // termSets[0].Terms → [] (empty — call _fetchTermsByTermSetId separately)


    // ── Option C: Flat dropdown options (for a single <select>) ──────
    const options: IDropdownOption[] = await getDropdownOptionsFromGroup(SITE_URL, GROUP_ID);
    console.log("Dropdown options:", options);
    // [{ key: "guid-1", text: "Engineering" }, { key: "guid-2", text: "Finance" }]
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
```

---

## 🔄 How Data Flows

```
siteUrl + groupTermId
        │
        ▼
_fetchTermSetsByGroupId()          → ITermSet[] (Terms: [])
        │
        ▼
  For each TermSet in parallel:
_fetchTermsByTermSetId(ts.Id)      → ITerm[]
        │
        ▼
  Merged back into ITermSet.Terms
        │
        ├─ getNavDropdownsFromGroup()   → ITermSet[] (nested, for nav)
        ├─ getTermSets()                → ITermSet[] (flat, Terms empty)
        └─ getDropdownOptionsFromGroup() → IDropdownOption[] (flat, for dropdowns)
```

---

## ❗ Common Errors & Fixes

| Error | Cause | Fix |
|---|---|---|
| `401 Unauthorized` | Session cookie missing or expired | Ensure `credentials: "same-origin"` is set; verify user is logged in |
| `403 Forbidden` | User lacks read access to the Term Store | Grant read access in Term Store Management → Group permissions |
| `404 Not Found` | Wrong Group ID or Term Set ID | Copy GUIDs from Term Store Management in SharePoint Admin Center |
| `Terms: []` always empty | Group ID correct but Term Sets have no terms | Add terms via Term Store Management or verify the correct Group ID |
| `Name` shows a GUID | `localizedNames` / `labels` array is empty | Check locale settings on the Term Set; fall back is intentional |
| Parallel calls failing partially | One bad Term Set ID causes `Promise.all` to reject | Wrap each inner fetch in `try/catch` and return `[]` on failure |

---

## ✅ Quick Checklist

- [ ] `siteUrl` ends without a trailing slash (e.g. `https://company.sharepoint.com/sites/mysite`)
- [ ] `groupTermId` is the GUID from **SharePoint Admin → Term Store → your group**
- [ ] `credentials: "same-origin"` is present on every fetch call
- [ ] `Accept: application/json` header is set
- [ ] Using `localizedNames?.[0]?.name` for Term Set names, `labels?.[0]?.name` for Term names
- [ ] `Promise.all` used for parallel term fetching (not sequential `await` in a loop)
- [ ] Error handling in place — at minimum `if (!res.ok) throw new Error(...)`

---

## 🔑 How to Find Your Group ID

1. Go to **SharePoint Admin Center** → **Content services** → **Term store**
2. Click your Term Group in the left panel
3. The GUID appears in the URL: `...termStoreManager.aspx#termGroupId=YOUR-GROUP-GUID-HERE`

> 💡 **Tip:** All three public functions accept the same two arguments (`siteUrl`, `groupTermId`).
> Pick the one that matches your use case — nested nav, lazy term sets, or flat dropdown — and import only what you need.