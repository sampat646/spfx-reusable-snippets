# 📘 SPFx Graph API — People Search Utility (No Framework)

> **Reusable utility** for SharePoint Framework (SPFx) Web Parts using **No Framework** (vanilla TypeScript + DOM).  
> No React. No Angular. Just clean SPFx + Microsoft Graph.

---

## 📁 File Structure

```
src/
├── webparts/
│   └── yourWebPart/
│       ├── YourWebPartWebPart.ts        ← Your main WebPart entry file
│       └── YourWebPartWebPart.module.scss
└── utils/
    └── graphPeopleSearch.ts             ← ✅ Reusable utility (put all Graph logic here)
```

---

## 🔐 Step 1 — Grant API Permissions

In `config/package-solution.json`, add `webApiPermissionRequests` inside the `solution` object.

```json
// config/package-solution.json
{
  "$schema": "https://developer.microsoft.com/json-schemas/spfx-build/package-solution.schema.json",
  "solution": {
    "name": "your-webpart-client-side-solution",
    "id": "your-solution-id",
    "version": "1.0.0.0",
    "includeClientSideAssets": true,

    // ✅ Add this — requests Graph permission at deploy time
    "webApiPermissionRequests": [
      {
        "resource": "Microsoft Graph",
        "scope": "User.Read.All"
      }
    ]
  }
}
```

---

## 📦 Step 2 — Interfaces & Types

```ts
// src/utils/graphPeopleSearch.ts

import { WebPartContext } from '@microsoft/sp-webpart-base';
// ☝️ WebPartContext gives us msGraphClientFactory
//    SPFx handles auth token automatically — no manual token logic needed

// ─────────────────────────────────────────────
// IUser — the shape your app works with
// ─────────────────────────────────────────────
export interface IUser {
  id: string;           // Azure AD Object ID
  displayName: string;  // e.g. "John Doe"
  email: string;        // mail OR userPrincipalName (fallback)
}

// ─────────────────────────────────────────────
// ℹ️ Full raw Graph API response (for reference)
//    Add any of these to IUser + .select() to use them
// ─────────────────────────────────────────────
/*
  {
    "id": "abc-123",
    "displayName": "John Doe",
    "givenName": "John",
    "surname": "Doe",
    "mail": "john@company.com",           ← may be null for some accounts
    "userPrincipalName": "john@company.com",
    "jobTitle": "Software Engineer",
    "mobilePhone": "1234567890",
    "officeLocation": "Bangalore",
    "department": "IT",
    "accountEnabled": true
  }

  To use extra fields:
  1. Add to IUser:        jobTitle?: string;
  2. Add to .select():    "id,displayName,mail,userPrincipalName,jobTitle"
  3. Map in getPeople():  jobTitle: user.jobTitle ?? ""
*/
```

---

## 🔍 Step 3 — `getPeople` Function

```ts
// src/utils/graphPeopleSearch.ts (continued)

/**
 * getPeople — searches Azure AD users by display name via Microsoft Graph.
 *
 * @param context - SPFx WebPartContext (authenticated Graph client lives here)
 * @param query   - Search string (minimum 3 characters required)
 * @returns       - Promise<IUser[]> — empty array on error or short query
 */
export const getPeople = async (
  context: WebPartContext,
  query: string
): Promise<IUser[]> => {

  // ✅ Guard: Graph $search needs at least 3 meaningful characters
  if (!query || query.trim().length < 3) {
    return [];
  }

  try {
    // ✅ SPFx-approved way to call Graph — no manual fetch/token needed
    // "3" refers to Graph JS SDK v3
    const client = await context.msGraphClientFactory.getClient("3");

    const response = await client
      .api(`/users?$search="displayName:${query.trim()}"`)
      // ⚠️ REQUIRED for $search — without this header Graph returns 400 Bad Request
      .header("ConsistencyLevel", "eventual")
      // ✅ Only fetch needed fields (lighter payload)
      .select("id,displayName,mail,userPrincipalName")
      // ✅ Limit to top 5 results (adjust as needed, max 999)
      .top(5)
      .get();

    // ✅ Map raw Graph response → clean IUser shape
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return response.value.map((user: any): IUser => ({
      id: user.id,
      displayName: user.displayName ?? "Unknown",
      // ℹ️ Some accounts (service/shared) have null mail — fall back to UPN
      email: user.mail ?? user.userPrincipalName ?? ""
    }));

  } catch (error) {
    // ✅ Log for debugging, return [] so UI doesn't break
    console.error("[getPeople] Graph API error:", error);
    return [];
  }
};
```

---

## ⏱️ Step 4 — `debounce` Helper

```ts
// src/utils/graphPeopleSearch.ts (continued)

/**
 * debounce — delays a function call until the user stops triggering it.
 *
 * @param func  - Function to debounce
 * @param delay - Milliseconds to wait after last call (300ms recommended)
 * @returns     - Debounced version of the function
 *
 * 🧠 Mental model:
 *   User types "J"   → 300ms timer starts
 *   User types "o"   → timer RESETS
 *   User types "h"   → timer RESETS
 *   User stops typing → 300ms passes → API called ONCE with "Joh"
 *
 *   Without debounce: 3 API calls
 *   With debounce:    1 API call ✅
 */
export function debounce<T extends (...args: Parameters<T>) => void>(
  func: T,
  delay: number
): (...args: Parameters<T>) => void {
  let timeoutId: ReturnType<typeof setTimeout>;

  return (...args: Parameters<T>): void => {
    clearTimeout(timeoutId);           // cancel previous pending call
    timeoutId = setTimeout(() => {
      func(...args);                   // fire after delay
    }, delay);
  };
}
```

---

## ⚡ Step 5 — Full Utility File (Complete, Copy-Paste Ready)

```ts
// src/utils/graphPeopleSearch.ts

import { WebPartContext } from '@microsoft/sp-webpart-base';

// ─────────────────────────────────────────────
// INTERFACES
// ─────────────────────────────────────────────

export interface IUser {
  id: string;
  displayName: string;
  email: string;
  // jobTitle?: string;      // uncomment + add to .select() to use
  // department?: string;
  // officeLocation?: string;
}

// ─────────────────────────────────────────────
// GET PEOPLE
// ─────────────────────────────────────────────

export const getPeople = async (
  context: WebPartContext,
  query: string
): Promise<IUser[]> => {
  if (!query || query.trim().length < 3) return [];

  try {
    const client = await context.msGraphClientFactory.getClient("3");

    const response = await client
      .api(`/users?$search="displayName:${query.trim()}"`)
      .header("ConsistencyLevel", "eventual")
      .select("id,displayName,mail,userPrincipalName")
      .top(5)
      .get();

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return response.value.map((user: any): IUser => ({
      id: user.id,
      displayName: user.displayName ?? "Unknown",
      email: user.mail ?? user.userPrincipalName ?? ""
    }));

  } catch (error) {
    console.error("[getPeople] Error:", error);
    return [];
  }
};

// ─────────────────────────────────────────────
// DEBOUNCE
// ─────────────────────────────────────────────

export function debounce<T extends (...args: Parameters<T>) => void>(
  func: T,
  delay: number
): (...args: Parameters<T>) => void {
  let timeoutId: ReturnType<typeof setTimeout>;
  return (...args: Parameters<T>): void => {
    clearTimeout(timeoutId);
    timeoutId = setTimeout(() => func(...args), delay);
  };
}
```

---

## 🧩 Step 6 — Usage in Your WebPart (No Framework)

This is where everything comes together.  
In `YourWebPartWebPart.ts`, use `this.domElement` to build and update the UI with vanilla DOM.

```ts
// src/webparts/yourWebPart/YourWebPartWebPart.ts

import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { getPeople, debounce, IUser } from '../../utils/graphPeopleSearch';

export default class YourWebPartWebPart extends BaseClientSideWebPart<{}> {

  // ── State ──────────────────────────────────────────────────────────────────
  private selectedUser: IUser | null = null;

  // ── Render ─────────────────────────────────────────────────────────────────
  public render(): void {
    // ✅ Build the initial HTML shell into this.domElement
    // We give each interactive element an ID so we can grab it later
    this.domElement.innerHTML = `
      <div class="people-search-wrapper">

        <label for="peopleSearchInput"><strong>Assign Task To:</strong></label>

        <input
          type="text"
          id="peopleSearchInput"
          placeholder="Search people (type 3+ characters)..."
          autocomplete="off"
          style="width:100%; padding:8px; margin-top:6px; font-size:14px; box-sizing:border-box;"
        />

        <!-- Status: shows "Searching...", errors, or "No results" -->
        <p id="peopleSearchStatus" style="color:#666; font-size:13px; margin:4px 0; min-height:18px;"></p>

        <!-- Dropdown results list -->
        <ul
          id="peopleSearchResults"
          style="list-style:none; padding:0; margin:0; border:1px solid #ddd;
                 border-radius:4px; display:none; max-height:200px; overflow-y:auto;"
        ></ul>

        <!-- Selected user display -->
        <div
          id="selectedUserDisplay"
          style="display:none; margin-top:12px; padding:10px 14px;
                 background:#f3f2f1; border-radius:4px; font-size:14px;"
        ></div>

      </div>
    `;

    // ✅ Wire up all event listeners after HTML is injected
    this._bindEvents();
  }

  // ── Bind Events ────────────────────────────────────────────────────────────
  private _bindEvents(): void {
    const input = this.domElement.querySelector<HTMLInputElement>('#peopleSearchInput');
    if (!input) return;

    // ✅ Create debounced search — defined ONCE here, not on every keypress
    // 300ms delay: good balance between responsiveness and API call count
    const debouncedSearch = debounce(async (query: string) => {
      await this._handleSearch(query);
    }, 300);

    // ✅ Listen for keyup — fires debouncedSearch on each keystroke
    input.addEventListener('keyup', () => {
      const query = input.value;

      // Clear results + status when input is cleared
      if (!query || query.trim().length < 3) {
        this._setStatus('');
        this._setResults([]);
        return;
      }

      this._setStatus('Searching...');
      debouncedSearch(query);
    });

    // ✅ Close dropdown when user clicks outside the webpart
    document.addEventListener('click', (e: MouseEvent) => {
      if (!this.domElement.contains(e.target as Node)) {
        this._setResults([]);
      }
    });
  }

  // ── Handle Search ──────────────────────────────────────────────────────────
  private async _handleSearch(query: string): Promise<void> {
    // ✅ Pass this.context — SPFx context lives on the WebPart class
    const users = await getPeople(this.context, query);

    if (users.length === 0) {
      this._setStatus('No users found. Try a different name.');
      this._setResults([]);
    } else {
      this._setStatus('');
      this._setResults(users);
    }
  }

  // ── Render Results into DOM ────────────────────────────────────────────────
  private _setResults(users: IUser[]): void {
    const list = this.domElement.querySelector<HTMLUListElement>('#peopleSearchResults');
    if (!list) return;

    if (users.length === 0) {
      list.innerHTML = '';
      list.style.display = 'none';
      return;
    }

    // ✅ Build list items and inject into DOM
    list.innerHTML = users.map(user => `
      <li
        data-id="${user.id}"
        data-name="${user.displayName}"
        data-email="${user.email}"
        style="padding:8px 12px; cursor:pointer; border-bottom:1px solid #eee;"
        onmouseover="this.style.background='#f3f2f1'"
        onmouseout="this.style.background=''"
      >
        <strong>${user.displayName}</strong><br/>
        <small style="color:#666;">${user.email}</small>
      </li>
    `).join('');

    list.style.display = 'block';

    // ✅ Attach click handler to each result item
    list.querySelectorAll<HTMLLIElement>('li').forEach(li => {
      li.addEventListener('click', () => {
        const selected: IUser = {
          id: li.dataset.id ?? '',
          displayName: li.dataset.name ?? '',
          email: li.dataset.email ?? ''
        };
        this._onUserSelected(selected);
      });
    });
  }

  // ── On User Selected ───────────────────────────────────────────────────────
  private _onUserSelected(user: IUser): void {
    // ✅ Store selection in class-level state
    this.selectedUser = user;
    console.log('[YourWebPart] User selected:', this.selectedUser);

    // Clear the input and dropdown
    const input = this.domElement.querySelector<HTMLInputElement>('#peopleSearchInput');
    if (input) input.value = '';
    this._setStatus('');
    this._setResults([]);

    // ✅ Show selected user in the display area
    const display = this.domElement.querySelector<HTMLDivElement>('#selectedUserDisplay');
    if (display) {
      display.style.display = 'block';
      display.innerHTML = `
        <strong>✅ Selected:</strong> ${user.displayName}
        <span style="color:#666;"> — ${user.email}</span>
        <button
          id="clearSelectedUser"
          style="margin-left:12px; font-size:12px; cursor:pointer;"
        >✕ Clear</button>
      `;

      // Allow clearing the selection
      const clearBtn = display.querySelector<HTMLButtonElement>('#clearSelectedUser');
      if (clearBtn) {
        clearBtn.addEventListener('click', () => {
          this.selectedUser = null;
          display.style.display = 'none';
          display.innerHTML = '';
        });
      }
    }

    // ✅ Use this.selectedUser anywhere else in the webpart
    // e.g. pass to a REST call, store in SharePoint list, etc.
  }

  // ── Set Status Text ────────────────────────────────────────────────────────
  private _setStatus(message: string): void {
    const status = this.domElement.querySelector<HTMLParagraphElement>('#peopleSearchStatus');
    if (status) status.textContent = message;
  }

  // ── SPFx Required ─────────────────────────────────────────────────────────
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
```

---

## 🔄 How Data Flows (End-to-End)

```
User types in <input>
        │
        ▼
  keyup event fires
        │
        ▼
  debouncedSearch(query)       ← waits 300ms after last keystroke
        │
        ▼
  _handleSearch(query)
        │
        ▼
  getPeople(this.context, query)  ← calls Microsoft Graph API
        │
        ▼
  Returns IUser[]
        │
        ▼
  _setResults(users)           ← builds <li> items into DOM
        │
        ▼
  User clicks a result
        │
        ▼
  _onUserSelected(user)        ← stores in this.selectedUser
        │
        ▼
  Use selectedUser anywhere    ← e.g. REST call, save to list, etc.
```

---

## ❗ Common Errors & Fixes

| Error | Cause | Fix |
|---|---|---|
| `400 Bad Request` on `/users?$search` | Missing `ConsistencyLevel: eventual` header | Add `.header("ConsistencyLevel", "eventual")` |
| `403 Forbidden` | Permission not approved by admin | Approve `User.Read.All` in SharePoint Admin → API Access |
| Results always empty | Query shorter than 3 chars | Guard: `query.trim().length < 3` |
| `msGraphClientFactory` undefined | `context` not available | Always use `this.context` in WebPart class |
| `mail` is null on some users | Service/shared accounts | Use `user.mail ?? user.userPrincipalName` |
| API fires on every keystroke | No debounce | Wrap with `debounce(fn, 300)` — define it ONCE outside the event listener |
| Dropdown stays open on click outside | No document click handler | Add `document.addEventListener('click', ...)` check in `_bindEvents` |

---

## ✅ Quick Checklist

- [ ] `User.Read.All` added to `package-solution.json`
- [ ] Package deployed and permission approved in SharePoint Admin Center
- [ ] Using `msGraphClientFactory.getClient("3")` — not manual fetch
- [ ] `ConsistencyLevel: eventual` header present
- [ ] Query guard: skip if fewer than 3 characters
- [ ] `debounce` defined ONCE (not inside the event listener)
- [ ] `mail ?? userPrincipalName` fallback for null email
- [ ] `try/catch` in `getPeople` — returns `[]` on failure
- [ ] Click-outside handler to close dropdown

---

> 💡 **Tip:** `getPeople` and `debounce` are completely isolated in `utils/graphPeopleSearch.ts`.  
> Import them into **any** No-Framework WebPart — just pass `this.context` and you're good to go.