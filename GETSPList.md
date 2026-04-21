# 📋 SPFx SharePoint REST API — CRUD Operations (No Framework)

> GET · POST · PATCH · DELETE  
> Copy-paste ready. `formValues` typed. Digest fetched only where needed.

---

## 📦 Imports

```ts
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
```

---

## 🧩 Interface — Form Values

```ts
// Define your list columns here
// Key names must match the SharePoint internal column names exactly

export interface IFormValues {
  Title: string;
  // Add your columns below:
  // Description?: string;
  // Status?: string;
  // AssignedToId?: number;   // ← Lookup/Person column use "ColumnNameId"
}
```

---

## 🔑 Helper — Get Request Digest

> Digest is required for **POST, PATCH, DELETE** — not needed for GET.  
> Call `_getDigest()` inside those methods — do not cache it (it expires in ~30 min).

```ts
private async _getDigest(): Promise<string> {
  const response = await this.context.spHttpClient.post(
    `${this.context.pageContext.web.absoluteUrl}/_api/contextinfo`,
    SPHttpClient.configurations.v1,
    { headers: { 'Accept': 'application/json;odata=nometadata' } }
  );

  if (!response.ok) {
    throw new Error(`[_getDigest] Failed: ${response.status} ${response.statusText}`);
  }

  const data = await response.json();
  return data.FormDigestValue;
}
```

---

## 📥 GET — Fetch All Items

```ts
private async _getItems(): Promise<IFormValues[]> {
  try {
    const response = await this.context.spHttpClient.get(
      `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.properties.selectedList}')/items`,
      SPHttpClient.configurations.v1
    );

    if (!response.ok) {
      throw new Error(`[_getItems] Failed: ${response.status} ${response.statusText}`);
    }

    const data = await response.json();
    return data.value as IFormValues[];

  } catch (error) {
    console.error('[_getItems]', error);
    return [];
  }
}
```

**Usage:**
```ts
const items = await this._getItems();
console.log(items);
// items = [{ Id: 1, Title: "Hello", ... }, ...]
```

---

## 📤 POST — Create New Item

```ts
private async _postItem(formValues: IFormValues): Promise<void> {
  try {
    const digest = await this._getDigest();

    // ✅ __metadata tells SharePoint what list entity type to use
    // Format is always: SP.Data.<ListName>ListItem  (spaces removed from list name)
    // Example: "My Tasks" → SP.Data.My_x0020_TasksListItem
    // Example: "Requests" → SP.Data.RequestsListItem
    const entityTypeName = `SP.Data.${this.properties.selectedList.replace(/ /g, '_x0020_')}ListItem`;

    const body: ISPHttpClientOptions = {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=verbose', // ← verbose needed for __metadata
        'X-RequestDigest': digest
      },
      body: JSON.stringify({
        __metadata: { type: entityTypeName }, // ← required for POST
        ...formValues                          // ← spreads all your form fields
      })
    };

    const response = await this.context.spHttpClient.post(
      `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.properties.selectedList}')/items`,
      SPHttpClient.configurations.v1,
      body
    );

    if (!response.ok) {
      throw new Error(`[_postItem] Failed: ${response.status} ${response.statusText}`);
    }

    console.log('[_postItem] Item created successfully');

  } catch (error) {
    console.error('[_postItem]', error);
  }
}
```

**Usage:**
```ts
await this._postItem({ Title: "New Request" });
```

---

## ✏️ PATCH — Update Existing Item

```ts
// itemId → the SharePoint item ID (Id field) of the item to update
private async _patchItem(itemId: number, formValues: Partial<IFormValues>): Promise<void> {
  try {
    const digest = await this._getDigest();

    const entityTypeName = `SP.Data.${this.properties.selectedList.replace(/ /g, '_x0020_')}ListItem`;

    const body: ISPHttpClientOptions = {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=verbose',
        'X-RequestDigest': digest,
        'IF-MATCH': '*',             // ← '*' means update regardless of version conflict
        'X-HTTP-Method': 'MERGE'     // ← MERGE = partial update (only fields you pass)
      },
      body: JSON.stringify({
        __metadata: { type: entityTypeName },
        ...formValues                // ← only the fields you want to update
      })
    };

    const response = await this.context.spHttpClient.post(
      `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.properties.selectedList}')/items(${itemId})`,
      SPHttpClient.configurations.v1,
      body
    );

    // ✅ PATCH/MERGE returns 204 No Content on success (not 200)
    if (response.status !== 204) {
      throw new Error(`[_patchItem] Unexpected status: ${response.status} ${response.statusText}`);
    }

    console.log(`[_patchItem] Item ${itemId} updated successfully`);

  } catch (error) {
    console.error('[_patchItem]', error);
  }
}
```

**Usage:**
```ts
// Only pass the fields you want to update
await this._patchItem(5, { Title: "Updated Title" });
```

---

## 🗑️ DELETE — Delete an Item

```ts
// itemId → the SharePoint item ID (Id field) of the item to delete
private async _deleteItem(itemId: number): Promise<void> {
  try {
    const digest = await this._getDigest();

    const body: ISPHttpClientOptions = {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'X-RequestDigest': digest,
        'IF-MATCH': '*',             // ← '*' means delete regardless of version
        'X-HTTP-Method': 'DELETE'    // ← tells SharePoint this is a delete
      }
    };

    const response = await this.context.spHttpClient.post(
      `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.properties.selectedList}')/items(${itemId})`,
      SPHttpClient.configurations.v1,
      body
    );

    // ✅ DELETE returns 204 No Content on success
    if (response.status !== 204) {
      throw new Error(`[_deleteItem] Unexpected status: ${response.status} ${response.statusText}`);
    }

    console.log(`[_deleteItem] Item ${itemId} deleted successfully`);

  } catch (error) {
    console.error('[_deleteItem]', error);
  }
}
```

**Usage:**
```ts
await this._deleteItem(5);
```

---

## 📌 Entity Type Name — Quick Reference

> The `__metadata.type` value is derived from your list name.

| List Name | entityTypeName |
|---|---|
| `Tasks` | `SP.Data.TasksListItem` |
| `Requests` | `SP.Data.RequestsListItem` |
| `My Tasks` | `SP.Data.My_x0020_TasksListItem` |
| `Community Requests` | `SP.Data.Community_x0020_RequestsListItem` |

The replace in the code handles this automatically:
```ts
this.properties.selectedList.replace(/ /g, '_x0020_')
// "My Tasks" → "My_x0020_Tasks" → "SP.Data.My_x0020_TasksListItem"
```

> ⚠️ If your list name has **special characters** (hyphens, dots), get the exact entity name from:  
> `/_api/web/lists/getbytitle('YourList')?$select=ListItemEntityTypeFullName`

---

## ❗ Common Issues & Fixes

| Issue | Cause | Fix |
|---|---|---|
| `403 Forbidden` on POST/PATCH/DELETE | Missing or expired digest | Always call `_getDigest()` fresh inside each write method |
| `400 Bad Request` on POST | Wrong `Content-Type` or missing `__metadata` | Use `odata=verbose` + `__metadata: { type: entityTypeName }` for POST/PATCH |
| PATCH returns `200` but no update | Used `X-HTTP-Method: PUT` instead of `MERGE` | `MERGE` = partial update, `PUT` = full replace. Use `MERGE` |
| DELETE/PATCH returns `404` | Wrong `itemId` | Check item exists; `Id` is the numeric SharePoint item ID |
| POST works but `__metadata` type wrong | List name with spaces not encoded | `.replace(/ /g, '_x0020_')` handles standard spaces |
| PATCH/DELETE success check fails | These return `204`, not `200` | Check `response.status === 204` not `response.ok` |

---

## ✅ Quick Checklist

- [ ] `SPHttpClient` and `ISPHttpClientOptions` imported from `@microsoft/sp-http`
- [ ] `IFormValues` keys match SharePoint **internal column names** exactly
- [ ] `_getDigest()` called fresh inside every POST / PATCH / DELETE
- [ ] `Content-Type: application/json;odata=verbose` used for POST and PATCH
- [ ] `__metadata.type` included in POST and PATCH body
- [ ] `IF-MATCH: *` and `X-HTTP-Method: MERGE` set for PATCH
- [ ] `IF-MATCH: *` and `X-HTTP-Method: DELETE` set for DELETE
- [ ] PATCH and DELETE success checked with `response.status === 204`