# 📋 SPFx Property Pane — List Picker (Dropdown)

> Loads all visible SharePoint lists into a Property Pane dropdown.  
> No Framework. Uses `spHttpClient` — no Graph permission needed.

---

## 📦 Imports

```ts
// At the top of YourWebPartWebPart.ts

import {
  BaseClientSideWebPart,
  IPropertyPaneConfiguration,
  PropertyPaneDropdown,
  IPropertyPaneDropdownOption
} from '@microsoft/sp-webpart-base';

import { SPHttpClient } from '@microsoft/sp-http';
// ☝️ SPHttpClient is used to call SharePoint REST API
// No extra permissions needed — works out of the box
```

---

## 🧩 Interface

```ts
// Props interface — add this above your WebPart class
export interface IYourWebPartProps {
  selectedList: string;
  // Add other property pane fields here as needed
}
```

---

## 🏗️ Inside Your WebPart Class

```ts
export default class YourWebPartWebPart extends BaseClientSideWebPart<IYourWebPartProps> {

  // ✅ Stores dropdown options — filled by _loadLists()
  private _listOptions: IPropertyPaneDropdownOption[] = [];

  // ── render ──────────────────────────────────────────────────────────────
  public render(): void {
    // this.properties.selectedList has the value chosen in Property Pane
    this.domElement.innerHTML = `
      <div>
        <p>Selected List: <strong>${this.properties.selectedList ?? 'None selected'}</strong></p>
      </div>
    `;
  }

  // ── Load Lists from SharePoint REST API ─────────────────────────────────
  private async _loadLists(): Promise<void> {
    try {
      const response = await this.context.spHttpClient.get(
        // $filter=Hidden eq false → skips system/hidden lists (like Style Library, etc.)
        `${this.context.pageContext.web.absoluteUrl}/_api/web/lists?$filter=Hidden eq false`,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        console.error(`[_loadLists] HTTP ${response.status}: ${response.statusText}`);
        return;
      }

      const data = await response.json();

      // key   → the value stored in this.properties.selectedList
      // text  → the label shown in the dropdown
      this._listOptions = data.value.map((list: any) => ({
        key: list.Title,
        text: list.Title
      }));

    } catch (error) {
      console.error('[_loadLists] Failed to load lists:', error);
    }
  }

  // ── Triggered when user opens the Property Pane ──────────────────────────
  protected onPropertyPaneConfigurationStart(): void {
    // Only call API if options aren't loaded yet
    if (this._listOptions.length === 0) {
      this._loadLists().then(() => {
        // ✅ Refresh property pane so dropdown shows the loaded options
        this.context.propertyPane.refresh();
      });
    }
  }

  // ── Property Pane Definition ─────────────────────────────────────────────
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: "Community Settings" },
          groups: [
            {
              groupName: "List Selection",
              groupFields: [
                PropertyPaneDropdown('selectedList', {
                  label: "Select SharePoint List",
                  options: this._listOptions,
                  // ✅ Shows a spinner in dropdown while lists are loading
                  disabled: this._listOptions.length === 0
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
```

---

## 🔄 How It Works

```
User clicks ⚙️ Edit (Property Pane opens)
        │
        ▼
onPropertyPaneConfigurationStart() fires
        │
        ▼
_listOptions empty? → _loadLists() called
        │
        ▼
spHttpClient hits /_api/web/lists?$filter=Hidden eq false
        │
        ▼
Maps response → IPropertyPaneDropdownOption[]  { key, text }
        │
        ▼
propertyPane.refresh() → dropdown now shows the lists
        │
        ▼
User picks a list → saved to this.properties.selectedList
        │
        ▼
Use this.properties.selectedList anywhere in render() or logic
```

---

## 💡 Use `selectedList` in Your WebPart

```ts
public render(): void {
  const list = this.properties.selectedList;

  if (!list) {
    this.domElement.innerHTML = `<p>Please select a list from the property pane.</p>`;
    return;
  }

  // ✅ Use the list name in a REST call, display it, or pass it to a helper
  this.domElement.innerHTML = `<p>Loading items from: <strong>${list}</strong></p>`;

  // Example: fetch items from the selected list
  this._loadListItems(list);
}

private async _loadListItems(listTitle: string): Promise<void> {
  try {
    const response = await this.context.spHttpClient.get(
      `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${listTitle}')/items`,
      SPHttpClient.configurations.v1
    );

    const data = await response.json();
    console.log('[_loadListItems] Items:', data.value);

    // Render items into DOM as needed...

  } catch (error) {
    console.error('[_loadListItems] Error:', error);
  }
}
```

---

## ❗ Common Issues & Fixes

| Issue | Cause | Fix |
|---|---|---|
| Dropdown shows empty on first open | Lists not loaded before pane opens | `onPropertyPaneConfigurationStart` + `propertyPane.refresh()` handles this |
| Hidden/system lists appear in dropdown | No filter on API call | `$filter=Hidden eq false` removes them |
| `selectedList` is undefined on first load | No default set | Guard with `this.properties.selectedList ?? 'None'` |
| Dropdown stays disabled | `_loadLists()` failed silently | Check browser console for `[_loadLists]` errors |
| Lists reload every time pane opens | No length check | `if (this._listOptions.length === 0)` prevents repeat calls |

---

## ✅ Quick Checklist

- [ ] `IPropertyPaneDropdownOption` imported from `@microsoft/sp-webpart-base`
- [ ] `SPHttpClient` imported from `@microsoft/sp-http`
- [ ] `_listOptions` declared as class-level private array
- [ ] `onPropertyPaneConfigurationStart` calls `_loadLists()` only when empty
- [ ] `propertyPane.refresh()` called after lists load
- [ ] `disabled: this._listOptions.length === 0` shows loading state in dropdown
- [ ] `this.properties.selectedList` used in `render()` with a null guard