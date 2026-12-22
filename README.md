# app-forms

[Demo](https://huwsy.github.io/app-forms/) of `<app-choice>` field and `<app-table>` datagrid components with mocked SPO.

Installable via `npm install --allow-git=root github:HuwSy/app-forms`

A set of simple reusable Angular controls to use within SharePoint for rapid prototyping and development in Angular (2+) within an included SPFx wrapper. This gives table controls, dynamic form fields driven off list data and type from schema and some helper utils.

This repository contains three main related pieces:

- `sharepoint-choice`: the Angular library
- `sample`: a standalone Angular sample app that consumes the library
- `angular-wrapper`: an SPFx web part that loads a bundled Angular app from a document library folder and renders it on the page

Additionally this has

- `sharepoint-choice.json`: a sample file to upload to the tenancy app catalog under /sites/AppCatalog/SiteAssets which houses reused config settings between all apps on the tenancy

The library is aimed at SharePoint-hosted Angular experiences, including:

- dynamic field rendering from SharePoint list metadata
- rich text note fields with a full formatting toolbar and image paste support (paste a screenshot straight into the editor; images are embedded up to 25 MB each)
- editable, cached data tables for large datasets
- PnP-powered helpers for list data, files, folders, search, and MSAL-backed API calls
- attachment handling with extraction, metadata, and archive workflows
- automatic extraction of ZIP archives, Outlook MSG emails, and EML messages dropped or uploaded into an attachment field, appending each contained file to the collection
- drag and drop directly from SharePoint (Teams library file links), Outlook message lists and attachments, plus Office add-in import of the open document and selected mail items
- geolocation fields that render latitude/longitude inputs and open a Bing Maps view of the coordinates
- Office integration: the component detects an Office add-in host (iframe embed, `_host_Info`, or `spc_addin=1`) and loads Office.js automatically, so the same app can run on a SharePoint page through the SPFx wrapper or inside Office clients as an add-in

## Packages In This Repo

### `sharepoint-choice`

Exports:

- `SharepointChoiceComponent`
- `SharepointChoiceTable`
- `SharepointChoiceUtils`
- `SharepointChoiceLogging`
- `SharepointChoiceRefresh`
- shared models and interfaces

### `sample`

The sample app demonstrates how to:

- load list items (with expanded Author/Editor people lookups) and permissions from the current SharePoint site with `SharepointChoiceUtils.listItems`
- search, sort, select, and export list rows with `SharepointChoiceTable`, including grouped columns (ID with Title, Created/Modified/Status together), a custom coloured-dot `cellRenderer`, and Excel export configured with a per-tab sheet name, title rows, and auto column widths
- switch the table into all-row inline editing and save valid dirty rows back to SharePoint
- open a consumer-defined details modal from a table cell callback
- load SharePoint version history for the selected item and feed it to `app-choice`'s `versions` input so changed values are highlighted per version with date and editor
- search the site, check list permissions, and exercise folder, file, and folder-item helpers
- generate an editable form from the selected list's field metadata with `SharepointChoiceComponent`, using async live SharePoint title suggestions with pattern validation, `[select]` options on choice fields, and ZIP/MSG/EML extraction on attachments
- open a self-contained **Field type demo** modal that renders one of every supported field type against fixed metadata — rich text with image paste guidance, geolocation with a Bing Maps link, working attachments with drag and drop, choice filtering, and an `[override]` example — without submitting anywhere
- mutate a shared form in place and propagate the change to sibling controls through `SharepointChoiceRefresh.refreshForm`/`refreshSpec` (see the demo form's stamp/reset buttons)
- call an MSAL-authenticated API directly or through the library's configured-endpoint mapping

The sample component selector is:

```html
<app-sample></app-sample>
```

`SharepointChoiceRefresh` is an injectable service for notifying controls about in-place form or schema mutations:

```ts
refresh.refreshForm(form, "Title");
refresh.refreshSpec(fields, "Title");
refresh.refresh({ form, spec: fields, field: "Title" });
```

Its `changes$` observable also exposes the underlying `SharepointChoiceEvent` stream. `SharepointChoiceLogging`
implements Angular's `ErrorHandler`, logs errors locally, and sends configured error records to Grafana when endpoints
are configured. Errors thrown by `callApi`/`msalApi`, `data`, `listItems`, `save`, `saveFolderListItem`, and `saveFiles`
carry a non-enumerable `requestContext` with the method, target, status, and attempted payload. Aggregate failures can
carry `requestContext.requests` or be thrown as an array of per-request records; the logger emits these as a
`Requests` array. Binary file data is omitted, and payloads are capped at 32 KB. Consumers can pass errors to
`logger.handleError(e)` (or `{ error: e }`) without adding form or file data.

### `angular-wrapper`

This is an SPFx web part named `Angular Wrapper`. It loads client-side assets from a folder and injects a chosen selector into the page. Its key web part properties are:

- `Folder`: URL to the script folder
- `Selector`: Angular selector tag name
- `Additional`: additional attributes to place on the element
- `ESBuild used`: whether the target bundle is emitted in the newer Angular build format

## Repository Setup

### Prerequisites

- Node.js
- npm
- Angular CLI 22

Install Angular CLI locally where needed:

```bash
npm install @angular/cli@22
```

### Build the library

From the repository root:

```bash
npm install --ignore-scripts
npm run build
```

Run the unit tests from the repository root:

```bash
npm test
```

### Build the sample app

From `sample`:

```bash
npm --prefix .. install --omit=dev --ignore-scripts # only needed if npm install has not already been executed for the library
npm install --install-links
npm start
```

Notes:

- `npm start` serves the sample in development mode and compiles the library directly from `../src`; edits in either project trigger a sample rebuild without repackaging or reinstalling the library
- The sample depends on the local library source, so no library package build or `dist` output is needed; install the library's peer dependencies so its source imports resolve
- `npm run build` also builds the sample against the local library source
- the sample app uses Angular's `@angular/build:application` builder
- with that builder, browser assets are emitted under the `browser` output directory by default
- `npm start` runs the HTTPS development server on `https://localhost:443`

Run the sample unit tests from `sample`:

```bash
npm test
```

To exercise all field renderers in the live sample, use a SharePoint list with one editable column of each supported type:
`Boolean`, `MultiChoice`, `Choice`, `Integer`, `Number`, `Currency`, `DateTime`, `Text`, `Lookup`, `LookupMulti`,
`Note`, `Geolocation`, `URL`, `User`, and `UserMulti`. Include attachments on the list; the sample adds the
`Attachments` control even when SharePoint omits it from field metadata. Attachments are edited in the item form, not
in the row editor. Configure lookup source lists and person scopes as needed. The sample's **Edit all rows** toggle
uses each inline-editable column's SharePoint field spec; save only valid edits with
**Save inline edits**. The **Call API** dialog accepts a JSON configuration upload to prefill the tenant and client ID,
or those values can be entered manually along with the scope, URL, method, response type, and optional JSON body. It
also offers the library's configured-endpoint `msalApi` path for environment-specific API mappings. API calls require
an app registration and delegated permissions authorized for the current host.

### Local HTTPS for SharePoint-hosted debugging

The SharePoint page loads the sample's JavaScript and CSS from localhost, so the sample dev server must use HTTPS. Generate and trust a local development certificate:

```bash
npm install -g office-addin-dev-certs
office-addin-dev-certs install --days 3650
```

Place the generated certificate and key at the paths configured for the sample app:

- `../../localhost.crt`
- `../../localhost.key`

These local certificate files are not checked into the repository.

### Start the DEV hosted workbench with F5

The root VS Code launch configuration **SharePoint hosted workbench (DEV)** starts both the Angular sample and the SPFx wrapper, then opens Edge at the configured DEV workbench URL (using powershell define the default domain via `[Environment]::SetEnvironmentVariable('SPFX_SERVE_TENANT_DOMAIN', '<tenant>.sharepoint.com', 'User')`).

Before pressing F5:

1. Install dependencies in `sample`, the library's peer dependencies, and `angular-wrapper`; install the library's dev dependencies too when building or testing the library package.
2. No library build is needed for the sample; it compiles the local source directly.
3. Generate and place the trusted localhost certificate files as described above.
4. Ensure the `Angular Wrapper` app is available on the DEV site so the hosted workbench can add it.

Add **Angular Wrapper** to the hosted workbench and configure its properties:

| Property       | Value                   |
| -------------- | ----------------------- |
| `Folder`       | `https://localhost:443` |
| `Selector`     | `app-sample`            |
| `ESBuild used` | checked                 |

The wrapper supplies the current site URL to the sample. Choose a list available on that site in the sample's **SharePoint list** box. The development server allows cross-origin asset loading from the DEV SharePoint origin.

## Running Through SPFx With `angular-wrapper`

If you want to host the built Angular app in SharePoint and execute it on a page through SPFx, this repo already contains the wrapper pattern.

### What the wrapper loads

For `ESBuild used = true`, the wrapper loads these files from the configured folder:

- `styles.css`
- `polyfills.js`
- `main.js`

For `ESBuild used = false`, it instead expects:

- `polyfills.js`
- `runtime.js`
- `main.js`
- `styles.css`

The sample app uses Angular's application builder, so the correct wrapper setting for the sample is:

- `ESBuild used = true`

### Recommended deployment flow

1. Build the library from the repository root.
2. Build the sample app in `sample`.
3. Upload the emitted browser assets to a SharePoint document library folder.
4. Add the `Angular Wrapper` web part to a page.
5. Point the web part at the uploaded folder.
6. Set the selector to the Angular root component you want to bootstrap.

### Correct folder naming

Because the sample build uses the default Angular browser output subfolder, you have two valid deployment options.

#### Option A: Upload the `browser` folder contents into your target SharePoint folder

Example upload target:

```text
SiteAssets/sample/v1
```

In that case, set the wrapper property values to:

- `Folder`: `SiteAssets/sample/v1`
- `Selector`: `app-sample`
- `ESBuild used`: checked

#### Option B: Upload the whole `dist/sample` structure and preserve the `browser` folder

Example upload target:

```text
SiteAssets/sample/v1/browser
```

In that case, set the wrapper property values to:

- `Folder`: `SiteAssets/sample/v1/browser`
- `Selector`: `app-sample`
- `ESBuild used`: checked

### Tenant app catalog note

If you upload the bundle into the tenant app catalog site's `SiteAssets` library, the same pattern applies. Use the folder that directly contains `main.js`, `polyfills.js`, and `styles.css`.

Examples:

- site-relative from the app catalog site: `SiteAssets/sample/v1/browser`
- server-relative: `/sites/AppCatalog/SiteAssets/sample/v1/browser`
- absolute: `https://tenant.sharepoint.com/sites/AppCatalog/SiteAssets/sample/v1/browser`

The wrapper accepts all three forms and normalizes them before loading the assets.

### Selector and attributes

For the sample app:

- `Selector`: `app-sample`

You can also pass extra attributes through the wrapper's `Additional` property. The wrapper already injects a `context` attribute containing the current SharePoint web URL.

## `SharepointChoiceComponent`

`SharepointChoiceComponent` is a standalone Angular component that renders SharePoint field UI from field metadata and a backing form object.

### Supported rendered field types

The component currently contains renderers for:

- `Boolean`
- `MultiChoice`
- `Choice`
- `Integer`
- `Number`
- `Currency`
- `DateTime`
- `Text`
- `Lookup`
- `LookupMulti`
- `Note`
- `Geolocation`
- `URL`
- `Attachments`
- `User`
- `UserMulti`

Notes:

- `Lookup` includes built-in SharePoint list search against `LookupList` and `LookupField`, and keeps a display label visible for loaded or disabled values
- `Currency` uses locale-aware display and parsing based on the field LCID, with shared locale and currency-region maps exported from `sharepoint-choice.models.ts`
- `Geolocation` renders latitude and longitude inputs and shows a map link when both coordinates are present; the link opens the coordinates in Bing Maps (`https://www.bing.com/maps/sharing?cp=...`)
- `LookupMulti` renders SharePoint multi-lookup selection with search, labels, and removal controls
- rich text note fields are supported through `@bobbyquantum/ngx-editor` when the field metadata indicates rich text (`RichText: true`). The editor includes headings, bold/italic/underline/strike, lists, colours, code blocks, links, images, and alignment. Pasting a raster image (screenshot, copied picture) inserts it into the document as a data URL; each pasted image must be 25 MB or smaller
- attachment fields accept drag and drop of local files, Outlook message rows and attachments (retrieved through Microsoft Graph), and Teams SharePoint library file references. With `extract` enabled, ZIP, MSG, and EML uploads are recursively unpacked (up to eight levels deep) and each contained file is appended with its date metadata
- the component detects Office add-in hosts and loads Office.js on demand, enabling import of the open Office document or selected Outlook mail items into attachment fields; native alerts/confirms are replaced with in-component messages when running inside an add-in

### Locale and country coverage for currency

Currency formatting is not hardcoded to a single symbol. The component maps SharePoint LCIDs to BCP 47 locales and then maps locale regions to currency codes.

The current built-in coverage includes a broad set of common SharePoint locales and countries, including examples such as:

- United States and United Kingdom
- most common Euro-area locales such as Germany, France, Spain, Italy, Portugal, Belgium, Slovakia, Slovenia, Estonia, Latvia, and Lithuania
- Switzerland, Norway, Sweden, Denmark, Poland, Czech Republic, Hungary, Romania, Croatia, Serbia, Russia, and Ukraine
- Saudi Arabia, Israel, Turkey, Pakistan, India, Thailand, Malaysia, Indonesia, Kazakhstan, Vietnam, China, Taiwan, Hong Kong, Singapore, and Macau
- Brazil, Japan, and South Korea

If an LCID or region is not in the built-in map, the component falls back to `en-US` and `USD`.

### Inputs

| Input        | Type                                             | Description                                                                                                                                                                                                                                            |
| ------------ | ------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `form`       | `SharepointChoiceForm`                           | Backing object for the field values.                                                                                                                                                                                                                   |
| `spec`       | `SharepointChoiceList \| undefined`              | List field metadata keyed by internal name.                                                                                                                                                                                                            |
| `override`   | `string \| SharepointChoiceField \| undefined`   | Metadata override applied before the matching `spec` entry; strings are parsed as JSON. Use it to change a field's behaviour per instance without editing the list schema, e.g. relax `Required`, change `Choices`, add a validation `Description`, or raise `MaxLength` for one form only. The sample demonstrates this on its demo form's Title control. |
| `disabled`   | `boolean`                                        | Disables the control.                                                                                                                                                                                                                                  |
| `versions`   | `SharepointChoiceForm[] \| undefined`            | Version history (e.g. from `SharepointChoiceUtils.version()`); when more than one version is supplied, each non-Note field renders a collapsible per-field history list showing the current value in bold and highlighting only the versions whose value changed, with date and editor for each change. The sample wires this into its item details modal. |
| `refreshKey` | `unknown`                                        | External refresh token; changing it resets interaction state and reinitializes the field.                                                                                                                                                              |
| `prefix`     | `string`                                         | Prefix added to generated form control names.                                                                                                                                                                                                          |
| `field`      | `string`                                         | Internal field name to bind.                                                                                                                                                                                                                           |
| `text`       | `SharepointChoiceTextOptions`                    | Text and note field configuration, including a `pattern` regex applied to the input for client-side validation (the sample requires 2–60 characters on Title).                                                                                         |
| `select`     | `SharepointChoiceSelectOptions`                  | Choice field configuration.                                                                                                                                                                                                                            |
| `file`       | `SharepointChoiceFileOptions`                    | Attachment and document field configuration.                                                                                                                                                                                                           |

`tooltip` is internal component state, not a public input.

### Field state

`stateChange` emits the field's current interaction and validation state. It includes `dirty`/`pristine`, `touched`/`untouched`, `valid`/`invalid`, `pending`, `disabled`, and validation error keys.

### `text` configuration

```ts
import type { SharepointChoiceSearchResult } from 'sharepoint-choice';

{
  pattern?: string;
  height?: number;
  width?: number;
  search?: (searchText: string, parent?: unknown) => SharepointChoiceSearchResult[] | Promise<SharepointChoiceSearchResult[]>;
  select?: (result: SharepointChoiceSearchResult, parent?: unknown) => void | Promise<void>;
  parent?: unknown;
}
```

`SharepointChoiceSearchResult` is exported by the package. Dynamic API responses should be treated as `unknown` by consumers and narrowed before use.

| Property  | Description                                   |
| --------- | --------------------------------------------- |
| `pattern` | Regex validation pattern for text input.      |
| `height`  | Textarea height in pixels.                    |
| `width`   | Minimum width in pixels.                      |
| `search`  | Callback for autocomplete results.            |
| `select`  | Callback when an autocomplete item is chosen. |
| `parent`  | Optional callback context object.             |

### `select` configuration

```ts
{
  none?: string;
  other?: string;
  filter?: (choice: string, index: number, choices: string[], context: { form: SharepointChoiceForm }) => boolean;
}
```

| Property | Description                                |
| -------- | ------------------------------------------ |
| `none`   | Label for a null option.                   |
| `other`  | Label for an "Other" option.               |
| `filter` | Function used to filter available choices. |

### `file` configuration

```ts
{
  extract?: boolean;
  check?: boolean;
  accept?: string;
  download?: boolean;
  uploadonly?: boolean;
  archive?: string;
  view?: number;
  doctypes?: string[];
  doctype?: string;
  notes?: string;
  spec?: SharepointChoiceList;
}
```

| Property     | Description                                             |
| ------------ | ------------------------------------------------------- |
| `extract`    | Extract ZIP, EML, or MSG contents where supported.      |
| `check`      | Show checkboxes against files.                          |
| `accept`     | File input accept filter.                               |
| `download`   | Force download links instead of opening a new tab.      |
| `uploadonly` | Hide existing files and only allow upload interactions. |
| `archive`    | Field name used to mark archived files.                 |
| `view`       | `0` all, `1` not archived, `-1` archived.               |
| `doctypes`   | Allowed document type values.                           |
| `doctype`    | Field name that stores document type.                   |
| `notes`      | Field name used for file notes.                         |
| `spec`       | Additional field metadata used for file-level editing.  |

### Output

```ts
@Output() change = new EventEmitter<{
  field: string;
  value: unknown;
  target: HTMLElement;
}>();
```

| Property | Description                                                                                     |
| -------- | ----------------------------------------------------------------------------------------------- |
| `field`  | Internal field name.                                                                            |
| `value`  | Updated value. For multi-value structures, `.results` is emitted where applicable.              |
| `target` | The component host element, not necessarily the inner native control that triggered the update. |

`stateChange` emits `SharepointChoiceFieldStateEvent` with the internal field name and the current dirty, touched,
validity, disabled, pending, and validation-error state.

### Behavior summary

- initializes SharePoint-shaped values for fields such as `MultiChoice`, `UserMulti`, `URL`, and `Attachments`
- supports autocomplete on text and people fields, with async callbacks that may return promises; text inputs honour the optional `pattern` regex for validation
- rich text note fields render a formatting toolbar and accept pasted images (each up to 25 MB), embedding them as data URLs in the field value
- supports drag and drop of local files, Outlook message lists and attachments (fetched via Microsoft Graph), and Teams SharePoint library file references straight into attachment fields
- supports automatic extraction of ZIP, EML, and MSG uploads, appending contained files with date metadata up to a bounded recursion depth
- geolocation fields link their coordinates out to Bing Maps when both latitude and longitude are present
- detects Office add-in hosts and loads Office.js on demand so the same app runs as an add-in inside Office clients; the open document and selected mail items can be imported into attachment fields, and native dialogs are replaced with in-component alerts
- `override` changes field metadata for a single instance (required flags, choices, patterns, lengths) without touching the list schema
- `versions` renders per-field change history under each non-Note control, highlighting versions whose value differs from the one before
- emits refresh notifications through `SharepointChoiceRefresh` so sibling instances using the same backing references can update under `OnPush` change detection; inject the service and call `refreshForm(form)` or `refreshSpec(spec)` after mutating shared objects in place

## `SharepointChoiceTable`

`SharepointChoiceTable` is a standalone Angular table component for SharePoint-style datasets.

### Features

- multiple tabs over one table surface
- persisted sort, filter, hidden-column, tab, and page-size state via local storage
- paging
- row selection with emitted selected rows
- inline editing using `SharepointChoiceComponent`
- column hide/show, resize, and reorder
- hyperlink rows
- per-column click callbacks for consumer-defined actions or modals (rather than built-in expandable row details)
- custom cell renderers
- Excel export
- memoized row, column, page, and renderer caching

### Custom cell renderers

`cellRenderer` may return a string for simple text or basic HTML; string output is sanitized. For richer content, nested elements, or DOM event listeners, return an `HTMLElement` (or another `Node`) instead.

### Selection

When `allowSelection` is enabled, row selections are retained while paging within the same tab. The `selected` output includes the selected rows across that tab's current filtered result, not only the current page. Selection is tracked per row, so switching tabs changes the active tab reported by the output.

### Sorting

Sorting is configured independently for each tab, and multiple sort columns can be active on the same tab. Sort order is applied in the order the columns were added: the first column is the primary sort, and later columns break ties. Clicking a sortable column header adds it in ascending order; clicking it again changes it to descending, and a third click removes that column from the sort. Sort state is persisted with the table state.

### Column identity and pinning

Columns use `field` as their layout identity by default. Set `key` when multiple columns use the same field and need independent pinning, visibility, ordering, or width state; data reads, filtering, sorting, and editing still use `field`. Columns are pinnable by default, independently of filtering and sorting; set `pinnable: false` to disable pinning. Pinned columns dock to the left or right edge according to their original position in the visible columns.

### Inputs

| Input              | Type                                               | Description                                               |
| ------------------ | -------------------------------------------------- | --------------------------------------------------------- |
| `allData`          | `SharepointChoiceTabs`                             | Full dataset keyed by tab name.                           |
| `allCols`          | `SharepointChoiceColumn[]`                         | Column definitions.                                       |
| `allTabs`          | `SharepointChoiceTabDefinition[]`                  | Optional tab order and accent classes.                    |
| `selectedTab`      | `string \| undefined`                              | Active tab.                                               |
| `pageSize`         | `number \| string`                                 | Rows per page.                                            |
| `loading`          | `boolean`                                          | Loading state.                                            |
| `search`           | `SharepointChoiceRowChild \| undefined`            | External filter applied before per-column filtering.      |
| `prefix`           | `string`                                           | Prefix for local storage keys.                            |
| `refreshKey`       | `unknown`                                          | Refresh in-place data changes; preserves dirty row state. |
| `tableHeight`      | `string`                                           | Table container height.                                   |
| `allEditing`       | `boolean`                                          | Render editable cells in edit mode by default.            |
| `allowHideColumns` | `boolean`                                          | Enable hide/show UX.                                      |
| `showEmptyTabs`    | `boolean`                                          | Include tabs with no rows.                                |
| `allowSelection`   | `boolean`                                          | Enable row selection UI.                                  |
| `rowClicked`       | `SharepointChoiceRowClickHandler \| undefined`     | Optional row click callback.                              |
| `hyperlinkRow`     | `SharepointChoiceHyperlinkRowHandler \| undefined` | Optional row-to-URL callback.                             |
| `hyperlinkTarget`  | `string`                                           | Link target for hyperlink rows.                           |
| `export`           | `SharepointChoiceExportOptions \| undefined`       | Export configuration.                                     |
| `share`            | `boolean`                                          | Show the copy-view-link action.                           |

### Excel export

The `export` input accepts a `SharepointChoiceExportOptions` object. All string options may be static values or functions of the export context (tab, filtered/selected/source rows, visible columns):

```ts
{
  fileName: (context) => `${context.tab}-export.xlsx`, // download file name
  sheetName: (context) => context.tab.slice(0, 31),    // worksheet tab name (Excel caps at 31 chars)
  title: (context) => [`${context.tab}`, `Exported ${new Date().toLocaleString()}`], // bold rows inserted above the header
  sourceRows: "selected-or-filtered",                  // or "filtered" | "selected" | a context function
  columns: undefined,                                  // omit to export visible columns; supply SharepointChoiceExportColumn[] or a function
  rows: undefined,                                     // omit to map source rows through the columns; supply records or a function
  autoWidth: true,                                     // size columns to their longest cell
}
```

### Outputs

| Output           | Type                                                | Description                                         |
| ---------------- | --------------------------------------------------- | --------------------------------------------------- |
| `selected`       | `EventEmitter<{ data, tab }>`                       | Emits selected rows for the active tab.             |
| `cleared`        | `EventEmitter<void>`                                | Emits when table state is cleared.                  |
| `clicked`        | `EventEmitter<{ row, target }>`                     | Emits row click data when no callback overrides it. |
| `rowStateChange` | `EventEmitter<SharepointChoiceRowStateChangeEvent>` | Emits field and aggregate row edit state.           |

The table stores the aggregate in the row's non-enumerable `_editState` property and emits it through `rowStateChange`. Consumers can select dirty rows with `rows.filter(row => row._editState?.dirty)`. `allData` retains the row object references supplied by the consumer, and inline `app-choice` edits update those objects. To refresh server data without overwriting edits, keep the full source rows, match fresh rows by a stable key such as `Id`, and copy fresh values only into rows where `!row._editState?.dirty`. Then increment `refreshKey` to refresh pristine cells; dirty rows and their edit state are preserved. Reassigning data also preserves dirty state for the same row objects; non-dirty row state resets on data reassignment. The state includes per-field states and an aggregate `complete` flag: it is `false` until each visible editable column has reported its state, so `valid` is only `true` once the full row has been observed and is valid.

Dirty rows receive a subtle amber background tint; dirty invalid rows use orange, and cells flagged as invalid after unsupported or rejected paste data receive a red outline. Pasting tab-delimited data marks every addressed editable cell touched and dirty, including cells whose values are accepted. Simple scalar values are applied through their normal controls; multi-choice pastes select matching options and keep any matching subset when some entries are unknown. Person fields receive the pasted text in their search box so clicking the field can run the normal people search. Rich-text and other unsupported fields are flagged invalid; values that fail type, range, pattern, or option validation are also marked invalid, even when a best-effort value is retained. Clicking a pasted field runs its normal interaction and validation again, clearing the paste-only error when the field's current value is valid; otherwise it remains highlighted for correction.

### Internal caching

| Cache            | Purpose                          |
| ---------------- | -------------------------------- |
| `_colsCache`     | Computed visible columns per tab |
| `_rowsCache`     | Filtered and sorted rows per tab |
| `_pageCache`     | Current page slice               |
| `_fieldMapCache` | Parsed dot-path field segments   |
| `_nodeCache`     | Cached renderer node output      |

## `SharepointChoiceUtils`

`SharepointChoiceUtils` wraps PnP JS, SharePoint REST behavior, and MSAL-backed API access.

### Constructor

```ts
constructor(context?: string)
```

If no context is supplied, the utility attempts to derive one from the current SharePoint page.

### Exposed properties

| Property  | Type     | Description                                       |
| --------- | -------- | ------------------------------------------------- |
| `context` | `string` | Resolved site URL used for SharePoint operations. |
| `sp`      | `SPFI`   | PnP JS instance configured against `context`.     |

### Method summary

| Method                                                                                        | Returns                                       | Purpose                                                                               |
| --------------------------------------------------------------------------------------------- | --------------------------------------------- | ------------------------------------------------------------------------------------- |
| `permissions()`                                                                               | `Promise<SharepointChoicePermission>`         | Builds a flattened permission or group map for the current user.                      |
| `hasPermission(object, permissions)`                                                          | `Promise<boolean>`                            | Checks effective SharePoint permissions against `PermissionKind` values.              |
| `search(query, limit?, page?, sort?, select?, detail?, filter?)`                              | `Promise<SearchResults>`                      | Runs SharePoint search.                                                               |
| `fields(listTitle)`                                                                           | `Promise<SharepointChoiceList>`               | Loads and normalizes list field metadata.                                             |
| `data(id, listTitle, suppressAlert?)`                                                         | `Promise<SharepointChoiceForm>`               | Loads one list item and normalizes values.                                            |
| `version(id, listTitle, spec?)`                                                               | `Promise<SharepointChoiceForm[]>`             | Loads version history and computes changed fields.                                    |
| `listItems(listTitle, options?)`                                                              | `Promise<TItem[]>`                            | Loads all list item pages with optional filter, expand, select, order, and page size. |
| `msalApi(endpoint, tokenRole, method?, body?, dataType?, environment?, signal?)`              | `Promise<TResponse \| null>`                  | Calls a mapped API using a reused MSAL client; accepts an optional abort signal.      |
| `callApi(tenant, clientId, scope, url?, method?, body?, dataType?, suppressAlert?, signal?)`  | `Promise<unknown>`                            | Generic MSAL-authenticated API caller; accepts an optional abort signal.              |
| `save(form, original, listTitle, suppressAlert?)`                                             | `Promise<number>`                             | Creates or updates a SharePoint list item and attachments.                            |
| `saveFolderListItem(form, original, listTitle, folderPath, additionalProps?, suppressAlert?)` | `Promise<{ id: number; folderPath: string }>` | Creates or updates a list item inside a folder.                                       |
| `param(name)`                                                                                 | `string \| undefined`                         | Reads a query-string parameter.                                                       |
| `ensurePath(path, start)`                                                                     | `Promise<void>`                               | Ensures a folder path exists.                                                         |
| `getRoot(listTitle)`                                                                          | `Promise<string>`                             | Returns a list root folder URL.                                                       |
| `getFiles(path, additionalPath?)`                                                             | `Promise<SharepointChoiceAttachment[]>`       | Loads files and list item metadata from a folder.                                     |
| `relocateFolder(source, destination)`                                                         | `Promise<string \| null>`                     | Moves a folder.                                                                       |
| `saveFiles(path, additionalPath, requestUrl, attachments, metadata, suppressAlert?)`          | `Promise<void>`                               | Saves uploaded files and applies metadata.                                            |

`callApi` and `msalApi` return raw API payloads; assign those results to `unknown` and validate their shape before accessing properties.
`callApi` supports JSON, text, buffer, no-body, and MIME-type responses. `saveFiles` accepts
`{ results: SharepointChoiceAttachment[] }`; each attachment can carry upload data, metadata, or a deletion marker.
`requestUrl` is an optional `{ Url, Description }` value applied as the common `Request` metadata. For
`saveFolderListItem`, `additionalProps` can specify a `leafName` and SharePoint `objectType` (`0`, `1`, or `2`).

### Important note on `permissions()`

`permissions()` does not compute full effective SharePoint permissions in the same way as `hasPermission()`. It builds a flat `perms` object from:

- current SharePoint group memberships
- optional entries from a hidden `Security` list when present, this can be used with a list item per permission and secured to only that permission to facilitate nested permission discovery which can happen in some tenancies. If the list is absent, these optional entries are skipped; other lookup failures still fail closed.

Use `hasPermission()` when you need an object-level effective-permission check against SharePoint permission kinds.

## License

MIT
