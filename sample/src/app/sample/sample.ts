import { ChangeDetectorRef, Component, ElementRef, Input, OnInit } from "@angular/core";
import { CommonModule } from "@angular/common";
import { FormsModule } from "@angular/forms";
import {
  SharepointChoiceComponent,
  SharepointChoiceLogging,
  SharepointChoiceRefresh,
  SharepointChoiceTable,
  SharepointChoiceUtils,
} from "sharepoint-choice";
import type {
  SharepointChoiceAttachment,
  SharepointChoiceChangeEvent,
  SharepointChoiceExportOptions,
  SharepointChoiceField,
  SharepointChoiceFieldState,
  SharepointChoiceFieldStateEvent,
  SharepointChoiceFileOptions,
  SharepointChoiceForm,
  SharepointChoiceList,
  SharepointChoicePermission,
  SharepointChoiceRow,
  SharepointChoiceRowChild,
  SharepointChoiceRowClickHandler,
  SharepointChoiceRowStateChangeEvent,
  SharepointChoiceRowValue,
  SharepointChoiceSearchResult,
  SharepointChoiceSelectOptions,
  SharepointChoiceTabDefinition,
  SharepointChoiceTabs,
  SharepointChoiceColumn,
  SharepointChoiceTextOptions,
} from "sharepoint-choice";
import { PermissionKind } from "@pnp/sp/security";

import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-groups";

interface SampleField {
  name: string;
  definition: SharepointChoiceField;
}

/** Fixed schema for the self-contained demo form, which never submits to SharePoint. */
const DEMO_FIELDS: SharepointChoiceList = {
  Title: {
    TypeAsString: "Text",
    InternalName: "Title",
    Title: "Title (pattern validated to 2,60 characters)",
    Required: true,
    MaxLength: 60,
  },
  BooleanField: { TypeAsString: "Boolean", InternalName: "BooleanField", Title: "Boolean" },
  ChoiceField: {
    TypeAsString: "Choice",
    InternalName: "ChoiceField",
    Title: "Choice (with Other option)",
    Choices: ["Red", "Green", "Blue"],
    FillInChoice: "TRUE",
  },
  MultiChoiceField: {
    TypeAsString: "MultiChoice",
    InternalName: "MultiChoiceField",
    Title: "Multi-choice (filtered by the choice above)",
    Choices: ["Red", "Green", "Blue", "Amber", "Indigo"],
  },
  IntegerField: { TypeAsString: "Integer", InternalName: "IntegerField", Title: "Integer", Min: 0, Max: 100 },
  NumberField: { TypeAsString: "Number", InternalName: "NumberField", Title: "Number" },
  CurrencyField: {
    TypeAsString: "Currency",
    InternalName: "CurrencyField",
    Title: "Currency (locale aware)",
    LCID: 2057,
  },
  DateTimeField: { TypeAsString: "DateTime", InternalName: "DateTimeField", Title: "Date and time", DisplayFormat: 1 },
  TextField: { TypeAsString: "Text", InternalName: "TextField", Title: "Plain text" },
  AutocompleteField: {
    TypeAsString: "Text",
    InternalName: "AutocompleteField",
    Title: "Searchable autocomplete (local sample suggestions)",
  },
  NoteField: {
    TypeAsString: "Note",
    InternalName: "NoteField",
    Title: "Rich text note (try pasting an image)",
    RichText: true,
  },
  URLField: { TypeAsString: "URL", InternalName: "URLField", Title: "Hyperlink or picture" },
  GeolocationField: {
    TypeAsString: "Geolocation",
    InternalName: "GeolocationField",
    Title: "Geolocation (opens in Bing Maps)",
  },
  Attachments: { TypeAsString: "Attachments", InternalName: "Attachments", Title: "Attachments" },
  Documents: { TypeAsString: "Attachments", InternalName: "Documents", Title: "Files with metadata" },
};

const DEMO_LIST: SharepointChoiceRow[] = [
  {
    Id: 1,
    Title: "Quarterly planning",
    BooleanField: true,
    ChoiceField: "Blue",
    MultiChoiceField: { __metadata: { type: "Collection(Edm.String)" }, results: ["Blue", "Amber"] },
    IntegerField: 12,
    NumberField: 42.75,
    CurrencyField: 149.99,
    DateTimeField: new Date(Date.now() - 2 * 60 * 60 * 1000),
    TextField: "Planning notes",
    AutocompleteField: "Quarterly planning",
    NoteField: "<p>Review the <strong>quarterly goals</strong>.</p>",
    URLField: { Description: "Project site", Url: "https://example.com/projects/planning" },
    GeolocationField: { Latitude: "51.5074", Longitude: "-0.1278" },
    Created: new Date(Date.now() - 30 * 24 * 60 * 60 * 1000),
    Modified: new Date(Date.now() - 2 * 60 * 60 * 1000),
    Author: { Title: "Alex Morgan" },
    Editor: { Title: "Jamie Lee" },
  },
  {
    Id: 2,
    Title: "Website refresh",
    BooleanField: false,
    ChoiceField: "Green",
    MultiChoiceField: { __metadata: { type: "Collection(Edm.String)" }, results: ["Green"] },
    IntegerField: 4,
    NumberField: 8.5,
    CurrencyField: 2750,
    DateTimeField: new Date(Date.now() - 3 * 24 * 60 * 60 * 1000),
    TextField: "Design review pending",
    AutocompleteField: "Website refresh",
    NoteField: "<p>Confirm the <em>accessibility review</em> before launch.</p>",
    URLField: { Description: "Design preview", Url: "https://example.com/projects/website" },
    GeolocationField: { Latitude: "48.8566", Longitude: "2.3522" },
    Created: new Date(Date.now() - 14 * 24 * 60 * 60 * 1000),
    Modified: new Date(Date.now() - 3 * 24 * 60 * 60 * 1000),
    Author: { Title: "Sam Rivera" },
    Editor: { Title: "Taylor Chen" },
  },
  {
    Id: 3,
    Title: "Customer interviews",
    BooleanField: true,
    ChoiceField: "Red",
    MultiChoiceField: { __metadata: { type: "Collection(Edm.String)" }, results: ["Red", "Indigo"] },
    IntegerField: 27,
    NumberField: 1234.56,
    CurrencyField: 820.4,
    DateTimeField: new Date(Date.now() - 10 * 24 * 60 * 60 * 1000),
    TextField: "Six interviews completed",
    AutocompleteField: "Customer interviews",
    NoteField: "<p>Summarise the <strong>common themes</strong> from interviews.</p>",
    URLField: { Description: "Research folder", Url: "https://example.com/projects/research" },
    GeolocationField: { Latitude: "40.7128", Longitude: "-74.0060" },
    Created: new Date(Date.now() - 45 * 24 * 60 * 60 * 1000),
    Modified: new Date(Date.now() - 10 * 24 * 60 * 60 * 1000),
    Author: { Title: "Jordan Patel" },
    Editor: { Title: "Alex Morgan" },
  },
  {
    Id: 4,
    Title: "Release checklist",
    BooleanField: false,
    ChoiceField: "Amber",
    MultiChoiceField: { __metadata: { type: "Collection(Edm.String)" }, results: ["Amber", "Blue"] },
    IntegerField: 0,
    NumberField: 0.25,
    CurrencyField: 0,
    DateTimeField: new Date(Date.now() - 35 * 24 * 60 * 60 * 1000),
    TextField: "Not started",
    AutocompleteField: "Release checklist",
    NoteField: "<p>Use this row to try changing different field types in the grid.</p>",
    URLField: { Description: "Checklist", Url: "https://example.com/projects/release" },
    GeolocationField: { Latitude: "35.6762", Longitude: "139.6503" },
    Created: new Date(Date.now() - 60 * 24 * 60 * 60 * 1000),
    Modified: new Date(Date.now() - 35 * 24 * 60 * 60 * 1000),
    Author: { Title: "Taylor Chen" },
    Editor: { Title: "Sam Rivera" },
  },
];

const DEMO_AUTOCOMPLETE_OPTIONS: SharepointChoiceSearchResult[] = [
  { Id: 1, AutocompleteField: "Quarterly planning" },
  { Id: 2, AutocompleteField: "Website refresh" },
  { Id: 3, AutocompleteField: "Customer interviews" },
  { Id: 4, AutocompleteField: "Release checklist" },
];

const DEMO_NOTE_CURRENT = "<p>Review the <strong>quarterly goals</strong> before sharing.</p>";
const DEMO_NOTE_HISTORY: SharepointChoiceForm[] = [
  {
    NoteField: DEMO_NOTE_CURRENT,
    VersionLabel: "2.0",
    Modified: new Date("2026-12-18T10:00:00"),
    Editor: { LookupValue: "Demo Editor" },
  },
  {
    NoteField: "<p>Draft the <em>quarterly goals</em> for review.</p>",
    VersionLabel: "1.0",
    Modified: new Date("2026-12-17T10:00:00"),
    Editor: { LookupValue: "Demo Author" },
  },
];

function createDemoHistory(row: SharepointChoiceRow): SharepointChoiceForm[] {
  const title = typeof row["Title"] === "string" ? row["Title"] : "Demo item";
  const modified = row["Modified"];
  const parsedDate = modified instanceof Date || typeof modified === "string" ? new Date(modified) : new Date();
  const currentDate = Number.isNaN(parsedDate.getTime()) ? new Date() : parsedDate;
  const previousDate = new Date(currentDate.getTime() - 7 * 24 * 60 * 60 * 1000);

  return [
    {
      Title: title,
      VersionLabel: "2.0",
      Created: currentDate,
      Modified: currentDate,
      Editor: { LookupValue: "Demo Editor" },
    },
    {
      Title: `${title} (draft)`,
      VersionLabel: "1.0",
      Created: previousDate,
      Modified: previousDate,
      Editor: { LookupValue: "Demo Author" },
    },
  ];
}

/** Initial values for the self-contained demo form. */
function createDemoForm(): SharepointChoiceForm {
  return {
    Title: "",
    BooleanField: false,
    ChoiceField: null,
    MultiChoiceField: { __metadata: { type: "Collection(Edm.String)" }, results: [] },
    IntegerField: null,
    NumberField: null,
    CurrencyField: null,
    DateTimeField: new Date(),
    TextField: "",
    AutocompleteField: "",
    NoteField: DEMO_NOTE_CURRENT,
    URLField: { Description: "", Url: "" },
    GeolocationField: { Latitude: "51.5074", Longitude: "-0.1278" },
    Documents: {
      results: [
        {
          FileName: "sample.pdf",
          Length: 2048,
          ListItemAllFields: {
            Title: "Sample uploading",
            DocumentType: "Guide",
            Notes: "Example file notes",
          },
        },
        {
          FileName: "sample2.pdf",
          Length: 2048,
          ServerRelativeUrl: "#",
          TimeCreated: new Date(),
          ListItemAllFields: {
            Title: "Sample uploaded",
            DocumentType: "Guide",
            Notes: "Example file notes",
          },
        },
      ],
    },
  };
}

/** Maps a SharePoint people lookup value to its display name for table cells. */
function personName(value: unknown): string | undefined {
  if (typeof value === "string") return value;
  if (value && typeof value === "object" && !Array.isArray(value)) {
    const record = value as Record<string, unknown>;
    const lookup = record["LookupValue"];
    if (typeof lookup === "string") return lookup;
    const description = record["description"];
    if (typeof description === "string") return description;
  }
  return undefined;
}

/** Returns a deterministic hue from a string so status dots stay stable per row. */
function dotColor(value: SharepointChoiceRowValue): string {
  const text = String(value ?? "");
  let hash = 0;
  for (let index = 0; index < text.length; index++) hash = (hash * 31 + text.charCodeAt(index)) % 360;
  return `hsl(${hash} 70% 45%)`;
}

function multiChoiceText(value: SharepointChoiceRowValue): string {
  if (Array.isArray(value)) return value.filter((choice): choice is string => typeof choice === "string").join(", ");
  if (value === null || typeof value !== "object" || value instanceof Date) return "";
  const results = value["results"];
  return Array.isArray(results) ? results.filter((choice): choice is string => typeof choice === "string").join(", ") : "";
}

@Component({
  selector: "app-sample",
  templateUrl: "./sample.html",
  styleUrls: ["./sample.scss"],
  standalone: true,
  imports: [CommonModule, FormsModule, SharepointChoiceComponent, SharepointChoiceTable],
})
export class SampleComponent implements OnInit {
  @Input() description = "SharePoint list controls in Angular";
  @Input() context = "";

  /**
   * Fixed columns grouped under headers: ID with Title, and Created with Modified.
   * `buildColumns` rebuilds these groups (plus People) when live list metadata loads.
   */
  columns: SharepointChoiceColumn[] = [
    {
      headerName: "Item",
      className: "Accent6",
      children: [
        {
          headerName: "ID",
          field: "Id",
          width: 80,
          filter: "number",
          className: "Accent5",
          cellClicked: (row) => this.openDetails(row),
        },
        {
          headerName: "Title",
          field: "Title",
          filter: "text",
          className: "Accent3",
          cellClicked: (row: SharepointChoiceRow, target: HTMLElement | EventTarget | undefined) =>
            target instanceof HTMLElement && target.tagName === "APP-CHOICE" ? false : this.openDetails(row),
        },
      ],
    },
    {
      headerName: "Dates",
      className: "Accent8",
      children: [
        { headerName: "Created", field: "Created", filter: "date" },
        { headerName: "Modified", field: "Modified", filter: "date" },
      ],
    },
    {
      headerName: "Status",
      field: "Title",
      key: "demo-status",
      pinnable: false,
      filter: "none",
      sortable: false,
      className: "Accent1",
      cellRenderer: (value: SharepointChoiceRowValue, row: SharepointChoiceRow) =>
        this.statusDot(row["Title"] ?? value),
      headerTooltip: "Custom cellRenderer drawing a coloured dot per item",
    },
  ];
  readonly tableTabs: SharepointChoiceTabDefinition[] = [
    { tabName: "List items", className: "TabAccent3" },
    { tabName: "Recently modified", className: "TabAccent8" },
  ];
  readonly fileOptions: SharepointChoiceFileOptions = {
    extract: true,
    check: true,
    accept: ".pdf,.docx,.xlsx,.zip,.eml,.msg,.txt",
    download: true,
    uploadonly: false,
  };
  readonly documentFileOptions: SharepointChoiceFileOptions = {
    ...this.fileOptions,
    doctype: "DocumentType",
    doctypes: ["Guide", "Report", "Reference"],
    notes: "Notes",
    spec: {
      DocumentType: {
        TypeAsString: "Choice",
        InternalName: "DocumentType",
        Title: "Document type",
        Choices: ["Guide", "Report", "Reference"],
      },
      Notes: {
        TypeAsString: "Text",
        InternalName: "Notes",
        Title: "Notes",
      },
    },
  };
  /** Title suggestions come from a live SharePoint query with pattern validation. */
  readonly titleTextOptions: SharepointChoiceTextOptions = {
    pattern: "^.{2,60}$",
    search: (searchText) => this.searchCurrentTitles(searchText),
  };
  readonly demoAutocompleteTextOptions: SharepointChoiceTextOptions = {
    search: (searchText) => {
      const query = searchText.trim().toLowerCase();
      return query
        ? DEMO_AUTOCOMPLETE_OPTIONS.filter((result) =>
            String(result["AutocompleteField"]).toLowerCase().includes(query),
          )
        : [];
    },
  };
  readonly demoNoteHistory = DEMO_NOTE_HISTORY;
  /** Choice options for the item form; `none` adds an explicit null option. */
  readonly selectOptions: SharepointChoiceSelectOptions = {
    none: "(no priority)",
  };
  /** Demo-form choice filter that keeps only the colour chosen above. */
  readonly demoMultiChoiceOptions: SharepointChoiceSelectOptions = {
    filter: (choice, _index, _choices, context) => {
      const selected = context.form["ChoiceField"];
      return typeof selected !== "string" || selected === "" || choice === selected;
    },
  };
  readonly rowClicked: SharepointChoiceRowClickHandler = (row) => {
    this.statusMessage = `Selected item ${this.itemId(row) ?? "(unknown ID)"}.`;
    return true;
  };
  /**
   * Export configuration exercising the sheet name, title row, and auto-width options.
   * Selected rows win over filtered rows so partial exports stay one click away.
   */
  readonly exportOptions: SharepointChoiceExportOptions = {
    fileName: (context) => `${context.tab.replace(/[^a-z0-9]+/gi, "-").toLowerCase()}-export.xlsx`,
    sheetName: (context) => context.tab.slice(0, 31),
    title: (context) => [`${this.listTitle} – ${context.tab}`, `Exported ${new Date().toLocaleString()}`],
    sourceRows: "selected-or-filtered",
    autoWidth: true,
  };
  readonly apiMethods = ["GET", "POST", "PUT", "PATCH", "DELETE"] as const;
  readonly apiDataTypes = ["json", "text", "buffer", "none"] as const;
  readonly apiEnvironments = ["DEV", "SIT", "TST", "PRE", "LIVE", "LOCAL"] as const;

  listTitle = "";
  spConnected = false;
  loading = true;
  saving = false;
  isFormVisible = false;
  errorMessage: string | undefined;
  statusMessage: string | undefined;
  searchText = "";
  search: SharepointChoiceRowChild = {};
  selectedCount = 0;
  dirtyRowCount = 0;
  allEditing = false;
  apiModalVisible = false;
  utilityModalVisible = false;
  apiLoading = false;
  apiTenant = "";
  apiClientId = "";
  apiMode: "direct" | "mapped" = "direct";
  apiScope = "";
  apiUrl = "";
  apiEndpoint = "";
  apiEnvironment: "DEV" | "SIT" | "TST" | "PRE" | "LIVE" | "LOCAL" = "DEV";
  apiMethod = "GET";
  apiBody = "";
  apiDataType: "json" | "text" | "buffer" | "none" = "json";
  apiResult: unknown;
  apiError: string | undefined;
  apiConfigMessage: string | undefined;
  history: SharepointChoiceForm[] = [];
  historyLoading = false;
  historyRequested = false;
  historyError: string | undefined;
  siteSearchQuery = "";
  siteSearchPageSize: number | null = null;
  siteSearchResults: unknown;
  siteSearchLoading = false;
  permissionCheckPending = false;
  listReadPermission: boolean | undefined;
  folderPath = "";
  folderSubfolder = "";
  folderStart = 2;
  folderFiles: SharepointChoiceAttachment[] = [];
  folderMetadata = "{}";
  folderItemJson = '{"Title":"Sample folder item"}';
  folderItemName = "";
  folderDestination = "";
  folderLoading = false;
  folderStatus: string | undefined;
  folderError: string | undefined;
  tableData: SharepointChoiceTabs = { "List items": [] };
  fields: SharepointChoiceList = {};
  permissions: SharepointChoicePermission = { userId: 0, perms: {} };
  selectedRow: SharepointChoiceRow | undefined;
  form: SharepointChoiceForm = {};
  titleLastChange: unknown;
  titleFieldState: SharepointChoiceFieldState | undefined;
  editableFields: SampleField[] = [];
  /** Self-contained field-type demo form state; nothing here is submitted to SharePoint. */
  isDemoVisible = false;
  demoTab: "Details" | "Comments" = "Details";
  demoRo = false;
  demoForm: SharepointChoiceForm = createDemoForm();
  demoFieldStates: Record<string, SharepointChoiceFieldState> = {};
  readonly demoFields = DEMO_FIELDS;
  /** Demo-form override example: relaxes the Title metadata for one control only. */
  readonly demoTitleOverride: SharepointChoiceField = {
    ...DEMO_FIELDS["Title"]!,
    Required: true,
    MaxLength: 255,
  };

  private originalForm: SharepointChoiceForm = {};
  private readonly originalRows = new WeakMap<SharepointChoiceRow, SharepointChoiceForm>();
  private modalResolve: ((refresh: boolean) => void) | undefined;

  private readonly sharepoint: SharepointChoiceUtils;
  private readonly logger = new SharepointChoiceLogging();

  constructor(
    private readonly element: ElementRef<HTMLElement>,
    private readonly changeDetector: ChangeDetectorRef,
    private readonly refresh: SharepointChoiceRefresh,
  ) {
    this.listTitle =
      new URLSearchParams(document.location.search).get("list")?.trim() ||
      element.nativeElement.getAttribute("list")?.trim() ||
      "Demo List";
    this.description =
      this.description || element.nativeElement.getAttribute("description") || "SharePoint list controls in Angular";
    this.context = this.context || element.nativeElement.getAttribute("context") || "";
    this.sharepoint = new SharepointChoiceUtils(this.context);
  }

  async ngOnInit(): Promise<void> {
    this.spConnected = await this.sharepoint.connectionReady;
    if (this.spConnected) await this.loadList();
    else this.loadDemoList();
  }

  async loadList(): Promise<void> {
    if (!this.spConnected) return;

    this.loading = true;
    this.errorMessage = undefined;
    this.statusMessage = undefined;
    this.allEditing = false;
    this.dirtyRowCount = 0;
    this.changeDetector.markForCheck();
    void this.loadPermissions();

    try {
      const fields = await this.sharepoint.fields(this.listTitle);

      this.fields = fields;
      if (!fields["Attachments"]) {
        fields["Attachments"] = { TypeAsString: "Attachments", InternalName: "Attachments", Title: "Attachments" };
      }
      this.columns = this.buildColumns(fields);
      this.editableFields = Object.entries(fields)
        .filter(
          ([name, field]) =>
            field.TypeAsString !== undefined &&
            (name === "Attachments" || field.ReadOnlyField !== true) &&
            name.toLowerCase() !== "metainfo" &&
            name !== "ID" &&
            name !== "Id",
        )
        .map(([name, definition]) => ({ name, definition }));
      // Skip the fixed Item/Dates/People group columns and take only live schema fields.
      const dynamicSelect = this.columns
        .flatMap((column) => (column.children?.length ? column.children : [column]))
        .map((column) => column.field!.replace(".", "/"))
        .filter(Boolean);
      // Fields will auto expand if they include a nested property (e.g., Author/Title).
      const rows = await this.sharepoint.listItems<SharepointChoiceRow>(this.listTitle, {
        select: dynamicSelect,
        orderBy: { field: "Modified", ascending: false },
        pageSize: 100,
      });
      const recentThreshold = Date.now() - 30 * 24 * 60 * 60 * 1000;
      const recentlyModified = rows.filter((row) => {
        const modified = row["Modified"];
        return (
          (typeof modified === "string" || modified instanceof Date) && Date.parse(String(modified)) >= recentThreshold
        );
      });
      this.tableData = { "List items": rows, "Recently modified": recentlyModified };
      this.dirtyRowCount = 0;
      for (const row of rows) this.originalRows.set(row, structuredClone(this.formFromRow(row)));
    } catch (error: unknown) {
      this.reportError(error);
    } finally {
      this.loading = false;
      this.changeDetector.detectChanges();
    }
  }

  updateSearch(): void {
    const title = this.searchText.trim();
    this.search = title ? { Title: title } : {};
  }

  /**
   * Async title suggestions from live SharePoint list data. Falls back to the rows
   * already loaded in the table when the query fails, so the picker keeps working offline.
   */
  async searchCurrentTitles(searchText: string): Promise<SharepointChoiceSearchResult[]> {
    const query = searchText.trim();
    if (!query) return [];

    if (!this.spConnected) return this.matchLoadedTitles(query);

    const escaped = query.replace(/'/g, "''");
    const rows = await this.sharepoint.listItems<SharepointChoiceRow>(this.listTitle, {
      select: ["Id", "Title"],
      filter: `substringof('${escaped}',Title)`,
      pageSize: 10,
    });
    return rows
      .filter((row) => typeof row["Title"] === "string")
      .map((row) => ({ Id: this.itemId(row), Title: String(row["Title"]) }));
  }

  onChoiceChange(event: SharepointChoiceChangeEvent): void {
    if (event.field === "Title") this.titleLastChange = event.value;
  }

  onChoiceStateChange(event: SharepointChoiceFieldStateEvent): void {
    if (event.field === "Title") this.titleFieldState = event.state;
  }

  onSelected(event: { data: SharepointChoiceRow[]; tab: string | undefined }): void {
    this.selectedCount = event.data.length;
  }

  onRowStateChange(_event: SharepointChoiceRowStateChangeEvent): void {
    this.dirtyRowCount = this.dirtyRows().length;
  }

  onCleared(): void {
    this.searchText = "";
    this.search = {};
  }

  onClicked(event: { row: SharepointChoiceRow; target: HTMLElement | EventTarget | undefined }): void {
    this.statusMessage = `Table action received for item ${this.itemId(event.row) ?? "(unknown ID)"}.`;
  }

  startNewItem(): void {
    if (!this.spConnected) return;

    this.form = { Title: "", Attachments: { results: [] } };
    this.originalForm = {};
    this.titleLastChange = undefined;
    this.titleFieldState = undefined;
    this.isFormVisible = true;
    this.statusMessage = undefined;
  }

  /** Opens the self-contained demo form covering every supported field type. */
  startDemo(): void {
    this.demoForm = createDemoForm();
    this.demoFieldStates = {};
    this.demoTab = "Details";
    this.isDemoVisible = true;
    this.statusMessage = undefined;
  }

  closeDemo(): void {
    this.isDemoVisible = false;
  }

  /** Records the latest state event per demo field so validation can be summarised. */
  onDemoStateChange(event: SharepointChoiceFieldStateEvent): void {
    this.demoFieldStates[event.field] = event.state;
  }

  /**
   * Demonstrates SharepointChoiceRefresh: mutate the shared demo form in place, then
   * notify every app-choice bound to the same form reference so OnPush views update.
   */
  stampDemoTitle(): void {
    this.demoForm["Title"] = `Stamped ${new Date().toLocaleTimeString()}`;
    this.refresh.refreshForm(this.demoForm, "Title");
    this.statusMessage = "Demo Title updated in place and broadcast through SharepointChoiceRefresh.";
  }

  /** Clears the demo form back to its initial values using a spec-aware refresh. */
  resetDemo(): void {
    const fresh = createDemoForm();
    for (const key of Object.keys(this.demoForm)) delete this.demoForm[key];
    Object.assign(this.demoForm, fresh);
    this.demoFieldStates = {};
    this.demoTab = "Details";
    this.refresh.refresh({ form: this.demoForm, spec: this.demoFields });
  }

  async editSelectedItem(): Promise<void> {
    if (!this.spConnected) return;

    const row = this.selectedRow;
    const id = row ? this.itemId(row) : undefined;
    if (id === undefined) {
      this.errorMessage = "The selected row does not contain a valid SharePoint item ID.";
      return;
    }

    try {
      const item = await this.sharepoint.data(id, this.listTitle);
      this.form = item;
      this.originalForm = structuredClone(item);
      this.isFormVisible = true;
      this.closeDetails();
      this.errorMessage = undefined;
    } catch (error: unknown) {
      this.reportError(error);
    } finally {
      this.changeDetector.markForCheck();
    }
  }

  async saveItem(): Promise<void> {
    if (!this.spConnected) return;

    this.saving = true;
    this.errorMessage = undefined;
    try {
      const id = await this.sharepoint.save(this.form, this.originalForm, this.listTitle);
      this.isFormVisible = false;
      await this.loadList();
      this.statusMessage = `Saved item ${id}.`;
    } catch (error: unknown) {
      this.reportError(error);
    } finally {
      this.saving = false;
      this.changeDetector.detectChanges();
    }
  }

  async saveInlineChanges(): Promise<void> {
    const dirtyRows = this.dirtyRows();
    if (dirtyRows.some((row) => !row._editState?.complete || !row._editState.valid)) {
      this.errorMessage = "Correct invalid inline edits before saving.";
      return;
    }
    if (!this.spConnected) {
      this.statusMessage = `${dirtyRows.length} row${dirtyRows.length === 1 ? "" : "s"} dirty in the local demo; nothing was saved.`;
      for (const row of dirtyRows) {
        row._editState = undefined;
        this.originalRows.set(row, structuredClone(this.formFromRow(row)));
      }
      this.tableData = { ...this.tableData };
      this.dirtyRowCount = 0;
      this.changeDetector.detectChanges();
      return;
    }

    this.saving = true;
    this.errorMessage = undefined;
    try {
      for (const row of dirtyRows) {
        const original = this.originalRows.get(row);
        if (!original) throw new Error(`No original values were retained for item ${this.itemId(row) ?? "unknown"}.`);
        await this.sharepoint.save(this.formFromRow(row), original, this.listTitle);
      }
      await this.loadList();
      this.statusMessage = `Saved ${dirtyRows.length} inline edit${dirtyRows.length === 1 ? "" : "s"}.`;
    } catch (error: unknown) {
      this.reportError(error);
    } finally {
      this.saving = false;
      this.changeDetector.detectChanges();
    }
  }

  cancelForm(): void {
    this.isFormVisible = false;
  }

  openDetails = (row: SharepointChoiceRow): Promise<boolean> =>
    new Promise((resolve) => {
      this.selectedRow = row;
      this.history = this.spConnected ? [] : createDemoHistory(row);
      this.historyRequested = !this.spConnected;
      this.historyError = undefined;
      this.modalResolve = resolve;
      this.changeDetector.detectChanges();
    });

  closeDetails(): void {
    const resolve = this.modalResolve;
    this.modalResolve = undefined;
    this.selectedRow = undefined;
    this.history = [];
    this.historyRequested = false;
    this.historyError = undefined;
    resolve?.(false);
    this.changeDetector.detectChanges();
  }

  async loadHistory(): Promise<void> {
    if (!this.spConnected) return;

    const id = this.selectedRow ? this.itemId(this.selectedRow) : undefined;
    if (id === undefined || this.historyLoading) return;
    this.history = [];
    this.historyRequested = true;
    this.historyError = undefined;
    this.historyLoading = true;
    this.changeDetector.markForCheck();
    try {
      this.history = await this.sharepoint.version(id, this.listTitle, this.fields);
      this.errorMessage = undefined;
    } catch (error: unknown) {
      this.historyError = error instanceof Error ? error.message : String(error);
      this.reportError(error);
    } finally {
      this.historyLoading = false;
      this.changeDetector.detectChanges();
    }
  }

  openApiModal(): void {
    this.apiModalVisible = true;
    this.apiError = undefined;
    this.apiResult = undefined;
  }

  closeApiModal(): void {
    this.apiModalVisible = false;
  }

  openUtilitiesModal(): void {
    this.utilityModalVisible = true;
  }

  closeUtilitiesModal(): void {
    this.utilityModalVisible = false;
  }

  async loadApiConfiguration(file: File | undefined): Promise<void> {
    if (!this.spConnected) return;
    if (!file) return;

    this.apiConfigMessage = undefined;
    try {
      const value: unknown = JSON.parse(await file.text());
      if (!this.isRecord(value)) throw new TypeError("The uploaded configuration must be a JSON object.");
      const tenant = value["tenancy"];
      const clientId = value["graphClient"];
      if (typeof tenant === "string") this.apiTenant = tenant;
      if (typeof clientId === "string") this.apiClientId = clientId;
      this.apiConfigMessage = "Configuration loaded. Confirm the API URL and scope before making a request.";
    } catch (error: unknown) {
      this.apiConfigMessage = error instanceof Error ? error.message : String(error);
    } finally {
      this.changeDetector.markForCheck();
    }
  }

  async callApi(): Promise<void> {
    if (this.apiMode === "mapped" && !this.spConnected) return;
    if (this.apiLoading) return;

    this.apiLoading = true;
    this.apiError = undefined;
    this.apiResult = undefined;
    try {
      const body = this.apiBody.trim() ? (JSON.parse(this.apiBody) as unknown) : undefined;
      this.apiResult =
        this.apiMode === "mapped"
          ? await this.sharepoint.msalApi(
              this.apiEndpoint,
              this.apiScope,
              this.apiMethod,
              body,
              this.apiDataType,
              this.apiEnvironment,
            )
          : await this.sharepoint.callApi(
              this.apiTenant || undefined,
              this.apiClientId || undefined,
              this.apiScope || undefined,
              this.apiUrl || undefined,
              this.apiMethod,
              body,
              this.apiDataType,
            );
    } catch (error: unknown) {
      this.apiError = error instanceof Error ? error.message : String(error);
    } finally {
      this.apiLoading = false;
      this.changeDetector.markForCheck();
    }
  }

  async searchSite(): Promise<void> {
    if (!this.spConnected) return;

    if (!this.siteSearchQuery.trim()) {
      this.errorMessage = "Enter a SharePoint search query.";
      return;
    }
    if (
      this.siteSearchPageSize !== null &&
      (!Number.isSafeInteger(this.siteSearchPageSize) || this.siteSearchPageSize < 1)
    ) {
      this.errorMessage = "Search page size must be a positive whole number.";
      return;
    }
    this.siteSearchLoading = true;
    this.errorMessage = undefined;
    try {
      const query = this.siteSearchQuery.trim();
      this.siteSearchResults =
        this.siteSearchPageSize === null
          ? await this.sharepoint.search(query)
          : await this.sharepoint.search(query, this.siteSearchPageSize);
    } catch (error: unknown) {
      this.reportError(error);
    } finally {
      this.siteSearchLoading = false;
      this.changeDetector.markForCheck();
    }
  }

  async checkListReadPermission(): Promise<void> {
    if (!this.spConnected) return;

    this.permissionCheckPending = true;
    this.listReadPermission = undefined;
    this.errorMessage = undefined;
    try {
      const list = this.sharepoint.sp.web.lists.getByTitle(this.listTitle);
      const allowed = await this.sharepoint.hasPermission(list, [PermissionKind.ViewListItems]);
      this.listReadPermission = allowed;
    } catch (error: unknown) {
      this.reportError(error);
    } finally {
      this.permissionCheckPending = false;
      this.changeDetector.markForCheck();
    }
  }

  private async loadPermissions(): Promise<void> {
    try {
      this.permissions = await this.sharepoint.permissions();
    } catch (error: unknown) {
      this.reportError(error);
    } finally {
      this.changeDetector.detectChanges();
    }
  }

  async loadFolderRoot(): Promise<void> {
    if (!this.spConnected) return;

    try {
      this.folderPath = await this.sharepoint.getRoot(this.listTitle);
      this.folderError = undefined;
    } catch (error: unknown) {
      this.reportFolderError(error);
    } finally {
      this.changeDetector.markForCheck();
    }
  }

  async ensureFolderPath(): Promise<void> {
    if (!this.spConnected) return;

    if (!this.folderPath.trim()) {
      this.folderError = "Enter a server-relative folder path.";
      return;
    }
    this.folderLoading = true;
    try {
      await this.sharepoint.ensurePath(this.folderPath, this.folderStart);
      this.folderError = undefined;
      this.folderStatus = `Folder path is available: ${this.folderPath}`;
    } catch (error: unknown) {
      this.reportFolderError(error);
    } finally {
      this.folderLoading = false;
      this.changeDetector.markForCheck();
    }
  }

  async loadFolderFiles(): Promise<void> {
    if (!this.spConnected) return;

    if (!this.folderPath.trim()) {
      this.folderError = "Enter a server-relative folder path.";
      return;
    }
    this.folderLoading = true;
    try {
      this.folderFiles = await this.sharepoint.getFiles(this.folderPath, this.folderSubfolder || undefined);
      this.folderError = undefined;
      this.folderStatus = `Loaded ${this.folderFiles.length} file${this.folderFiles.length === 1 ? "" : "s"}.`;
    } catch (error: unknown) {
      this.reportFolderError(error);
    } finally {
      this.folderLoading = false;
      this.changeDetector.markForCheck();
    }
  }

  async saveFolderFiles(fileList: FileList | null): Promise<void> {
    if (!this.spConnected) return;

    if (!this.folderPath.trim()) {
      this.folderError = "Enter a server-relative folder path.";
      return;
    }
    try {
      const files: SharepointChoiceAttachment[] = await Promise.all(
        Array.from(fileList ?? []).map(async (file) => ({
          FileName: file.name,
          Data: await file.arrayBuffer(),
        })),
      );
      const metadataValue: unknown = JSON.parse(this.folderMetadata);
      if (!this.isRecord(metadataValue)) throw new TypeError("Folder metadata must be a JSON object.");
      await this.sharepoint.saveFiles(
        this.folderPath,
        this.folderSubfolder || undefined,
        undefined,
        { results: files },
        metadataValue,
      );
      this.folderError = undefined;
      await this.loadFolderFiles();
      this.folderStatus = `Uploaded ${files.length} file${files.length === 1 ? "" : "s"} and saved folder metadata.`;
    } catch (error: unknown) {
      this.reportFolderError(error);
    } finally {
      this.changeDetector.markForCheck();
    }
  }

  async moveFolder(): Promise<void> {
    if (!this.spConnected) return;

    if (!this.folderPath.trim() || !this.folderDestination.trim()) {
      this.folderError = "Enter both source and destination folder paths.";
      return;
    }
    this.folderLoading = true;
    try {
      const movedPath = await this.sharepoint.relocateFolder(this.folderPath, this.folderDestination);
      this.folderStatus = movedPath ? `Folder moved to ${movedPath}.` : "Source and destination are the same folder.";
      this.folderError = undefined;
    } catch (error: unknown) {
      this.reportFolderError(error);
    } finally {
      this.folderLoading = false;
      this.changeDetector.markForCheck();
    }
  }

  async saveFolderItem(): Promise<void> {
    if (!this.spConnected) return;

    if (!this.folderPath.trim()) {
      this.folderError = "Enter a server-relative folder path.";
      return;
    }
    try {
      const itemValue: unknown = JSON.parse(this.folderItemJson);
      if (!this.isRecord(itemValue)) throw new TypeError("Folder item data must be a JSON object.");
      const result = await this.sharepoint.saveFolderListItem(
        { ...itemValue },
        {},
        this.listTitle,
        this.folderPath,
        this.folderItemName ? { leafName: this.folderItemName } : undefined,
      );
      this.folderStatus = `Saved item ${result.id} at ${result.folderPath}.`;
      this.folderError = undefined;
    } catch (error: unknown) {
      this.reportFolderError(error);
    } finally {
      this.changeDetector.markForCheck();
    }
  }

  itemId(row: SharepointChoiceRow): number | undefined {
    const id = row["Id"];
    return typeof id === "number" && Number.isInteger(id) ? id : undefined;
  }

  /** Tracks field-name keyed loops in the demo validation summary. */
  trackFieldName(_index: number, item: { key: string }): string {
    return item.key;
  }

  /** Coloured status dot driven by a custom cell renderer returning HTML Element. */
  statusDot(value: SharepointChoiceRowValue): HTMLElement {
    const color = dotColor(value);
    const label = String(value ?? "").replace(/[<>&"]/g, "");
    // needs to be html node
    let htmlNode = document.createElement("span");
    htmlNode.title = label;
    htmlNode.style.display = "inline-block";
    htmlNode.style.width = "12px";
    htmlNode.style.height = "12px";
    htmlNode.style.borderRadius = "50%";
    htmlNode.style.background = color;
    htmlNode.style.verticalAlign = "middle";
    return htmlNode;
  }

  /** Renders a person lookup value as text for the expanded Author/Editor columns. */
  personCell(value: SharepointChoiceRowValue): string {
    const name = personName(value);
    return name === undefined ? "" : name.replace(/[<>&"]/g, "");
  }

  /** Renders SharePoint URL values as safe, clickable links. */
  urlCell(value: SharepointChoiceRowValue): Node {
    const record = this.isRecord(value) ? value : undefined;
    const rawUrl = typeof value === "string" ? value : typeof record?.["Url"] === "string" ? record["Url"] : "";
    const description = typeof record?.["Description"] === "string" ? record["Description"] : "";
    let url: URL;
    try {
      url = new URL(rawUrl, document.location.href);
    } catch {
      const fallback = document.createElement("span");
      fallback.textContent = description || rawUrl;
      return fallback;
    }

    if (!rawUrl || (url.protocol !== "http:" && url.protocol !== "https:")) {
      const fallback = document.createElement("span");
      fallback.textContent = description || rawUrl;
      return fallback;
    }

    const link = document.createElement("a");
    link.href = url.href;
    link.textContent = description || rawUrl;
    link.target = "_blank";
    link.rel = "noopener noreferrer";
    return link;
  }

  /** Renders geolocation values as coordinates linked to Bing Maps. */
  geolocationCell(value: SharepointChoiceRowValue): Node {
    const record = this.isRecord(value) ? value : undefined;
    const latitude = this.coordinate(record?.["Latitude"], -90, 90);
    const longitude = this.coordinate(record?.["Longitude"], -180, 180);
    const label = latitude === undefined || longitude === undefined ? "" : `${latitude}, ${longitude}`;
    if (!label) {
      const fallback = document.createElement("span");
      fallback.textContent =
        value == null ? "" : typeof value === "object" ? (JSON.stringify(value) ?? "") : String(value);
      return fallback;
    }

    const link = document.createElement("a");
    link.href = `https://www.bing.com/maps?cp=${encodeURIComponent(`${latitude}~${longitude}`)}`;
    link.textContent = label;
    link.title = "Open coordinates in Bing Maps";
    link.target = "_blank";
    link.rel = "noopener noreferrer";
    return link;
  }

  private buildColumns(fields: SharepointChoiceList): SharepointChoiceColumn[] {
    const fixedFields = new Set(["id", "title", "created", "modified"]);
    const dynamicColumns = Object.entries(fields).flatMap(([name, definition]): SharepointChoiceColumn[] => {
      const type = definition.TypeAsString;
      const filter =
        type === "DateTime"
          ? "date"
          : type === "Number" || type === "Currency" || type === "Integer"
            ? "number"
            : type === "Boolean" || type === "Choice"
              ? "select"
              : type === "MultiChoice"
                ? "split"
                : type === "Text" ||
                    type === "Note" ||
                    type === "URL" ||
                    type === "Lookup" ||
                    type === "LookupMulti" ||
                    type === "User" ||
                    type === "UserMulti" ||
                    type === "Geolocation"
                  ? "text"
                  : undefined;

      if (
        !filter ||
        (definition.ReadOnlyField === true && type !== "Attachments") ||
        (!this.spConnected &&
          (type === "Lookup" || type === "LookupMulti" || type === "User" || type === "UserMulti")) ||
        name.toLowerCase() === "metainfo" ||
        fixedFields.has(name.toLowerCase()) ||
        name.startsWith("_")
      ) {
        return [];
      }

      return [
        {
          headerName: definition.Title || name,
          field: name,
          filter,
          spec: definition,
          ...(type === "URL" ? { cellRenderer: (value: SharepointChoiceRowValue) => this.urlCell(value) } : {}),
          ...(type === "MultiChoice" ? { cellRenderer: (value: SharepointChoiceRowValue) => multiChoiceText(value) } : {}),
          ...(type === "Geolocation"
            ? { cellRenderer: (value: SharepointChoiceRowValue) => this.geolocationCell(value) }
            : {}),
          headerTooltip: `${type} field (${name})`,
        },
      ];
    });

    // Keep the grouped Item/Dates headers but attach specs and renderers to live metadata.
    const titleEditable = fields["Title"]?.ReadOnlyField !== true && fields["Title"]?.TypeAsString !== undefined;
    const fixedColumns: SharepointChoiceColumn[] = [
      {
        headerName: "Item",
        className: "Accent6",
        children: [
          {
            headerName: "ID",
            field: "Id",
            width: 80,
            filter: "number",
            className: "Accent5",
            cellClicked: (row) => this.openDetails(row),
          },
          {
            headerName: "Title",
            field: "Title",
            filter: "text",
            className: "Accent3",
            ...(titleEditable ? { spec: fields["Title"] } : {}),
            cellClicked: (row: SharepointChoiceRow, target: HTMLElement | EventTarget | undefined) =>
              target instanceof HTMLElement && target.tagName === "APP-CHOICE" ? false : this.openDetails(row),
          },
        ],
      },
      {
        headerName: "Dates",
        className: "Accent8",
        children: [
          { headerName: "Created", field: "Created", filter: "date" },
          { headerName: "Modified", field: "Modified", filter: "date" },
        ],
      },
      {
        headerName: "Status",
        field: "Title",
        key: "demo-status",
        pinnable: false,
        filter: "none",
        sortable: false,
        className: "Accent1",
        cellRenderer: (value, row) => this.statusDot(row["Title"] ?? value),
        headerTooltip: "Custom cellRenderer drawing a coloured dot per item",
      },
      {
        headerName: "People",
        className: "Accent3",
        children: [
          {
            headerName: "Created by",
            field: "Author.Title",
            filter: "text",
            headerTooltip: "Expanded Author lookup shown for each row",
          },
          {
            headerName: "Modified by",
            field: "Editor.Title",
            filter: "text",
            headerTooltip: "Expanded Editor lookup shown for each row",
          },
        ],
      },
    ];
    return [...fixedColumns, ...dynamicColumns];
  }

  private reportError(error: unknown): void {
    this.errorMessage = error instanceof Error ? error.message : String(error);
    this.logger.handleError(error);
  }

  private formFromRow(row: SharepointChoiceRow): SharepointChoiceForm {
    return Object.fromEntries(Object.entries(row).filter(([key]) => !key.startsWith("_")));
  }

  private loadDemoList(): void {
    this.listTitle = "Demo List";
    const rows = structuredClone(DEMO_LIST);
    this.fields = DEMO_FIELDS;
    this.columns = this.buildColumns(this.fields);
    this.editableFields = Object.entries(this.fields)
      .filter(([name, field]) => field.TypeAsString !== undefined && !["ID", "Id"].includes(name))
      .map(([name, definition]) => ({ name, definition }));
    this.tableData = {
      "List items": rows,
      "Recently modified": rows.filter((row) => {
        const modified = row["Modified"];
        return (
          (typeof modified === "string" || modified instanceof Date) &&
          Date.now() - Date.parse(String(modified)) < 30 * 24 * 60 * 60 * 1000
        );
      }),
    };
    this.dirtyRowCount = 0;
    for (const row of rows) this.originalRows.set(row, structuredClone(this.formFromRow(row)));
    this.loading = false;
    this.changeDetector.detectChanges();
  }

  private matchLoadedTitles(query: string): SharepointChoiceSearchResult[] {
    const lower = query.toLowerCase();
    const matches: SharepointChoiceSearchResult[] = [];
    for (const row of this.tableData["List items"]) {
      const title = row["Title"];
      if (typeof title !== "string" || !title.toLowerCase().includes(lower)) continue;

      const id = this.itemId(row);
      matches.push({ ...(id === undefined ? {} : { Id: id }), Title: title });
      if (matches.length === 10) break;
    }
    return matches;
  }

  private dirtyRows(): SharepointChoiceRow[] {
    return [
      ...new Set(
        Object.values(this.tableData)
          .flat()
          .filter((row) => row._editState?.dirty),
      ),
    ];
  }

  private isRecord(value: unknown): value is Record<string, unknown> {
    return typeof value === "object" && value !== null && !Array.isArray(value);
  }

  private coordinate(value: unknown, min: number, max: number): number | undefined {
    if ((typeof value !== "number" && typeof value !== "string") || String(value).trim() === "") return undefined;
    const coordinate = Number(value);
    return Number.isFinite(coordinate) && coordinate >= min && coordinate <= max ? coordinate : undefined;
  }

  private reportFolderError(error: unknown): void {
    this.folderError = error instanceof Error ? error.message : String(error);
    this.logger.handleError(error);
  }
}
