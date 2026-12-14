import { ChangeDetectorRef, Component, ElementRef, Input, OnInit } from "@angular/core";
import { CommonModule } from "@angular/common";
import { FormsModule } from "@angular/forms";
import {
  SharepointChoiceComponent,
  SharepointChoiceLogging,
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
  SharepointChoiceSearchResult,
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

  columns: SharepointChoiceColumn[] = [
    { headerName: "ID", field: "Id", width: 80, filter: "number", cellClicked: (row) => this.openDetails(row) },
    {
      headerName: "Title",
      field: "Title",
      filter: "text",
      cellClicked: (row: SharepointChoiceRow, target: HTMLElement | EventTarget | undefined) =>
        target instanceof HTMLElement && target.tagName === "APP-CHOICE" ? false : this.openDetails(row),
    },
    { headerName: "Created", field: "Created", filter: "date" },
    { headerName: "Modified", field: "Modified", filter: "date" },
  ];
  readonly exportOptions: SharepointChoiceExportOptions = {
    fileName: (context) => `${context.tab}.xlsx`,
    sourceRows: "selected-or-filtered",
  };
  readonly fileOptions: SharepointChoiceFileOptions = {
    extract: true,
    check: true,
    accept: ".pdf,.docx,.xlsx,.zip,.eml,.msg,.txt",
    download: true,
    uploadonly: false,
  };
  readonly titleTextOptions: SharepointChoiceTextOptions = {
    search: (searchText) => this.searchCurrentTitles(searchText),
  };
  readonly rowClicked: SharepointChoiceRowClickHandler = (row) => {
    this.statusMessage = `Selected item ${this.itemId(row) ?? "(unknown ID)"}.`;
    return true;
  };
  readonly apiMethods = ["GET", "POST", "PUT", "PATCH", "DELETE"] as const;
  readonly apiDataTypes = ["json", "text", "buffer", "none"] as const;
  readonly apiEnvironments = ["DEV", "SIT", "TST", "PRE", "LIVE", "LOCAL"] as const;

  listTitle = new URLSearchParams(document.location.search).get("list")?.trim() || "List";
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
  private originalForm: SharepointChoiceForm = {};
  private readonly originalRows = new WeakMap<SharepointChoiceRow, SharepointChoiceForm>();
  private modalResolve: ((refresh: boolean) => void) | undefined;

  private readonly sharepoint: SharepointChoiceUtils;
  private readonly logger = new SharepointChoiceLogging();

  constructor(
    element: ElementRef<HTMLElement>,
    private readonly changeDetector: ChangeDetectorRef,
  ) {
    this.description =
      this.description || element.nativeElement.getAttribute("description") || "SharePoint list controls in Angular";
    this.context = this.context || element.nativeElement.getAttribute("context") || "";
    this.sharepoint = new SharepointChoiceUtils(this.context);
  }

  async ngOnInit(): Promise<void> {
    await this.loadList();
  }

  async loadList(): Promise<void> {
    this.loading = true;
    this.errorMessage = undefined;
    this.statusMessage = undefined;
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
      const select = ["Id", "Title", "Created", "Modified", ...this.columns.slice(4).map((column) => column.field!)];
      const rows = await this.sharepoint.listItems<SharepointChoiceRow>(this.listTitle, {
        select,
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

  searchCurrentTitles(searchText: string): SharepointChoiceSearchResult[] {
    const query = searchText.trim().toLowerCase();
    if (!query) return [];

    const matches: SharepointChoiceSearchResult[] = [];
    for (const row of this.tableData["List items"]) {
      const title = row["Title"];
      if (typeof title !== "string" || !title.toLowerCase().includes(query)) continue;

      const id = this.itemId(row);
      matches.push({ ...(id === undefined ? {} : { Id: id }), Title: title });
      if (matches.length === 10) break;
    }
    return matches;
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
    this.form = { Title: "", Attachments: { results: [] } };
    this.originalForm = {};
    this.titleLastChange = undefined;
    this.titleFieldState = undefined;
    this.isFormVisible = true;
    this.statusMessage = undefined;
  }

  async editSelectedItem(): Promise<void> {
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
    }
  }

  async saveItem(): Promise<void> {
    if (this.saving) return;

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
      this.history = [];
      this.historyRequested = false;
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
    }
  }

  async callApi(): Promise<void> {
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
    try {
      this.folderPath = await this.sharepoint.getRoot(this.listTitle);
      this.folderError = undefined;
    } catch (error: unknown) {
      this.reportFolderError(error);
    }
  }

  async ensureFolderPath(): Promise<void> {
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
    }
  }

  async moveFolder(): Promise<void> {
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
    }
  }

  itemId(row: SharepointChoiceRow): number | undefined {
    const id = row["Id"];
    return typeof id === "number" && Number.isInteger(id) ? id : undefined;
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
          headerTooltip: `${type} field (${name})`,
        },
      ];
    });

    const fixedColumns = this.columns
      .slice(0, 4)
      .map((column) =>
        column.field === "Title" &&
        fields["Title"]?.ReadOnlyField !== true &&
        fields["Title"]?.TypeAsString !== undefined
          ? { ...column, spec: fields["Title"] }
          : column,
      );
    return [...fixedColumns, ...dynamicColumns];
  }

  private reportError(error: unknown): void {
    this.errorMessage = error instanceof Error ? error.message : String(error);
    this.logger.handleError(error);
  }

  private formFromRow(row: SharepointChoiceRow): SharepointChoiceForm {
    return Object.fromEntries(Object.entries(row).filter(([key]) => !key.startsWith("_")));
  }

  private dirtyRows(): SharepointChoiceRow[] {
    return [...new Set(Object.values(this.tableData).flat().filter((row) => row._editState?.dirty))];
  }

  private isRecord(value: unknown): value is Record<string, unknown> {
    return typeof value === "object" && value !== null && !Array.isArray(value);
  }

  private reportFolderError(error: unknown): void {
    this.folderError = error instanceof Error ? error.message : String(error);
    this.logger.handleError(error);
  }
}
