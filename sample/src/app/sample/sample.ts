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
  SharepointChoiceExportOptions,
  SharepointChoiceField,
  SharepointChoiceFileOptions,
  SharepointChoiceForm,
  SharepointChoiceList,
  SharepointChoicePermission,
  SharepointChoiceRow,
  SharepointChoiceRowChild,
  SharepointChoiceRowClickHandler,
  SharepointChoiceTabs,
  SharepointChoiceColumn,
} from "sharepoint-choice";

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
    { headerName: "ID", field: "Id", width: 80, filter: "number" },
    {
      headerName: "Title",
      field: "Title",
      filter: "text",
      cellClicked: (row: SharepointChoiceRow) => this.openDetails(row),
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
  readonly rowClicked: SharepointChoiceRowClickHandler = (row) => {
    this.statusMessage = `Selected item ${this.itemId(row) ?? "(unknown ID)"}.`;
    return true;
  };

  listTitle = new URLSearchParams(document.location.search).get("list")?.trim() || "List";
  loading = true;
  saving = false;
  isFormVisible = false;
  errorMessage: string | undefined;
  statusMessage: string | undefined;
  searchText = "";
  search: SharepointChoiceRowChild = {};
  selectedCount = 0;
  tableData: SharepointChoiceTabs = { "List items": [] };
  fields: SharepointChoiceList = {};
  permissions: SharepointChoicePermission = { userId: 0, perms: {} };
  selectedRow: SharepointChoiceRow | undefined;
  form: SharepointChoiceForm = {};
  editableFields: SampleField[] = [];
  private originalForm: SharepointChoiceForm = {};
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

    try {
      const [fields, permissions] = await Promise.all([
        this.sharepoint.fields(this.listTitle),
        this.sharepoint.permissions(),
      ]);

      this.fields = fields;
      this.columns = this.buildColumns(fields);
      this.editableFields = Object.entries(fields)
        .filter(
          ([name, field]) =>
            field.ReadOnlyField !== true && field.TypeAsString !== undefined && name !== "ID" && name !== "Id",
        )
        .map(([name, definition]) => ({ name, definition }));
      this.permissions = permissions;
      const select = ["Id", "Title", "Created", "Modified", ...this.columns.slice(4).map((column) => column.field!)];
      const rows = await this.sharepoint.listItems<SharepointChoiceRow>(this.listTitle, {
        select,
        orderBy: { field: "Modified", ascending: false },
        pageSize: 100,
      });
      this.tableData = { "List items": rows };
    } catch (error: unknown) {
      this.reportError(error);
    } finally {
      this.loading = false;
      this.changeDetector.markForCheck();
    }
  }

  updateSearch(): void {
    const title = this.searchText.trim();
    this.search = title ? { Title: title } : {};
  }

  onSelected(event: { data: SharepointChoiceRow[]; tab: string | undefined }): void {
    this.selectedCount = event.data.length;
  }

  onCleared(): void {
    this.searchText = "";
    this.search = {};
  }

  onClicked(event: { row: SharepointChoiceRow; target: HTMLElement | EventTarget | undefined }): void {
    this.statusMessage = `Table action received for item ${this.itemId(event.row) ?? "(unknown ID)"}.`;
  }

  startNewItem(): void {
    this.form = { Title: "" };
    this.originalForm = {};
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

  cancelForm(): void {
    this.isFormVisible = false;
  }

  openDetails = (row: SharepointChoiceRow): Promise<boolean> =>
    new Promise((resolve) => {
      this.selectedRow = row;
      this.modalResolve = resolve;
      this.changeDetector.detectChanges();
    });

  closeDetails(): void {
    const resolve = this.modalResolve;
    this.modalResolve = undefined;
    this.selectedRow = undefined;
    resolve?.(false);
    this.changeDetector.detectChanges();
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
                : type === "Text" || type === "Note" || type === "URL"
                  ? "text"
                  : undefined;

      if (!filter || definition.ReadOnlyField === true || fixedFields.has(name.toLowerCase()) || name.startsWith("_")) {
        return [];
      }

      return [
        {
          headerName: definition.Title || name,
          field: name,
          filter,
          headerTooltip: `${type} field (${name})`,
        },
      ];
    });

    return [...this.columns.slice(0, 4), ...dynamicColumns];
  }

  private reportError(error: unknown): void {
    this.errorMessage = error instanceof Error ? error.message : String(error);
    this.logger.handleError(error);
  }
}
