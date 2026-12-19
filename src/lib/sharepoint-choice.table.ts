import {
  Component,
  Input,
  ErrorHandler,
  EventEmitter,
  Output,
  ChangeDetectorRef,
  ChangeDetectionStrategy,
  ElementRef,
  AfterViewInit,
  OnInit,
  OnDestroy,
  ViewChild,
} from "@angular/core";
import { CommonModule } from "@angular/common";
import { FormsModule } from "@angular/forms";
import {
  SharepointChoiceColumn,
  SharepointChoiceTabs,
  SharepointChoiceTabDefinition,
  SharepointChoiceRow,
  SharepointChoiceForm,
  SharepointChoiceField,
  SharepointChoiceList,
  SharepointChoiceRowChild,
  SharepointChoiceExportColumn,
  SharepointChoiceExportContext,
  SharepointChoiceExportOptions,
  ExcelIcon,
  SharepointChoiceRowValue,
  SharepointChoiceRowClickHandler,
  SharepointChoiceHyperlinkRowHandler,
  SharepointChoiceChangeEvent,
  SharepointChoiceFieldState,
  SharepointChoiceFieldStateEvent,
  SharepointChoiceRowEditState,
  SharepointChoiceRowStateChangeEvent,
} from "./sharepoint-choice.models";
import { SharepointChoiceComponent } from "./sharepoint-choice.component";
import { SharepointChoiceLogging } from "./sharepoint-choice.logging";
import { SharepointChoiceRender, SharepointChoiceRenderContent } from "./sharepoint-choice.render";
import { isRecord } from "./sharepoint-choice.utils";
import { Workbook } from "devextreme-exceljs-fork";

/** Per-tab lists of column identities hidden from the table. */
interface SharepointChoiceHide {
  [tabName: string]: string[];
}

/** Per-tab ordered sort rules; earlier entries take precedence over later ones. */
interface SharepointChoiceSort {
  [tabName: string]: {
    /** Sort direction for this field. */
    direction: "asc" | "desc";
    /** Column field name; nested fields may use dot notation. */
    field: string;
  }[];
}

/**
 * Per-tab, per-field filters. `equals` accepts one value or a list of string
 * choices; `contains` is case-insensitive; `greater` and `less` are inclusive
 * numeric/date bounds. The special value `"(blanks)"` matches empty fields.
 */
interface SharepointChoiceFilter {
  [tabName: string]: {
    [fieldName: string]: {
      /** Scalar value (compared by string form), or any listed string value. */
      equals?: Array<string> | string | number | boolean | Date | null;
      /** Case-insensitive substring match. */
      contains?: string | null;
      /** Inclusive lower numeric/date bound. */
      greater?: number | Date | null;
      /** Inclusive upper numeric/date bound. */
      less?: number | Date | null;
    };
  };
}

/** Filter operation supported by the table's column filter controls. */
type SharepointChoiceFilterOperation = "equals" | "contains" | "greater" | "less";

/** Per-tab ordered column identities used to arrange columns. */
interface SharepointChoiceOrder {
  [tabName: string]: string[];
}

type SharepointChoicePinSide = "left" | "right";
type SharepointChoicePinSides = Record<string, Record<string, SharepointChoicePinSide>>;

/** Values that can appear in a column's distinct-value filter choices. */
type SharepointChoiceDistinctValue = Exclude<SharepointChoiceRowValue, null | undefined>;

/** Checks the recursive value shapes accepted for ordinary row values. */
function isSharepointChoiceRowValue(value: unknown): value is SharepointChoiceRowValue {
  if (value == null || typeof value === "string" || typeof value === "boolean") return true;
  if (typeof value === "number") return Number.isFinite(value);
  if (value instanceof Date) return Number.isFinite(value.getTime());
  if (Array.isArray(value)) return value.every((item): item is string => typeof item === "string");
  return isRecord(value) && Object.values(value).every(isSharepointChoiceRowValue);
}

/** Checks that a search object contains only supported row-value shapes. */
function isSharepointChoiceRowChild(value: unknown): value is SharepointChoiceRowChild {
  return isRecord(value) && Object.values(value).every(isSharepointChoiceRowValue);
}

/** Validates the column properties used by the table and its nested columns. */
function isSharepointChoiceColumn(value: unknown): value is SharepointChoiceColumn {
  if (!isRecord(value)) return false;

  if (
    (value["field"] !== undefined && typeof value["field"] !== "string") ||
    (value["key"] !== undefined && typeof value["key"] !== "string") ||
    (value["headerName"] !== undefined && typeof value["headerName"] !== "string") ||
    (value["pinnable"] !== undefined && typeof value["pinnable"] !== "boolean") ||
    (value["className"] !== undefined && typeof value["className"] !== "string") ||
    (value["headerTooltip"] !== undefined && typeof value["headerTooltip"] !== "string") ||
    (value["width"] !== undefined && (typeof value["width"] !== "number" || !Number.isFinite(value["width"]))) ||
    (value["nowrap"] !== undefined && typeof value["nowrap"] !== "boolean") ||
    (value["center"] !== undefined && typeof value["center"] !== "boolean") ||
    (value["sortable"] !== undefined && typeof value["sortable"] !== "boolean") ||
    (value["_filtervisible"] !== undefined && typeof value["_filtervisible"] !== "boolean") ||
    (value["hide"] !== undefined && typeof value["hide"] !== "boolean" && typeof value["hide"] !== "function") ||
    (value["cellClicked"] !== undefined && typeof value["cellClicked"] !== "function") ||
    (value["cellRenderer"] !== undefined && typeof value["cellRenderer"] !== "function") ||
    (value["spec"] !== undefined && !isRecord(value["spec"]))
  ) {
    return false;
  }

  const filter = value["filter"];
  if (
    filter !== undefined &&
    filter !== "text" &&
    filter !== "number" &&
    filter !== "date" &&
    filter !== "select" &&
    filter !== "split" &&
    filter !== "none"
  ) {
    return false;
  }

  const children = value["children"];
  return children === undefined || (Array.isArray(children) && children.every(isSharepointChoiceColumn));
}

/**
 * Renders tabbed, filterable, sortable SharePoint choice data as a table.
 *
 * Supply rows keyed by tab name and column definitions. The component manages
 * paging, selection, column layout, editing, export, and persisted table
 * preferences; selection, click, and edit-state changes are emitted through
 * its outputs.
 */
@Component({
  selector: "app-table",
  templateUrl: "./sharepoint-choice.table.html",
  styleUrls: ["./styles.scss"],
  standalone: true,
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [CommonModule, FormsModule, SharepointChoiceComponent, SharepointChoiceRender],
  providers: [
    {
      provide: ErrorHandler,
      useClass: SharepointChoiceLogging,
    },
  ],
})
export class SharepointChoiceTable implements OnInit, AfterViewInit, OnDestroy {
  /**
   * Rows keyed by tab name. Replacing this input refreshes row and render
   * caches; row objects are retained and receive internal tracking metadata.
   * When `search` is set, only matching rows are exposed by the table.
   */
  @Input() set allData(value: SharepointChoiceTabs) {
    this._allDataIn = this.normalizeAllData(value);
    this._allData = {};
    this._distinctCache.clear();

    this._dataLoadCycles++;
    this._refreshCycle++;
    for (const tab of Object.keys(this._allDataIn)) {
      if (this._allDataIn[tab]) {
        // add _tracking to each row for ngFor tracking and node cache
        this._allDataIn[tab].forEach((row, index) => {
          if (row._editState?.dirty) {
            if (!this._rowRefreshKeys.has(row)) this._rowRefreshKeys.set(row, ++this._rowRefreshCycle);
          } else {
            this.setRowEditState(row, undefined);
            this._rowRefreshKeys.set(row, ++this._rowRefreshCycle);
          }
          if (row["_tracking"]) return;

          if (row["Id"])
            // likely SPId so retain through changes
            row["_tracking"] = `id-${row["Id"]}`;
          else if (row["reference"])
            // likely policy reference so retain through changes
            row["_tracking"] = `ref-${row["reference"]}`; // generate unique tracking key each time data changes too
          else row["_tracking"] = `${tab}-${this._dataLoadCycles}-${index}`;
        });
        // cleanup all data to only external filtered
        const filtered = !this.search
          ? this._allDataIn[tab]
          : this._allDataIn[tab].filter((row) => this.matches(row, this.search!));
        // only have tabs for ones with data
        if (this.showEmptyTabs || filtered.length > 0) this._allData[tab] = filtered;
      }
    }

    // Clear cache when data changes
    this.invalidateRows(true);
    this.applySharedPageNumber();
    if (this._viewInitialized) this.resetScrollPosition();
    this.chRef.markForCheck();
  }
  /** Current table rows keyed by tab, after the optional external search. */
  get allData(): SharepointChoiceTabs {
    return this._allData;
  }
  private _allDataIn: SharepointChoiceTabs = {};
  private _allData: SharepointChoiceTabs = {};

  /** Column definitions, including optional grouped child columns. */
  @Input() set allCols(value: SharepointChoiceColumn[]) {
    this._allCols = this.normalizeColumns(value);
    this.applySharedColumnWidths();
    // Clear cache when columns change
    this._colsCache.clear();
    this._nodeCache.clear();
    if (this._viewInitialized) this.resetScrollPosition();
    this.chRef.markForCheck();
  }
  /** Current column definitions. */
  get allCols(): SharepointChoiceColumn[] {
    return this._allCols;
  }
  private _allCols: SharepointChoiceColumn[] = [];

  /**
   * Tab names or definitions. Definitions may include a CSS class name; when
   * omitted, tabs are derived from the keys in `allData`.
   */
  @Input() set allTabs(value: SharepointChoiceTabDefinition[]) {
    const previousTab = this.selectedTab;
    const normalized = this.normalizeTabs(value);
    this._allTabs = normalized?.names;
    this._tabClasses = normalized?.classes ?? new Map();
    if (this.selectedTab !== previousTab) {
      this.pageNumber = 1;
      this._nodeCache.clear();
    }
    if (this._selectedTab && this.allTabs.includes(this._selectedTab) && previousTab !== this._selectedTab)
      this.emitSelection();
    this.chRef.markForCheck();
  }
  /** Configured tab names, or the data keys when no tabs were supplied. */
  get allTabs(): string[] {
    return this._allTabs || Object.keys(this.allData) || [];
  }
  private _allTabs?: string[];
  private _tabClasses = new Map<string, string>();

  /**
   * Returns the active-state and configured CSS classes for a tab.
   * @param tabName Tab whose classes are requested.
   */
  tabClasses(tabName: string): string[] {
    const classes: string[] = [];
    if (tabName === this.selectedTab) classes.push("Active");
    const className = this._tabClasses.get(tabName);
    if (className) classes.push(className);
    return classes;
  }

  /**
   * Returns CSS classes for a column header, including sortable, reorderable,
   * pinned, and configured classes.
   * @param column Column represented by the header.
   * @param parent Optional parent group for an inherited class name.
   */
  headerClasses(column: SharepointChoiceColumn, parent?: SharepointChoiceColumn): string[] {
    const classes = [
      ...(column.sortable !== false ? ["pointer"] : []),
      ...(this.isReorderable(column) ? ["reorderable"] : []),
      ...(this.isColumnPinned(column, parent) ? ["pinned"] : []),
    ];
    const className = column.className ?? parent?.className;
    if (className) classes.push(className);
    return classes;
  }

  /**
   * Selected tab. If unset or no longer present, the first available tab is
   * used. Changes reset paging and are persisted using `prefix`.
   */
  @Input() set selectedTab(value: string | undefined) {
    if (value != null && typeof value !== "string") {
      this.reportInvalidInput("selectedTab", "a string or undefined", value);
      value = undefined;
    }

    const previousTab = this.selectedTab;
    this._selectedTab = value;
    this.setStorage(`Tab`, this._selectedTab);
    // Revert to page 1 on every tab change
    this.pageNumber = 1;
    if (this.selectedTab !== previousTab) this._nodeCache.clear();
    this.chRef.markForCheck();
  }
  /** Effective selected tab, falling back to the first available tab. */
  get selectedTab(): string | undefined {
    if (this._selectedTab && this.allTabs.includes(this._selectedTab)) return this._selectedTab;
    else if (this.allTabs.length > 0) return this.allTabs[0];
    return undefined;
  }
  private _selectedTab?: string;

  /**
   * Number of rows per page. Accepts a number or numeric string; invalid or
   * sub-one values fall back to 100. Changes reset to page one and persist.
   */
  @Input() set pageSize(value: number | string) {
    this._pageSize = this.normalizePageSize(value);
    this.setStorage(`Size`, this._pageSize);
    this.pageNumber = 1;
    this.chRef.markForCheck();
  }
  /** Effective page size (100 when no valid value has been set). */
  get pageSize(): number {
    return this._pageSize ?? 100;
  }
  private _pageSize?: number;

  private normalizePageSize(value: unknown): number {
    const parsed =
      typeof value === "number" ? value : typeof value === "string" && value.trim() ? Number(value) : Number.NaN;
    if (Number.isFinite(parsed) && parsed >= 1) return Math.floor(parsed);
    if (value !== undefined && value !== null && value !== "") {
      this.reportInvalidInput("pageSize", "a finite number greater than or equal to 1", value);
    }
    return 100;
  }

  private reportInvalidInput(path: string, expected: string, value: unknown): void {
    console.error(
      `[SharepointChoiceTable] Invalid ${path}: expected ${expected}; received ${value === null ? "null" : Array.isArray(value) ? "array" : typeof value}.`,
    );
  }

  private reportRuntimeError(context: string, error: unknown): void {
    console.error(`[SharepointChoiceTable] ${context} failed.`, error);
  }

  private normalizeAllData(value: unknown): SharepointChoiceTabs {
    if (!isRecord(value)) {
      this.reportInvalidInput("allData", "an object of tab names to row arrays", value);
      return {};
    }

    const result: SharepointChoiceTabs = {};
    for (const [tab, rows] of Object.entries(value)) {
      if (!Array.isArray(rows)) {
        this.reportInvalidInput(`allData["${tab}"]`, "an array of row objects", rows);
        continue;
      }

      const validRows: SharepointChoiceRow[] = [];
      rows.forEach((row, index) => {
        if (!isRecord(row)) {
          this.reportInvalidInput(`allData["${tab}"][${index}]`, "a row object", row);
          return;
        }
        // List columns can have schema-specific nested values; preserve them for configured columns to interpret.
        validRows.push(row as SharepointChoiceRow);
      });
      result[tab] = validRows;
    }
    return result;
  }

  private normalizeColumns(value: unknown): SharepointChoiceColumn[] {
    if (!Array.isArray(value)) {
      this.reportInvalidInput("allCols", "an array of column definitions", value);
      return [];
    }

    return value.filter((column, index): column is SharepointChoiceColumn => {
      if (isSharepointChoiceColumn(column)) return true;
      this.reportInvalidInput(`allCols[${index}]`, "a valid column definition", column);
      return false;
    });
  }

  private normalizeTabs(value: unknown): { names: string[]; classes: Map<string, string> } | undefined {
    if (value == null) return undefined;
    if (!Array.isArray(value)) {
      this.reportInvalidInput("allTabs", "an array of tab names or tab definitions", value);
      return undefined;
    }

    const names: string[] = [];
    const classes = new Map<string, string>();
    value.forEach((tab, index) => {
      if (typeof tab === "string") {
        names.push(tab);
        return;
      }

      if (!isRecord(tab) || typeof tab["tabName"] !== "string" || typeof tab["className"] !== "string") {
        this.reportInvalidInput(
          `allTabs[${index}]`,
          "a string or tab definition with string tabName and className",
          tab,
        );
        return;
      }

      const tabName = tab["tabName"];
      names.push(tabName);
      classes.set(tabName, tab["className"]);
    });

    return { names, classes };
  }

  private normalizeStringArrayMap(value: unknown, setting: string): Record<string, string[]> {
    if (value == null) return {};
    if (!isRecord(value)) {
      this.reportInvalidInput(setting, "an object of string arrays", value);
      return {};
    }

    const result: Record<string, string[]> = {};
    for (const [tab, values] of Object.entries(value)) {
      if (!Array.isArray(values)) {
        this.reportInvalidInput(`${setting}["${tab}"]`, "an array of strings", values);
        continue;
      }
      result[tab] = values.filter((item, index): item is string => {
        if (typeof item === "string") return true;
        this.reportInvalidInput(`${setting}["${tab}"][${index}]`, "a string", item);
        return false;
      });
    }
    return result;
  }

  private normalizePinSides(value: unknown): SharepointChoicePinSides {
    if (value == null) return {};
    if (!isRecord(value)) {
      this.reportInvalidInput("pinnedSides", "an object of per-tab pin-side maps", value);
      return {};
    }

    const result: SharepointChoicePinSides = {};
    for (const [tab, sides] of Object.entries(value)) {
      if (!isRecord(sides)) {
        this.reportInvalidInput(`pinnedSides["${tab}"]`, "an object of pin keys and left/right sides", sides);
        continue;
      }
      const tabSides: Record<string, SharepointChoicePinSide> = {};
      for (const [key, side] of Object.entries(sides)) {
        if (side === "left" || side === "right") tabSides[key] = side;
        else this.reportInvalidInput(`pinnedSides["${tab}"]["${key}"]`, "left or right", side);
      }
      result[tab] = tabSides;
    }
    return result;
  }

  private normalizeSort(value: unknown): SharepointChoiceSort {
    if (value == null) return {};
    if (!isRecord(value)) {
      this.reportInvalidInput("sort", "an object of sort arrays", value);
      return {};
    }

    const result: SharepointChoiceSort = {};
    for (const [tab, entries] of Object.entries(value)) {
      if (!Array.isArray(entries)) {
        this.reportInvalidInput(`sort["${tab}"]`, "an array of sort definitions", entries);
        continue;
      }

      result[tab] = entries.filter((entry, index): entry is SharepointChoiceSort[string][number] => {
        if (
          isRecord(entry) &&
          typeof entry["field"] === "string" &&
          (entry["direction"] === "asc" || entry["direction"] === "desc")
        ) {
          return true;
        }
        this.reportInvalidInput(`sort["${tab}"][${index}]`, "a field name and asc/desc direction", entry);
        return false;
      });
    }
    return result;
  }

  private normalizeFilter(value: unknown): SharepointChoiceFilter {
    if (value == null) return {};
    if (!isRecord(value)) {
      this.reportInvalidInput("filter", "an object of tab filters", value);
      return {};
    }

    const result: SharepointChoiceFilter = {};
    for (const [tab, fields] of Object.entries(value)) {
      if (!isRecord(fields)) {
        this.reportInvalidInput(`filter["${tab}"]`, "an object of field filters", fields);
        continue;
      }

      const validFields: SharepointChoiceFilter[string] = {};
      for (const [field, operations] of Object.entries(fields)) {
        if (!isRecord(operations)) {
          this.reportInvalidInput(`filter["${tab}"]["${field}"]`, "an object of filter operations", operations);
          continue;
        }

        const validOperations: SharepointChoiceFilter[string][string] = {};
        for (const [operation, filterValue] of Object.entries(operations)) {
          const path = `filter["${tab}"]["${field}"]["${operation}"]`;
          if (filterValue === undefined) continue;

          if (operation === "equals") {
            if (
              filterValue === null ||
              typeof filterValue === "string" ||
              typeof filterValue === "boolean" ||
              (typeof filterValue === "number" && Number.isFinite(filterValue)) ||
              (filterValue instanceof Date && Number.isFinite(filterValue.getTime()))
            ) {
              validOperations.equals = filterValue;
            } else if (Array.isArray(filterValue)) {
              const strings = filterValue.filter((item): item is string => typeof item === "string");
              if (strings.length === filterValue.length) validOperations.equals = strings;
              else this.reportInvalidInput(path, "a scalar or array of strings", filterValue);
            } else {
              this.reportInvalidInput(path, "a scalar or array of strings", filterValue);
            }
          } else if (operation === "contains") {
            if (filterValue === null || typeof filterValue === "string") validOperations.contains = filterValue;
            else this.reportInvalidInput(path, "a string or null", filterValue);
          } else if (operation === "greater" || operation === "less") {
            const rangeValue = this.normalizeRangeFilter(filterValue, path);
            if (rangeValue !== undefined) validOperations[operation] = rangeValue;
          } else {
            this.reportInvalidInput(path, "equals, contains, greater, or less", filterValue);
          }
        }

        if (Object.keys(validOperations).length > 0) validFields[field] = validOperations;
      }
      result[tab] = validFields;
    }
    return result;
  }

  private normalizeRangeFilter(value: unknown, path: string): number | Date | null | undefined {
    if (value === null) return null;
    if (typeof value === "number" && Number.isFinite(value)) return value;
    if (value instanceof Date && Number.isFinite(value.getTime())) return value;
    if (typeof value === "string" && /^\d{4}-\d{2}-\d{2}(?:T.*)?$/.test(value)) {
      const date = new Date(value);
      if (Number.isFinite(date.getTime())) return date;
    }

    this.reportInvalidInput(path, "a finite number, valid date, or ISO date string", value);
    return undefined;
  }

  /** Shows the loading state and disables table interactions while true. */
  @Input() set loading(value: boolean) {
    if (typeof value !== "boolean" && value != null) {
      this.reportInvalidInput("loading", "a boolean", value);
    }
    this._loading = value === true;
    this.invalidateRows();
    this.applySharedPageNumber();
    this.chRef.markForCheck();
  }
  /** Whether the table is currently showing its loading state. */
  get loading(): boolean {
    return this._loading;
  }
  private _loading: boolean = false;

  /**
   * Optional parent-controlled search object. Each non-null property must
   * match the corresponding row value case-insensitively; nested objects are
   * matched recursively and `"(blanks)"` matches empty values. Setting this
   * input reapplies search and restores persisted table preferences.
   */
  @Input() set search(value: SharepointChoiceRowChild | undefined) {
    if (value != null && !isRecord(value)) {
      this.reportInvalidInput("search", "an object or undefined", value);
      value = undefined;
    }
    this._search = value;

    this.sort = this.normalizeSort(this.getStorage(`Sort`));
    this.filter = this.normalizeFilter(this.getStorage(`Filter`));
    this.columnOrder = this.normalizeStringArrayMap(this.getStorage(`Order`), "columnOrder");
    this.hiddenColumns = this.normalizeStringArrayMap(this.getStorage(`Hide`), "hiddenColumns");
    this.pinnedColumns = this.normalizeStringArrayMap(this.getStorage(`Pin`), "pinnedColumns");
    this.pinnedSides = this.normalizePinSides(this.getStorage(`PinSide`));
    const storedTab: unknown = this.getStorage(`Tab`);
    if (storedTab == null || typeof storedTab === "string") this.selectedTab = storedTab ?? undefined;
    else {
      this.reportInvalidInput("selectedTab", "a string or undefined", storedTab);
      this.selectedTab = undefined;
    }
    const storedPageSize: unknown = this.getStorage(`Size`);
    if (typeof storedPageSize === "number" || typeof storedPageSize === "string") this.pageSize = storedPageSize;
    else if (storedPageSize != null)
      this.reportInvalidInput("pageSize", "a finite number greater than or equal to 1", storedPageSize);

    this.restoreSharedState();

    // trigger setter to apply search filter to all data and reset caches
    this.allData = this._allDataIn;
    this.invalidateRows();

    this.debounceAndMark();
  }
  /** Current external search criteria, if supplied. */
  get search(): SharepointChoiceRowChild | undefined {
    return this._search;
  }
  private _search?: SharepointChoiceRowChild;

  /**
   * Change this value after mutating row data in place to refresh OnPush
   * rendering and row caches. Dirty edit state is retained during the refresh.
   */
  @Input() set refreshKey(value: unknown) {
    this._refreshKey = value;
    for (const rows of Object.values(this._allDataIn)) {
      for (const row of rows ?? []) {
        if (row._editState?.dirty) continue;
        this.setRowEditState(row, undefined);
        this._rowRefreshKeys.set(row, ++this._rowRefreshCycle);
      }
    }
    this._refreshCycle++;
    this.invalidateRows(true);
    this._nodeCache.clear();
    this._distinctCache.clear();
    this.chRef.markForCheck();
  }
  /** Last refresh trigger supplied by the parent. */
  get refreshKey(): unknown {
    return this._refreshKey;
  }
  private _refreshKey?: unknown;

  /**
   * Storage namespace for table preferences and the prefix required to restore
   * shared state. Defaults to the current page URL without query or fragment.
   */
  @Input() prefix: string = document.location.href.toLowerCase().split("?")[0]!.split("#")[0]!;
  /** CSS height applied to the table's scrollable area. */
  @Input() tableHeight: string = "calc(100vh - 310px)";
  /** Enables choice controls for all columns with a field specification. */
  @Input() set allEditing(value: boolean) {
    this._allEditing = value;
    if (value) return;
    for (const rows of Object.values(this._allDataIn)) {
      for (const row of rows ?? []) row._editing = undefined;
    }
    this.chRef.markForCheck();
  }
  get allEditing(): boolean {
    return this._allEditing;
  }
  private _allEditing = false;
  /** Enables user-controlled hiding of columns. */
  @Input() allowHideColumns: boolean = true;
  /** Keeps tabs visible even when their filtered data is empty. */
  @Input() showEmptyTabs: boolean = false;

  /** Enables row selection and selection-related table behavior. */
  @Input() allowSelection: boolean = false;
  /**
   * Emits selected rows for the effective tab after selection or table-state
   * changes.
   */
  @Output() selected = new EventEmitter<{
    data: SharepointChoiceRow[];
    tab: string | undefined;
  }>();
  /** Emits when the table's clear action resets sorting and filters. */
  @Output() cleared = new EventEmitter<void>();

  /**
   * Optional row-click callback. A column's `cellClicked` callback takes
   * precedence; when neither callback is provided, `clicked` is emitted.
   * Returning a truthy result (or resolving a promise with one) refreshes rows.
   */
  @Input() rowClicked?: SharepointChoiceRowClickHandler;
  /** Emitted for a row click when no cell- or row-click callback handles it. */
  @Output() clicked = new EventEmitter<{
    row: SharepointChoiceRow;
    target: HTMLElement | EventTarget | undefined;
  }>();
  /** Emits updated aggregate edit state when a cell's edit state changes. */
  @Output() rowStateChange = new EventEmitter<SharepointChoiceRowStateChangeEvent>();
  /**
   * Optional callback that returns a URL for a row. Hyperlinks are suppressed
   * when click handling or editable cells observe the table.
   */
  @Input() hyperlinkRow?: SharepointChoiceHyperlinkRowHandler;
  /** Browser target used for row hyperlinks (defaults to the current context). */
  @Input() hyperlinkTarget: string = "_self";
  /** Declarative workbook export configuration; omitted to disable export. */
  @Input() export?: SharepointChoiceExportOptions;
  /** Enables the action that copies a URL containing the current table state. */
  @Input() share: boolean = false;

  /**
   * One-based current page. Setting it clears the cached page rows and requests
   * change detection; page-size and tab changes reset it to 1.
   */
  set pageNumber(value: number) {
    this._pageNumber = value;
    this._pageCache = [];
    this.chRef.markForCheck();
  }
  /** Current one-based page number (defaults to 1). */
  get pageNumber(): number {
    return this._pageNumber || 1;
  }
  private _pageNumber?: number;
  private _sharedPageNumber?: number;
  private _sharedColumnWidths?: Map<string, number>;
  private _sharedSearchIncluded = false;
  private _shareInputsInitialized = false;

  /** Whether the table's column-editing controls are open. */
  editColumns = false;
  /** Excel icon asset used by the export control. */
  excelIcon: string = ExcelIcon;
  /** True briefly after the shared-state URL has been copied successfully. */
  shareCopied = false;

  /** Per-tab ordered sort rules; assigning normalizes and persists the value. */
  set sort(value: SharepointChoiceSort) {
    this._sort = this.normalizeSort(value);
    this.setStorage(`Sort`, this.sort);
    this.debounceAndMark();
  }
  /** Current per-tab sort rules. */
  get sort(): SharepointChoiceSort {
    return this._sort || {};
  }
  private _sort?: SharepointChoiceSort;

  /** Per-tab field filters; assigning normalizes, persists, and resets paging. */
  set filter(value: SharepointChoiceFilter) {
    this._filter = this.normalizeFilter(value);
    this.setStorage(`Filter`, this.filter);
    this.pageNumber = 1;
    this.debounceAndMark();
  }
  /** Current per-tab field filters. */
  get filter(): SharepointChoiceFilter {
    return this._filter || {};
  }
  private _filter?: SharepointChoiceFilter;
  private _openFilterColumn?: SharepointChoiceColumn;

  /** Per-tab column order; assigning it persists the order and refreshes columns. */
  set columnOrder(value: SharepointChoiceOrder) {
    this._columnOrder = this.normalizeStringArrayMap(value, "columnOrder");
    this.setStorage(`Order`, this.columnOrder);
    this._colsCache.clear();
    this.chRef.markForCheck();
  }
  /** Current per-tab column order. */
  get columnOrder(): SharepointChoiceOrder {
    return this._columnOrder || {};
  }
  private _columnOrder?: SharepointChoiceOrder;

  /** Per-tab hidden column identities; assigning persists the value and refreshes rows. */
  set hiddenColumns(value: SharepointChoiceHide) {
    this._hiddenColumns = this.normalizeStringArrayMap(value, "hiddenColumns");
    this.setStorage(`Hide`, this.hiddenColumns);
    // rebuild all on change as the ticks can be any
    this._colsCache.clear();
    this.invalidateRows(true);
    this.chRef.markForCheck();
  }
  /** Current per-tab hidden fields. */
  get hiddenColumns(): SharepointChoiceHide {
    return this._hiddenColumns || {};
  }
  private _hiddenColumns?: SharepointChoiceHide;

  /** Per-tab pinned column identities; assigning persists the value. */
  set pinnedColumns(value: SharepointChoiceHide) {
    this._pinnedColumns = this.normalizeStringArrayMap(value, "pinnedColumns");
    this.setStorage(`Pin`, this.pinnedColumns);
    this.chRef.markForCheck();
  }
  /** Current per-tab pinned fields. */
  get pinnedColumns(): SharepointChoiceHide {
    return this._pinnedColumns || {};
  }
  private _pinnedColumns?: SharepointChoiceHide;

  /** Per-tab pin sides; legacy pins without a stored side default to the left. */
  set pinnedSides(value: SharepointChoicePinSides) {
    this._pinnedSides = this.normalizePinSides(value);
    this.setStorage("PinSide", this.pinnedSides);
    this.chRef.markForCheck();
  }
  get pinnedSides(): SharepointChoicePinSides {
    return this._pinnedSides || {};
  }
  private _pinnedSides?: SharepointChoicePinSides;

  private _dataLoadCycles: number = 0;
  private _refreshCycle: number = 0;
  private _rowRefreshCycle: number = 0;
  private _rowRefreshKeys = new WeakMap<SharepointChoiceRow, number>();
  private _pasteFieldStates = new WeakMap<SharepointChoiceRow, Map<string, SharepointChoiceFieldState>>();
  private _latestFieldStates = new WeakMap<SharepointChoiceRow, Map<string, SharepointChoiceFieldState>>();
  private _handlingPaste = false;
  private _debounceFilterSort?: ReturnType<typeof setTimeout>;
  private _resizeCleanup?: () => void;
  private _shareFeedbackTimeout?: ReturnType<typeof setTimeout>;
  private _viewInitialized = false;

  @ViewChild("tableElement") private tableElement?: ElementRef<HTMLTableElement>;

  // Memoization cache for columns filtered/sorted rows
  private _colsCache: Map<string, SharepointChoiceColumn[]> = new Map();
  private _rowsCache: Map<string, SharepointChoiceRow[]> = new Map();
  private _distinctCache: Map<string, SharepointChoiceDistinctValue[]> = new Map();
  private _pageCache: SharepointChoiceRow[] = [];
  private _fieldMapCache: Map<string, Array<string>> = new Map();
  private _nodeCache: Map<string, string | Node | null | undefined> = new Map();
  private _isObserved: boolean = false;
  private _dragColumn?: SharepointChoiceColumn;
  private _dragParent?: SharepointChoiceColumn;
  private _suppressHeaderClick: boolean = false;

  /**
   * Creates the table with Angular change detection and error handling services.
   * @param chRef Change detector used to refresh the OnPush view.
   * @param errorHandler Application error handler for asynchronous operations.
   */
  public constructor(
    private chRef: ChangeDetectorRef,
    private errorHandler: ErrorHandler,
  ) {}

  /** Loads persisted and shared table state after Angular initializes inputs. */
  public ngOnInit(): void {
    if (!this._sort) this._sort = this.normalizeSort(this.getStorage(`Sort`));
    if (!this._filter) this._filter = this.normalizeFilter(this.getStorage(`Filter`));
    if (!this._columnOrder) this._columnOrder = this.normalizeStringArrayMap(this.getStorage(`Order`), "columnOrder");
    if (!this._hiddenColumns)
      this._hiddenColumns = this.normalizeStringArrayMap(this.getStorage(`Hide`), "hiddenColumns");
    if (!this._pinnedColumns)
      this._pinnedColumns = this.normalizeStringArrayMap(this.getStorage(`Pin`), "pinnedColumns");
    if (!this._pinnedSides) this._pinnedSides = this.normalizePinSides(this.getStorage(`PinSide`));
    if (!this._selectedTab) {
      const tab: unknown = this.getStorage(`Tab`);
      if (tab == null || typeof tab === "string") this._selectedTab = tab ?? undefined;
      else {
        this.reportInvalidInput("selectedTab", "a string or undefined", tab);
        this._selectedTab = undefined;
      }
    }
    if (!this._pageSize)
      try {
        const storedPageSize: unknown = this.getStorage(`Size`);
        if (typeof storedPageSize === "number" || typeof storedPageSize === "string") this.pageSize = storedPageSize;
        else if (storedPageSize != null)
          this.reportInvalidInput("pageSize", "a finite number greater than or equal to 1", storedPageSize);
      } catch (error) {
        console.log("SharepointChoiceTable.ngOnInit storage load error: Size", error);
      }
    this.restoreSharedState();
  }

  public ngAfterViewInit(): void {
    this._viewInitialized = true;
    this.resetScrollPosition();
    if (this._sharedSearchIncluded) this.allData = this._allDataIn;
    this.applySharedPageNumber();
    this._shareInputsInitialized = true;
    if (this.selectedTab) this.emitSelection();
  }

  /** Clears pending timers and removes any active column-resize listeners. */
  public ngOnDestroy(): void {
    clearTimeout(this._debounceFilterSort);
    clearTimeout(this._shareFeedbackTimeout);
    this._resizeCleanup?.();
  }

  private matches(row: SharepointChoiceRow, search: SharepointChoiceRowChild): boolean {
    for (const key in search) {
      const searchValue = search[key];
      if (searchValue === null || searchValue === undefined) continue;

      if (
        searchValue instanceof Date === false &&
        typeof searchValue === "object" &&
        Array.isArray(searchValue) === false
      ) {
        const rowValue = row[key];
        if (!rowValue || typeof rowValue !== "object" || Array.isArray(rowValue)) return false;
        if (!this.matches(rowValue as SharepointChoiceRow, searchValue)) return false;
        continue;
      }

      const rowValue = row[key];
      if (searchValue === "(blanks)") {
        if (!this.isBlank(rowValue)) return false;
        continue;
      }

      if (this.isBlank(rowValue)) return false;
      if (!rowValue.toString().toLowerCase().includes(searchValue.toString().toLowerCase())) return false;
    }

    return true;
  }

  private invalidateRows(resetPage: boolean = false): void {
    this._rowsCache.clear();
    this._pageCache = [];
    if (resetPage && this.pageNumber !== 1) this.pageNumber = 1;
    this.chRef.markForCheck();
  }

  private debounceAndMark(resetPage: boolean = false): void {
    // use debounce to avoid multiple rapid changes clearing cache too often across multiple columns and filter/sort types etc so simpler than rxjs
    this.invalidateRows(resetPage);
    clearTimeout(this._debounceFilterSort);
    // Let nested controls and related filter/sort changes settle before emitting selection.
    this._debounceFilterSort = setTimeout(() => {
      if (!this.selectedTab) return;
      // drop cache to recalc rows
      this._rowsCache.delete(this.selectedTab);
      // emit the new filtered/sorted selection
      this.emitSelection();
    }, 500);
  }

  private storageKey(): string {
    return `SharepointTable-${this.prefix}`;
  }

  private storageObject(): Record<string, unknown> {
    const key = this.storageKey();

    try {
      const raw = localStorage.getItem(key);
      if (!raw) return {};

      try {
        const parsed: unknown = JSON.parse(raw);
        if (isRecord(parsed)) return parsed;
        this.reportInvalidInput(`localStorage["${key}"]`, "a JSON object", parsed);
      } catch (error) {
        this.reportRuntimeError(`Parsing table preferences "${key}"`, error);
      }
    } catch (error) {
      this.reportRuntimeError(`Reading table preferences "${key}"`, error);
      return {};
    }

    try {
      localStorage.setItem(key, "{}");
    } catch (error) {
      this.reportRuntimeError(`Resetting table preferences "${key}"`, error);
    }

    return {};
  }

  private getStorage(key: string): unknown {
    return this.storageObject()[key];
  }

  private setStorage(key: string, value: unknown): void {
    try {
      const state = this.storageObject();
      state[key] = value;
      localStorage.setItem(this.storageKey(), JSON.stringify(state));
    } catch (error) {
      this.reportRuntimeError(`Saving table preference "${key}"`, error);
    }
  }

  // tab change resets page number and emits empty selection
  private tabChange(tab: string): void {
    this.selectedTab = tab;
    this.emitSelection();
  }

  // selection change toggles row selected state and emits selected rows
  private selectionChanged(row: SharepointChoiceRow): void {
    row._selected = !row._selected;
    // if there is filtering on selected, debounce so users can click and unclick multiple without multiple emits or the item vanishing immediately
    if (this.selectedTab && !!this.filter[this.selectedTab]?.["_selected"]) this.debounceAndMark(true);
    else this.emitSelection();
  }

  private emitSelection(): void {
    if (!this.selectedTab) this.selected.emit({ data: [], tab: undefined });
    else {
      const selectedRows = this.rows(this.selectedTab).filter((row) => row._selected);
      this.selected.emit({ data: selectedRows, tab: this.selectedTab });
    }
    queueMicrotask(() => {
      try {
        this.chRef.detectChanges();
      } catch (error) {
        this.reportRuntimeError("emitSelection change detection", error);
        this.chRef.markForCheck();
      }
    });
  }

  // sorts, filters, column visibility changes
  private sortChange(col: SharepointChoiceColumn): void {
    if (!col.field || col.sortable === false || !this.selectedTab) return;

    // Get current sort state
    const currentSort = { ...this.sort };
    if (!currentSort[this.selectedTab]) currentSort[this.selectedTab] = [];

    const ascendingIndex = currentSort[this.selectedTab]!.findIndex(
      (sortEntry) => sortEntry.field == col.field && sortEntry.direction == "asc",
    );
    const descendingIndex = currentSort[this.selectedTab]!.findIndex(
      (sortEntry) => sortEntry.field == col.field && sortEntry.direction == "desc",
    );

    if (ascendingIndex == -1 && descendingIndex == -1) {
      currentSort[this.selectedTab] = [...currentSort[this.selectedTab]!, { field: col.field, direction: "asc" }];
    } else if (ascendingIndex >= 0) {
      currentSort[this.selectedTab] = [...currentSort[this.selectedTab]!];
      currentSort[this.selectedTab]![ascendingIndex] = {
        field: col.field,
        direction: "desc",
      };
    } else {
      currentSort[this.selectedTab] = currentSort[this.selectedTab]!.filter(
        (sortEntry) => !(sortEntry.field == col.field),
      );
    }

    // Reassign to trigger setter
    this.sort = currentSort;
  }

  private headerClick(col: SharepointChoiceColumn): void {
    if (this._suppressHeaderClick) {
      this._suppressHeaderClick = false;
      return;
    }
    this.sortChange(col);
    if (col.field && col.sortable !== false) {
      const direction = this.sortContains(col.field, "asc")
        ? "ascending"
        : this.sortContains(col.field, "desc")
          ? "descending"
          : "unsorted";
      this.accessibilityAnnouncement = `${this.niceName(col)} sorted ${direction}.`;
    }
  }

  private accessibilityAnnouncement = "";

  private headerKeydown(event: KeyboardEvent, col: SharepointChoiceColumn): void {
    if (event.target !== event.currentTarget || (event.key !== "Enter" && event.key !== " ")) return;
    event.preventDefault();
    this.headerClick(col);
  }

  // on multi select, not using ctrl key
  private changed(col: SharepointChoiceColumn, e: Event): void {
    e.stopPropagation();
    const target = e.target as HTMLOptionElement;

    const scrollTop = target.parentElement?.scrollTop ?? 0;

    // use inner text as value gets adjusted by angular
    const selectedText = target.innerText;
    if (selectedText === "-- All --") return this.filterChange(col, "equals", []);

    // ensure object type is correct or replace the object
    const selectedValues: string[] = [];
    const selectedTab = this.selectedTab;
    if (!selectedTab || !col.field) return;
    const currentFilterValues = this.filter[selectedTab]?.[col.field]?.equals;
    if (currentFilterValues !== undefined && currentFilterValues !== null) {
      if (Array.isArray(currentFilterValues) && currentFilterValues.every((value) => typeof value === "string")) {
        selectedValues.push(...currentFilterValues);
      } else {
        this.reportInvalidInput(
          `filter["${selectedTab}"]["${col.field}"].equals`,
          "an array of strings",
          currentFilterValues,
        );
      }
    }

    // if there are selected results set the field to add/remove the most recent click
    const selectedIndex = selectedValues.indexOf(selectedText);
    if (selectedIndex >= 0) selectedValues.splice(selectedIndex, 1);
    else selectedValues.push(selectedText);

    if (target.parentElement) {
      // manually toggle html select state as mousedown false prevents the toggle as well as prevent the unselect all
      target.selected = !target.selected;
      setTimeout(() => {
        target.parentElement ? (target.parentElement.scrollTop = scrollTop) : null;
      }, 10);
      setTimeout(() => {
        target.parentElement ? target.parentElement.focus() : null;
      }, 10);
    }

    // push the change to trigger getter
    this.filterChange(col, "equals", selectedValues);
  }

  private filterChange(
    col: SharepointChoiceColumn,
    op: SharepointChoiceFilterOperation,
    value: Array<string> | Date | string | number | null,
  ): void {
    if (!col.field || col.filter == "none" || !this.selectedTab) return;
    if (value === "-- All --") value = null;

    if (typeof value === "string") {
      value = value.trim();
      // ensure any strings are correctly converted
      if (col.filter == "date" && value) {
        const date = new Date(value);
        if (!Number.isFinite(date.getTime())) {
          this.reportInvalidInput(`filterChange("${col.field}")`, "a valid date", value);
          return;
        }
        value = date;
      }
      if (col.filter == "number" && value) {
        const number = Number(value);
        if (!Number.isFinite(number)) {
          this.reportInvalidInput(`filterChange("${col.field}")`, "a finite number", value);
          return;
        }
        value = number;
      }
    }
    if (col.filter === "date" && value instanceof Date && !Number.isFinite(value.getTime())) {
      this.reportInvalidInput(`filterChange("${col.field}")`, "a valid date", value);
      return;
    }
    if (col.filter === "number" && typeof value === "number" && !Number.isFinite(value)) {
      this.reportInvalidInput(`filterChange("${col.field}")`, "a finite number", value);
      return;
    }
    if (Array.isArray(value) && !value.every((item) => typeof item === "string")) {
      this.reportInvalidInput(`filterChange("${col.field}")`, "an array of strings", value);
      value = value.filter((item): item is string => typeof item === "string");
    }

    // Get current filter state
    const currentFilter = { ...this.filter };
    if (!currentFilter[this.selectedTab]) currentFilter[this.selectedTab] = {};

    if (
      value === undefined ||
      value === null ||
      value === "" ||
      (typeof value === "object" && "length" in value && value.length == 0)
    ) {
      if (currentFilter[this.selectedTab]![col.field]) {
        delete currentFilter[this.selectedTab]![col.field]![op];
        if (Object.keys(currentFilter[this.selectedTab]![col.field]!).length == 0)
          delete currentFilter[this.selectedTab]![col.field];
      }
    } else {
      if (!currentFilter[this.selectedTab]![col.field]) currentFilter[this.selectedTab]![col.field] = { [op]: value };
      else
        currentFilter[this.selectedTab]![col.field] = {
          ...currentFilter[this.selectedTab]![col.field],
          [op]: value,
        };
    }

    // Reassign to trigger setter
    this.filter = currentFilter;
    const selectedTab = this.selectedTab;
    const resultCount = selectedTab ? this.rows(selectedTab).length : 0;
    this.accessibilityAnnouncement = `Filter updated for ${this.niceName(col)}. ${selectedTab ?? "The table"} has ${resultCount} ${resultCount === 1 ? "result" : "results"}.`;
  }

  private sortContains(field: string | undefined, direction: "asc" | "desc"): boolean {
    if (!field || !this.selectedTab || !this.sort[this.selectedTab]) return false;
    return this.sort[this.selectedTab]!.some(
      (sortEntry) => sortEntry.field == field && (direction ? sortEntry.direction == direction : true),
    );
  }

  private filterContains(field?: string) {
    const tabFilter = this.selectedTab ? this.filter[this.selectedTab] : undefined;

    // if filter exists on selected then all others disabled
    if (this.selectedTab && tabFilter?.["_selected"] && field != "_selected")
      return {
        equals: null,
        contains: null,
        greater: null,
        less: null,
      };

    return {
      equals: !field || !tabFilter ? null : (tabFilter[field]?.equals ?? null),
      contains: !field || !tabFilter ? null : (tabFilter[field]?.contains ?? null),
      greater: !field || !tabFilter ? null : (tabFilter[field]?.greater ?? null),
      less: !field || !tabFilter ? null : (tabFilter[field]?.less ?? null),
    };
  }

  private filterToggle(col: SharepointChoiceColumn, event: Event): void {
    const shouldOpen = !col._filtervisible;
    const closeFilters = (columns: SharepointChoiceColumn[]) => {
      columns.forEach((column) => {
        column._filtervisible = false;
        if (column.children) closeFilters(column.children);
      });
    };
    closeFilters(this.allCols);
    if (this._openFilterColumn) this._openFilterColumn._filtervisible = false;
    this._openFilterColumn = shouldOpen ? col : undefined;
    col._filtervisible = shouldOpen;
    event.stopPropagation();
    this.chRef.markForCheck();
  }

  public toggleColumnPin(
    col: SharepointChoiceColumn,
    event: Event,
    visibleColumns: SharepointChoiceColumn[] = this.selectedTab ? this.fields(this.selectedTab) : this.allCols,
    parent?: SharepointChoiceColumn,
  ): void {
    event.stopPropagation();
    if (!this.isColumnPinnable(col) || !this.selectedTab) return;

    const key = this.columnKey(col);
    const pinned = { ...this.pinnedColumns };
    let keys = pinned[this.selectedTab] || [];
    const sides = { ...this.pinnedSides };
    const tabSides = { ...(sides[this.selectedTab] || {}) };
    if (keys.includes(key)) {
      keys = keys.filter((pinnedKey) => pinnedKey !== key);
      delete tabSides[key];
    } else {
      const parentKey = parent ? this.columnKey(parent) : undefined;
      if (parent && parentKey && keys.includes(parentKey)) {
        const inheritedSide = tabSides[parentKey] ?? "left";
        keys = keys.filter((pinnedKey) => pinnedKey !== parentKey);
        delete tabSides[parentKey];
        for (const sibling of parent.children ?? []) {
          if (sibling === col || !this.isColumnPinnable(sibling)) continue;
          const siblingKey = this.columnKey(sibling);
          if (!keys.includes(siblingKey)) keys.push(siblingKey);
          tabSides[siblingKey] = inheritedSide;
        }
      } else {
        keys.push(key);
        tabSides[key] = this.initialPinSide(col, parent, visibleColumns);
      }
    }
    pinned[this.selectedTab] = keys;
    sides[this.selectedTab] = tabSides;
    this.pinnedColumns = pinned;
    this.pinnedSides = sides;
  }

  public columnKey(column: SharepointChoiceColumn): string {
    const identityKey = this.columnIdentityKey(column);
    if (identityKey) return identityKey;
    if (column.children?.length) return `group:${column.headerName || column.field || ""}`;
    return `column:${column.headerName || ""}`;
  }

  private columnIdentityKey(column: SharepointChoiceColumn): string | undefined {
    return column.key || column.field;
  }

  public isColumnPinnable(column: SharepointChoiceColumn): boolean {
    if (column.pinnable === false) return false;
    return column.children?.length ? column.children.every((child) => this.isColumnPinnable(child)) : true;
  }

  public isColumnPinned(column: SharepointChoiceColumn, parent?: SharepointChoiceColumn): boolean {
    return this.pinnedSide(column, parent) !== undefined;
  }

  private pinnedSide(column: SharepointChoiceColumn, parent?: SharepointChoiceColumn): SharepointChoicePinSide | undefined {
    if (!this.selectedTab || !this.isColumnPinnable(column)) return undefined;
    const pinned = this.pinnedColumns[this.selectedTab] || [];
    const sides = this.pinnedSides[this.selectedTab] || {};
    const key = this.columnKey(column);
    if (pinned.includes(key)) return sides[key] ?? "left";
    if (parent) {
      const parentKey = this.columnKey(parent);
      if (pinned.includes(parentKey)) return sides[parentKey] ?? "left";
    }
    return undefined;
  }

  private initialPinSide(
    column: SharepointChoiceColumn,
    parent: SharepointChoiceColumn | undefined,
    visibleColumns: SharepointChoiceColumn[],
  ): SharepointChoicePinSide {
    const leaves = this.leafColumnEntries(visibleColumns);
    const range = this.columnRange(column, parent, leaves);
    return range.start < leaves.length / 2 ? "left" : "right";
  }

  private leafColumnEntries(
    columns: SharepointChoiceColumn[],
  ): Array<{ column: SharepointChoiceColumn; parent?: SharepointChoiceColumn }> {
    return columns.flatMap((column) =>
      column.children?.length
        ? column.children.map((child) => ({ column: child, parent: column }))
        : [{ column }],
    );
  }

  private columnRange(
    column: SharepointChoiceColumn,
    parent: SharepointChoiceColumn | undefined,
    leaves: Array<{ column: SharepointChoiceColumn; parent?: SharepointChoiceColumn }>,
  ): { start: number; end: number } {
    const indices = column.children?.length
      ? leaves.flatMap((entry, index) => (column.children!.includes(entry.column) ? [index] : []))
      : leaves.flatMap((entry, index) =>
          entry.column === column && entry.parent === parent ? [index] : [],
        );
    if (indices.length) return { start: Math.min(...indices), end: Math.max(...indices) };
    const identityKey = this.columnIdentityKey(column);
    const fieldIndex = identityKey
      ? leaves.findIndex((entry) => this.columnIdentityKey(entry.column) === identityKey)
      : -1;
    return { start: fieldIndex < 0 ? 0 : fieldIndex, end: fieldIndex < 0 ? 0 : fieldIndex };
  }

  private columnWidth(
    column: SharepointChoiceColumn,
    table: HTMLTableElement | undefined,
  ): number {
    const key = this.columnKey(column);
    const header = Array.from(table?.querySelectorAll<HTMLTableCellElement>("thead th[data-column-key]") ?? []).find(
      (cell) => cell.dataset["columnKey"] === key,
    );
    return header?.offsetWidth || column.width || 35;
  }

  public showPinToggle(column: SharepointChoiceColumn): boolean {
    return this.isColumnPinnable(column) && (!!column.children?.length || !column.filter || column.filter === "none");
  }

  public pinnedLeft(
    col: SharepointChoiceColumn,
    visibleColumns: SharepointChoiceColumn[],
    parent?: SharepointChoiceColumn,
  ): number | null {
    const side = this.pinnedSide(col, parent);
    if (!side) return null;
    const table = this.tableElement?.nativeElement;
    const selectionWidth =
      table?.querySelector<HTMLTableCellElement>("thead th[data-selection-column]")?.offsetWidth ?? 0;
    const leaves = this.leafColumnEntries(visibleColumns);
    if (side === "right") {
      return (
        selectionWidth +
        leaves.reduce((left, entry) => {
          if (this.pinnedSide(entry.column, entry.parent) !== "left") return left;
          return left + this.columnWidth(entry.column, table);
        }, 0)
      );
    }
    const range = this.columnRange(col, parent, leaves);
    return selectionWidth + leaves.slice(0, range.start).reduce((left, entry) => {
      if (this.pinnedSide(entry.column, entry.parent) !== "left") return left;
      return left + this.columnWidth(entry.column, table);
    }, 0);
  }

  public pinnedRight(
    col: SharepointChoiceColumn,
    visibleColumns: SharepointChoiceColumn[],
    parent?: SharepointChoiceColumn,
  ): number | null {
    const side = this.pinnedSide(col, parent);
    if (!side) return null;
    const table = this.tableElement?.nativeElement;
    const leaves = this.leafColumnEntries(visibleColumns);
    if (side === "left") {
      return leaves.reduce((right, entry) => {
        if (this.pinnedSide(entry.column, entry.parent) !== "right") return right;
        return right + this.columnWidth(entry.column, table);
      }, 0);
    }
    const range = this.columnRange(col, parent, leaves);
    return leaves.slice(range.end + 1).reduce((right, entry) => {
      if (this.pinnedSide(entry.column, entry.parent) !== "right") return right;
      return right + this.columnWidth(entry.column, table);
    }, 0);
  }

  private resetScrollPosition(): void {
    const wrapper = this.tableElement?.nativeElement.closest<HTMLElement>(".table-wrapper");
    if (!wrapper) return;
    wrapper.scrollLeft = 0;
    wrapper.scrollTop = 0;
  }

  private resetFilters(resetColumnOrder: boolean = true): void {
    this.sort = {};
    this.filter = {};
    if (resetColumnOrder) {
      this.columnOrder = {};
      this.hiddenColumns = {};
      this.pinnedColumns = {};
      this.pinnedSides = {};
    }
  }

  private showClearButton(): boolean {
    return this.hasActiveValue(this.search) || this.hasActiveValue(this.sort) || this.hasActiveValue(this.filter);
  }

  // Search is controlled by the parent and column layout is intentionally retained.
  private clearTable(event?: Event): void {
    this.resetFilters(false);
    this.cleared.emit();
  }

  private async exportTable(currentRows: SharepointChoiceRow[]): Promise<void> {
    try {
      await this.exportTableCore(currentRows);
    } catch (error) {
      this.errorHandler.handleError(error);
    }
  }

  private async exportTableCore(currentRows: SharepointChoiceRow[]): Promise<void> {
    if (!this.export || !this.selectedTab) return;

    const columnsForExport: SharepointChoiceColumn[] = [];
    this.fields(this.selectedTab).forEach((col) => {
      if (col.field) columnsForExport.push(col);
      col.children?.forEach((child) => {
        if (child.field) columnsForExport.push(child);
      });
    });

    const baseContext = {
      tab: this.selectedTab,
      filteredRows: currentRows,
      selectedRows: currentRows.filter((row) => row._selected),
      visibleColumns: columnsForExport,
    };

    let sourceRows = baseContext.filteredRows;
    if (typeof this.export.sourceRows === "function") sourceRows = await this.export.sourceRows(baseContext);
    else if (this.export.sourceRows === "selected") sourceRows = baseContext.selectedRows;
    else if (this.export.sourceRows === "selected-or-filtered")
      sourceRows = baseContext.selectedRows.length > 0 ? baseContext.selectedRows : baseContext.filteredRows;

    const context: SharepointChoiceExportContext = {
      ...baseContext,
      sourceRows,
    };

    let columns = context.visibleColumns
      .filter((col) => !!col.field)
      .map(
        (col) =>
          ({
            header: col.headerName ?? col.field!,
            key: col.field!,
            width: col.width,
          }) as SharepointChoiceExportColumn,
      );
    if (typeof this.export.columns === "function") columns = await this.export.columns(context);
    else if (this.export.columns) columns = this.export.columns;

    let rows = context.sourceRows.map((row) => {
      const exportRow: Record<string, unknown> = {};
      columns.forEach((column) => {
        if (!column.key) return;
        exportRow[column.key] = column.key
          .split(".")
          .reduce<unknown>((value, part) => (value == null ? null : (value as Record<string, unknown>)[part]), row);
      });
      return exportRow;
    });
    if (typeof this.export.rows === "function") rows = await this.export.rows(context);
    else if (this.export.rows) rows = this.export.rows;

    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet(
      (typeof this.export.sheetName === "function" ? this.export.sheetName(context) : this.export.sheetName) || "Sheet",
    );
    const title = typeof this.export.title === "function" ? this.export.title(context) : this.export.title;

    worksheet.columns = columns;
    if (title) {
      const titleValues = Array.isArray(title) ? title : [title];
      const titleRow = worksheet.insertRow(1, titleValues);
      titleRow.font = { bold: true };
    }

    rows.forEach((row) => worksheet.addRow(row));

    if (this.export.autoWidth !== false)
      worksheet.columns.forEach((column) => {
        if (!column || typeof column.eachCell !== "function") return;

        let maxLength = 2;
        column.eachCell((cell) => {
          if (!cell?.value) return;
          maxLength = Math.max(maxLength, cell.value.toString().length);
        });
        column.width = column.width && maxLength + 2 < column.width ? column.width : maxLength + 2;
      });

    const data = await workbook.xlsx.writeBuffer();
    const file = new Blob([data], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    const url = URL.createObjectURL(file);
    const link = document.createElement("a");
    link.href = url;
    link.download =
      (typeof this.export.fileName === "function" ? this.export.fileName(context) : this.export.fileName) ||
      `${context.tab}.xlsx`;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  private async shareTable(): Promise<void> {
    this.shareCopied = false;
    clearTimeout(this._shareFeedbackTimeout);
    try {
      const url = new URL(window.location.href);
      url.searchParams.set(
        "spc-table",
        JSON.stringify({
          prefix: this.prefix,
          selectedTab: this.selectedTab ?? null,
          sort: this.sort,
          filter: this.filter,
          columnOrder: this.columnOrder,
          hiddenColumns: this.hiddenColumns,
          pinnedColumns: this.pinnedColumns,
          pinnedSides: this.pinnedSides,
          pageSize: this.pageSize,
          pageNumber: this.pageNumber,
          search: this.search ?? null,
          columnWidths: this.getColumnWidths(),
        }),
      );
      await navigator.clipboard.writeText(url.toString());
      this.shareCopied = true;
      this.chRef.markForCheck();
      this._shareFeedbackTimeout = setTimeout(() => {
        this.shareCopied = false;
        this.chRef.markForCheck();
      }, 2000);
    } catch (error) {
      this.errorHandler.handleError(error);
    }
  }

  private getColumnWidths(): Array<{ field: string; width: number }> {
    const widths: Array<{ field: string; width: number }> = [];
    const collect = (columns: SharepointChoiceColumn[]) => {
      for (const column of columns) {
        const key = this.columnIdentityKey(column);
        if (key && typeof column.width === "number" && Number.isFinite(column.width)) widths.push({ field: key, width: column.width });
        if (column.children) collect(column.children);
      }
    };
    collect(this.allCols);
    return widths;
  }

  private applySharedColumnWidths(): void {
    if (!this._sharedColumnWidths || this.allCols.length === 0) return;

    const apply = (columns: SharepointChoiceColumn[]) => {
      for (const column of columns) {
        const width = this._sharedColumnWidths?.get(this.columnIdentityKey(column) ?? "");
        if (width !== undefined) column.width = width;
        if (column.children) apply(column.children);
      }
    };
    apply(this.allCols);
    this._sharedColumnWidths = undefined;
    this._colsCache.clear();
  }

  private applySharedPageNumber(): void {
    const requestedPage = this._sharedPageNumber;
    if (requestedPage === undefined || this.loading) return;

    const rowCount = this.selectedTab ? this.rows(this.selectedTab).length : 0;
    const pageCount = Math.max(1, Math.ceil(rowCount / this.pageSize));
    this.pageNumber = Math.min(requestedPage, pageCount);
    this._sharedPageNumber = undefined;
  }

  private restoreSharedState(): void {
    if (this._shareInputsInitialized) return;

    const serialized = new URL(window.location.href).searchParams.get("spc-table");
    if (!serialized) return;

    try {
      const state: unknown = JSON.parse(serialized);
      if (!isRecord(state) || state["prefix"] !== this.prefix) return;

      if (state["sort"] !== undefined) {
        this._sort = this.normalizeSort(state["sort"]);
        this.setStorage("Sort", this._sort);
      }
      if (state["filter"] !== undefined) {
        this._filter = this.normalizeFilter(state["filter"]);
        this.setStorage("Filter", this._filter);
      }
      if (state["columnOrder"] !== undefined) {
        this._columnOrder = this.normalizeStringArrayMap(state["columnOrder"], "columnOrder");
        this.setStorage("Order", this._columnOrder);
      }
      if (state["hiddenColumns"] !== undefined) {
        this._hiddenColumns = this.normalizeStringArrayMap(state["hiddenColumns"], "hiddenColumns");
        this.setStorage("Hide", this._hiddenColumns);
      }
      if (state["pinnedColumns"] !== undefined) {
        this._pinnedColumns = this.normalizeStringArrayMap(state["pinnedColumns"], "pinnedColumns");
        this.setStorage("Pin", this._pinnedColumns);
      }
      if (state["pinnedSides"] !== undefined) {
        this._pinnedSides = this.normalizePinSides(state["pinnedSides"]);
        this.setStorage("PinSide", this._pinnedSides);
      }
      if (typeof state["selectedTab"] === "string") {
        this._selectedTab = state["selectedTab"];
        this.setStorage("Tab", this._selectedTab);
      }
      if (state["pageSize"] !== undefined) {
        this._pageSize = this.normalizePageSize(state["pageSize"]);
        this.setStorage("Size", this._pageSize);
      }
      if (Object.hasOwn(state, "pageNumber")) {
        const pageNumber = state["pageNumber"];
        if (typeof pageNumber === "number" && Number.isSafeInteger(pageNumber) && pageNumber >= 1)
          this._sharedPageNumber = pageNumber;
        else this.reportInvalidInput('sharedState["pageNumber"]', "a positive safe integer", pageNumber);
      }
      if (Object.hasOwn(state, "search")) {
        this._sharedSearchIncluded = true;
        if (state["search"] === null) this._search = undefined;
        else if (isSharepointChoiceRowChild(state["search"])) this._search = state["search"];
        else {
          this._sharedSearchIncluded = false;
          this.reportInvalidInput('sharedState["search"]', "a search object or null", state["search"]);
        }
      }
      if (Array.isArray(state["columnWidths"])) {
        const widths = new Map<string, number>();
        for (const entry of state["columnWidths"]) {
          if (
            isRecord(entry) &&
            typeof entry["field"] === "string" &&
            typeof entry["width"] === "number" &&
            Number.isFinite(entry["width"]) &&
            entry["width"] > 0
          ) {
            widths.set(entry["field"], entry["width"]);
          }
        }
        this._sharedColumnWidths = widths;
        this.applySharedColumnWidths();
      }

      this.pageNumber = 1;
      this._colsCache.clear();
      this.invalidateRows(true);
    } catch (error) {
      this.errorHandler.handleError(error);
    }
  }

  private columnToggle(col: SharepointChoiceColumn, tab: string): void {
    const currentHidden = { ...this.hiddenColumns };
    const key = this.columnIdentityKey(col);
    if (!key) return;

    if (!currentHidden[tab]) currentHidden[tab] = [];

    if (!this.isHidden(col, tab)) currentHidden[tab] = [...currentHidden[tab], key];
    else currentHidden[tab] = currentHidden[tab].filter((hiddenKey) => hiddenKey != key);

    // Reassign to trigger setter
    this.hiddenColumns = currentHidden;
  }

  private toggleRow(col: SharepointChoiceColumn, checked: boolean): void {
    this.allTabs.forEach((tabName) => {
      if (checked && !this.isHidden(col, tabName)) this.columnToggle(col, tabName);
      else if (!checked && this.isHidden(col, tabName)) this.columnToggle(col, tabName);
    });
  }

  private toggleChildren(col: SharepointChoiceColumn, tab: string | null, checked: boolean): void {
    this.allTabs
      .filter((tabName) => !tab || tabName == tab)
      .forEach((tabName) => {
        if (!col.children) return;
        col.children.forEach((child) => {
          if (checked && !this.isHidden(child, tabName)) this.columnToggle(child, tabName);
          else if (!checked && this.isHidden(child, tabName)) this.columnToggle(child, tabName);
        });
      });
  }

  private isReorderable(col: SharepointChoiceColumn, parent?: SharepointChoiceColumn): boolean {
    return !!this.getColumnDragKey(col, parent);
  }

  private dragStart(event: DragEvent, col: SharepointChoiceColumn, parent?: SharepointChoiceColumn): void {
    const dragKey = this.getColumnDragKey(col, parent);
    if (!this.selectedTab || !dragKey) return;

    this._dragColumn = col;
    this._dragParent = parent;

    if (event.dataTransfer) {
      event.dataTransfer.effectAllowed = "move";
      event.dataTransfer.dropEffect = "move";
      event.dataTransfer.setData("text/plain", dragKey);
    }
  }

  private dragOver(event: DragEvent, col: SharepointChoiceColumn, parent?: SharepointChoiceColumn): void {
    if (!this.canDropColumn(col, parent)) return;

    event.preventDefault();
    if (event.dataTransfer) event.dataTransfer.dropEffect = "move";
  }

  private dragDrop(event: DragEvent, col: SharepointChoiceColumn, parent?: SharepointChoiceColumn): void {
    if (!this.canDropColumn(col, parent) || !this.selectedTab || !this._dragColumn) return;

    event.preventDefault();
    event.stopPropagation();

    const nextOrder = parent
      ? this.moveField(
          this.columnOrder[this.selectedTab] || [],
          this._dragColumn.field || "",
          col.field || "",
          (parent.children || []).filter((sibling) => !!sibling.field).map((sibling) => sibling.field as string),
        )
      : this.moveColumnGroup(
          this.columnOrder[this.selectedTab] || [],
          this._dragColumn,
          col,
          this.fields(this.selectedTab),
        );

    this.columnOrder = {
      ...this.columnOrder,
      [this.selectedTab]: nextOrder,
    };

    this._suppressHeaderClick = true;
    this.dragEnd();
  }

  private dragEnd(): void {
    this._dragColumn = undefined;
    this._dragParent = undefined;
  }

  // handle column resizing drag
  private startResize(event: MouseEvent, col: SharepointChoiceColumn): void {
    event.preventDefault();
    event.stopPropagation();
    this._resizeCleanup?.();
    const startX = event.pageX;
    const target = event.target as HTMLElement;
    const startWidth = target.parentNode ? (target.parentNode as HTMLElement).offsetWidth : col.width || 100;
    const min = parseInt(target.getAttribute("start-width") || "0");
    // The first rendered width is intentionally retained as this column's minimum width.
    if (!min) target.setAttribute("start-width", startWidth.toString());
    target.style.border = "1px solid #000";

    let onMouseUp: (e: MouseEvent) => void;
    let onWindowBlur: () => void;
    const onMouseMove = (e: MouseEvent) => {
      target.style.right = startX - e.pageX + "px";
    };
    const cleanup = () => {
      document.removeEventListener("mousemove", onMouseMove);
      document.removeEventListener("mouseup", onMouseUp);
      window.removeEventListener("blur", onWindowBlur);
      target.style.border = "none";
      target.style.right = "0px";
      if (this._resizeCleanup === cleanup) this._resizeCleanup = undefined;
    };
    onMouseUp = (mouseEvent: MouseEvent) => {
      cleanup();
      const newWidth = Math.max(startWidth + (mouseEvent.pageX - startX), min);
      col.width = newWidth;
      this.chRef.markForCheck();
    };
    onWindowBlur = () => cleanup();
    this._resizeCleanup = cleanup;
    document.addEventListener("mousemove", onMouseMove);
    document.addEventListener("mouseup", onMouseUp);
    window.addEventListener("blur", onWindowBlur);
  }

  // handle cell click or row click, return true or false to current cell editing, done via then to avoid await in template as it doesnt impact outcome
  private handleCellClick(
    col: SharepointChoiceColumn,
    row: SharepointChoiceRow,
    event: Event | SharepointChoiceChangeEvent,
  ): void {
    const eventTarget = event.target instanceof Element ? event.target : undefined;
    const isChoice = eventTarget?.tagName == "APP-CHOICE";
    if (isChoice && col.field) this.clearPasteInvalid(row, col.field);
    // if its editable and not editing already (spc onchange from app-choice will return the component tag)
    if (col.spec && col.field && !isChoice) {
      // show this app-choice for editing early to later get focus
      row._editing = col.field;
      this.chRef.markForCheck();
      // get the target cell to focus after render
      let cellTarget = eventTarget;
      // ensure we are at the cell level not any inner nodes
      while (cellTarget && cellTarget.tagName != "TD") cellTarget = cellTarget.parentElement ?? undefined;
      // failed to find TD then end
      if (!cellTarget) return;
      // await render, init, all internals of app-choice then focus to edit
      // The fixed delay is intentional: nested choice controls may need time to load and initialize their options.
      setTimeout(() => {
        cellTarget.querySelector<HTMLElement>("select, textarea, input")?.focus();
      }, 500);
    } else {
      // get the trigger functions in priority order; consumer callback failures are reported and treated as unhandled
      let clickResult: unknown;
      try {
        clickResult = col.cellClicked
          ? col.cellClicked(row, eventTarget)
          : this.rowClicked
            ? this.rowClicked(row, eventTarget)
            : undefined;
      } catch (error) {
        this.errorHandler.handleError(error);
        clickResult = undefined;
      }
      if (!col.cellClicked && !this.rowClicked) this.clicked.emit({ row, target: eventTarget });
      // ensure editing ends/doesnt exist but after using target above
      row._editing = undefined;
      this.chRef.markForCheck();
      // cant clear cache end
      if (!this.selectedTab) return;
      // wont need to clear cache end
      if (!isChoice && !clickResult) return;
      // if it is choice or got a function truethy outward reset cache
      if (!(clickResult instanceof Promise)) {
        this.invalidateRows(true);
        this.chRef.markForCheck();
      } else {
        clickResult
          .then((result: unknown) => {
            const selectedTab = this.selectedTab;
            if (result || isChoice) {
              if (!selectedTab) return;
              this.invalidateRows(true);
              this.chRef.detectChanges();
            }
          })
          .catch((error: unknown) => {
            this.errorHandler.handleError(error);
          });
      }
    }
  }

  private handleCellFocusOut(row: SharepointChoiceRow, event: FocusEvent): void {
    if (this.allEditing || !row._editing) return;
    const cell = event.currentTarget;
    const nextTarget = event.relatedTarget;
    if (!(cell instanceof HTMLElement) || (nextTarget instanceof Node && cell.contains(nextTarget))) return;
    row._editing = undefined;
    this.chRef.markForCheck();
  }

  private handleCellPaste(col: SharepointChoiceColumn, row: SharepointChoiceRow, event: ClipboardEvent): void {
    if (!this.allEditing || !col.field || !col.spec) return;
    if (event.target instanceof HTMLElement && event.target.closest("[contenteditable='true']")) return;

    const clipboardText = event.clipboardData?.getData("text/plain");
    if (!clipboardText || !/[\t\r\n]/.test(clipboardText)) return;

    const values = this.parsePastedCells(clipboardText);
    if (values.length === 0) return;

    const tab = this.selectedTab;
    const cell = event.currentTarget;
    const tableElement = cell instanceof HTMLElement ? cell.closest("table") : null;
    if (!tab || !tableElement) return;

    const visibleColumns = this.fields(tab).flatMap((column) => (column.children?.length ? column.children : [column]));
    const startColumn = visibleColumns.findIndex((column) => column.field === col.field);
    const visibleRows = this.currentPageRows(this.rows(tab));
    const startRow = visibleRows.indexOf(row);
    if (startColumn < 0 || startRow < 0) return;

    const renderedRows = tableElement.querySelectorAll("tbody tr[role='row']");
    for (let rowOffset = 0; rowOffset < values.length && startRow + rowOffset < visibleRows.length; rowOffset++) {
      const pastedRow = values[rowOffset]!;
      const cells = renderedRows[startRow + rowOffset]?.querySelectorAll<HTMLTableCellElement>("td[role='cell']");
      if (!cells) continue;

      for (
        let columnOffset = 0;
        columnOffset < pastedRow.length && startColumn + columnOffset < visibleColumns.length;
        columnOffset++
      ) {
        const targetColumn = visibleColumns[startColumn + columnOffset]!;
        if (!targetColumn.field || !targetColumn.spec) continue;

        const targetRow = visibleRows[startRow + rowOffset]!;
        const targetCell = Array.from(cells).find(
          (candidate) => candidate.dataset["columnField"] === targetColumn.field,
        );
        const choice = targetCell?.querySelector("app-choice");
        const control = choice?.querySelector<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>(
          "input:not([type='hidden']):not([name$='_Search']):not([name$='_Validator']), select, textarea",
        );
        const value = pastedRow[columnOffset]!;
        const fieldType = targetColumn.spec.TypeAsString;
        if (fieldType === "MultiChoice") {
          if (control?.disabled || (control && "readOnly" in control && control.readOnly)) continue;
          this.markPasteTouched(targetColumn, targetRow);
          const availableValues = targetColumn.spec.Choices ?? [];
          const trimmedValue = value.trim();
          const requestedValues = !trimmedValue
            ? []
            : availableValues.includes(trimmedValue)
              ? [trimmedValue]
              : trimmedValue
                  .split(/[;,]/)
                  .map((part) => part.trim())
                  .filter(Boolean);
          const selectedValues = [...new Set(requestedValues.filter((item) => availableValues.includes(item)))];
          const hasUnknownValues = requestedValues.some((item) => !availableValues.includes(item));
          this.setFieldValue(targetRow, targetColumn.field, {
            __metadata: { type: "Collection(Edm.String)" },
            results: selectedValues,
          });
          if (control?.tagName === "SELECT") {
            const multiSelect = control as HTMLSelectElement;
            for (const option of Array.from(multiSelect.options))
              option.selected = selectedValues.includes(option.value);
            this.dispatchPasteInput(multiSelect);
            this.setFieldValue(targetRow, targetColumn.field, {
              __metadata: { type: "Collection(Edm.String)" },
              results: selectedValues,
            });
          } else if (!control) {
            this.markPasteInvalid(targetColumn, targetRow);
          }
          if (hasUnknownValues) this.markPasteInvalid(targetColumn, targetRow);
          continue;
        }
        if (fieldType === "Choice") {
          if (control?.disabled || (control && "readOnly" in control && control.readOnly)) continue;
          this.markPasteTouched(targetColumn, targetRow);
          const isAvailable = targetColumn.spec.Choices?.includes(value) ?? false;
          if (!isAvailable && !targetColumn.spec.FillInChoice) {
            this.markPasteInvalid(targetColumn, targetRow);
            continue;
          }

          this.setFieldValue(targetRow, targetColumn.field, value);
          const select = choice?.querySelector<HTMLSelectElement>("select:not([multiple])");
          const radio = Array.from(choice?.querySelectorAll<HTMLInputElement>('input[type="radio"]') ?? []).find(
            (candidate) => candidate.value === value,
          );
          const fillIn = choice?.querySelector<HTMLInputElement>("input[name$='_Other']");
          if (isAvailable && select) {
            select.value = value;
            this.dispatchPasteInput(select);
          } else if (isAvailable && radio) {
            radio.checked = true;
            this.dispatchPasteInput(radio);
          } else if (fillIn) {
            fillIn.value = value;
            this.dispatchPasteInput(fillIn);
          }
          this.setFieldValue(targetRow, targetColumn.field, value);
          if (!isAvailable) this.markPasteInvalid(targetColumn, targetRow);
          continue;
        }
        if (!control) {
          this.markPasteInvalid(targetColumn, targetRow);
          continue;
        }
        if (control.disabled || ("readOnly" in control && control.readOnly)) continue;
        this.markPasteTouched(targetColumn, targetRow);

        if (fieldType === "User" || fieldType === "UserMulti") {
          control.value = value;
          this.dispatchPasteInput(control);
          this.markPasteInvalid(targetColumn, targetRow);
          continue;
        }

        if (!this.supportsSimplePaste(targetColumn)) {
          this.markPasteInvalid(targetColumn, targetRow);
          continue;
        }

        if (control instanceof HTMLInputElement && control.type === "checkbox") {
          const normalized = value.trim().toLowerCase();
          if (!["true", "1", "yes", "false", "0", "no"].includes(normalized)) {
            this.markPasteInvalid(targetColumn, targetRow);
            continue;
          }
          control.checked = ["true", "1", "yes"].includes(normalized);
          this.dispatchPasteInput(control);
        } else if (control instanceof HTMLInputElement && control.type === "radio") {
          const matchingRadio = Array.from(
            choice?.querySelectorAll<HTMLInputElement>('input[type="radio"]') ?? [],
          ).find((radio) => radio.value === value);
          if (!matchingRadio || matchingRadio.disabled) {
            this.markPasteInvalid(targetColumn, targetRow);
            continue;
          }
          matchingRadio.checked = true;
          this.dispatchPasteInput(matchingRadio);
        } else if (control.tagName === "SELECT") {
          const select = control as HTMLSelectElement;
          if (!Array.from(select.options).some((option) => option.value === value)) {
            const fillIn = targetColumn.spec.FillInChoice
              ? choice?.querySelector<HTMLInputElement>("input[name$='_Other']")
              : null;
            if (fillIn) {
              fillIn.value = value;
              this.dispatchPasteInput(fillIn);
            }
            this.markPasteInvalid(targetColumn, targetRow);
            continue;
          } else {
            select.value = value;
            this.dispatchPasteInput(select);
          }
        } else {
          control.value = value;
          const invalidValue = control.value !== value;
          this.dispatchPasteInput(control);
          const invalidNumericPaste =
            ["Number", "Currency", "Integer"].includes(fieldType ?? "") &&
            value.trim() !== "" &&
            typeof this.fieldValue(targetRow, targetColumn.field) !== "number";
          const numericValue = Number(value.replace(/[,\s\u00a0\u202f]/g, ""));
          const invalidNumericRange =
            Number.isFinite(numericValue) &&
            ((targetColumn.spec.Min != null && numericValue < targetColumn.spec.Min) ||
              (targetColumn.spec.Max != null && numericValue > targetColumn.spec.Max));
          const invalidControlValue =
            invalidValue ||
            control.validity.badInput ||
            control.validity.patternMismatch ||
            control.validity.typeMismatch ||
            control.validity.rangeOverflow ||
            control.validity.rangeUnderflow ||
            control.validity.stepMismatch;
          if (invalidControlValue || invalidNumericPaste || invalidNumericRange)
            this.markPasteInvalid(targetColumn, targetRow);
        }
      }
    }

    event.preventDefault();
  }

  private supportsSimplePaste(column: SharepointChoiceColumn): boolean {
    switch (column.spec?.TypeAsString) {
      case "Text":
      case "Number":
      case "Currency":
      case "Integer":
      case "DateTime":
      case "Boolean":
      case "Choice":
        return true;
      case "Note":
        return column.spec.RichText !== true;
      default:
        return false;
    }
  }

  private markPasteTouched(col: SharepointChoiceColumn, row: SharepointChoiceRow, invalid = false): void {
    if (!col.field) return;

    const previousState =
      this._pasteFieldStates.get(row)?.get(col.field) ??
      this._latestFieldStates.get(row)?.get(col.field) ??
      row._editState?.fields[col.field];
    const errors = { ...previousState?.errors };
    if (invalid) errors["paste"] = true;
    const isInvalid = !!previousState?.invalid || invalid || Object.keys(errors).length > 0;
    const state: SharepointChoiceFieldState = {
      ...previousState,
      dirty: true,
      pristine: false,
      touched: true,
      untouched: false,
      valid: !isInvalid && !previousState?.pending,
      invalid: isInvalid,
      pending: previousState?.pending ?? false,
      disabled: previousState?.disabled ?? false,
      errors,
    };
    let fieldStates = this._pasteFieldStates.get(row);
    if (!fieldStates) {
      fieldStates = new Map();
      this._pasteFieldStates.set(row, fieldStates);
    }
    fieldStates.set(col.field, state);
    this.updateRowEditState(col, row, state);
  }

  private markPasteInvalid(col: SharepointChoiceColumn, row: SharepointChoiceRow): void {
    this.markPasteTouched(col, row, true);
  }

  private dispatchPasteInput(control: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement): void {
    this._handlingPaste = true;
    try {
      control.dispatchEvent(new Event("input", { bubbles: true }));
      control.dispatchEvent(new Event("change", { bubbles: true }));
    } finally {
      this._handlingPaste = false;
    }
  }

  private clearPasteInvalid(row: SharepointChoiceRow, field: string, fieldState?: SharepointChoiceFieldState): void {
    const fieldStates = this._pasteFieldStates.get(row);
    const invalidState = fieldStates?.get(field);
    if (!invalidState) return;

    this.forgetPasteInvalid(row, field);
    let state = fieldState;
    if (!state) {
      const errors = { ...invalidState.errors };
      delete errors["paste"];
      state = {
        ...invalidState,
        errors,
        invalid: Object.keys(errors).length > 0,
        valid: Object.keys(errors).length === 0 && !invalidState.pending,
      };
    }
    const column = this.fields(this.selectedTab ?? "")
      .flatMap((candidate) => (candidate.children?.length ? candidate.children : [candidate]))
      .find((candidate) => candidate.field === field);
    if (column) this.updateRowEditState(column, row, state);
  }

  private forgetPasteInvalid(row: SharepointChoiceRow, field: string): void {
    const fieldStates = this._pasteFieldStates.get(row);
    fieldStates?.delete(field);
    if (fieldStates?.size === 0) this._pasteFieldStates.delete(row);
  }

  private setFieldValue(row: SharepointChoiceRow, field: string, value: unknown): void {
    const fieldParts = this.fieldPart(field);
    let parent: Record<string, unknown> = row;
    for (let index = 0; index < fieldParts.length - 1; index++) {
      const next = parent[fieldParts[index]!];
      if (!isRecord(next)) return;
      parent = next;
    }
    parent[fieldParts.at(-1)!] = value;
  }

  private parsePastedCells(text: string): string[][] {
    const rows: string[][] = [];
    let row: string[] = [];
    let value = "";
    let quoted = false;

    for (let index = 0; index < text.length; index++) {
      const character = text[index]!;
      if (quoted) {
        if (character === '"' && text[index + 1] === '"') {
          value += '"';
          index++;
        } else if (character === '"') {
          quoted = false;
        } else {
          value += character;
        }
      } else if (character === '"' && value.length === 0) {
        quoted = true;
      } else if (character === "\t") {
        row.push(value);
        value = "";
      } else if (character === "\r" || character === "\n") {
        row.push(value);
        rows.push(row);
        row = [];
        value = "";
        if (character === "\r" && text[index + 1] === "\n") index++;
      } else {
        value += character;
      }
    }

    row.push(value);
    rows.push(row);
    if (text.endsWith("\n") || text.endsWith("\r")) {
      const trailingRow = rows.at(-1);
      if (trailingRow?.length === 1 && trailingRow[0] === "") rows.pop();
    }
    return rows;
  }

  private handleCellStateChange(
    col: SharepointChoiceColumn,
    row: SharepointChoiceRow,
    event: SharepointChoiceFieldStateEvent,
  ): void {
    if (!col.field) return;
    let fieldStates = this._latestFieldStates.get(row);
    if (!fieldStates) {
      fieldStates = new Map();
      this._latestFieldStates.set(row, fieldStates);
    }
    fieldStates.set(col.field, event.state);
    if (!this._handlingPaste && event.state.touched && this._pasteFieldStates.get(row)?.has(col.field)) {
      this.clearPasteInvalid(row, col.field, event.state);
    } else this.updateRowEditState(col, row, event.state);
  }

  private handleCellEdit(field: string | undefined, row: SharepointChoiceRow): void {
    if (!field || this._handlingPaste) return;
    this.clearPasteInvalid(row, field, this._latestFieldStates.get(row)?.get(field));
  }

  private updateRowEditState(
    col: SharepointChoiceColumn,
    row: SharepointChoiceRow,
    fieldState: SharepointChoiceFieldState,
  ): void {
    if (!col.field) return;
    const field = col.field;
    const tab = this.selectedTab;
    const expectedFields = tab ? this.editableFields(tab) : [field];
    const expectedFieldSet = new Set(expectedFields);
    const fields = Object.fromEntries(
      Object.entries(row._editState?.fields ?? {}).filter(([fieldName]) => expectedFieldSet.has(fieldName)),
    );
    const pastedState = this._pasteFieldStates.get(row)?.get(field);
    if (pastedState) {
      const errors = { ...fieldState.errors, ...(pastedState.errors["paste"] ? { paste: true } : {}) };
      const invalid = Object.keys(errors).length > 0;
      fields[field] = {
        ...fieldState,
        dirty: true,
        pristine: false,
        touched: true,
        untouched: false,
        valid: !invalid && !fieldState.pending,
        invalid,
        errors,
      };
    } else {
      fields[field] = fieldState;
    }
    const states = Object.values(fields);
    const complete = expectedFields.every((expectedField) => expectedField in fields);
    const errors: Record<string, boolean> = {};
    for (const [fieldName, state] of Object.entries(fields)) {
      if (state.disabled) continue;
      for (const error of Object.keys(state.errors)) errors[`${fieldName}.${error}`] = true;
    }

    const invalid = states.some((state) => state.invalid && !state.disabled);
    const pending = states.some((state) => state.pending && !state.disabled);
    const rowState: SharepointChoiceRowEditState = {
      complete,
      dirty: states.some((state) => state.dirty),
      pristine: states.every((state) => state.pristine),
      touched: states.some((state) => state.touched),
      untouched: states.every((state) => state.untouched),
      valid: complete && !invalid && !pending,
      invalid,
      pending,
      disabled: states.length > 0 && states.every((state) => state.disabled),
      errors,
      fields,
    };

    this.setRowEditState(row, rowState);
    this.rowStateChange.emit({ row, tab, field, fieldState, state: rowState });
    this.chRef.markForCheck();
  }

  private editableFields(tab: string): string[] {
    return this.fields(tab).flatMap((column) =>
      column.children
        ? column.children.filter((child) => child.field && child.spec).map((child) => child.field!)
        : column.field && column.spec
          ? [column.field]
          : [],
    );
  }

  private setRowEditState(row: SharepointChoiceRow, state: SharepointChoiceRowEditState | undefined): void {
    Object.defineProperty(row, "_editState", {
      configurable: true,
      enumerable: false,
      value: state,
      writable: true,
    });
  }

  private beingObserved(col: SharepointChoiceColumn): boolean {
    return !!col.spec || !!col.cellClicked || this._isObserved;
  }

  private hasPasteError(row: SharepointChoiceRow, field?: string): boolean {
    return !!field && !!row._editState?.fields[field]?.errors["paste"];
  }

  /**
   * Builds a user-facing explanation for an invalid, enabled edited field.
   * @param row Row containing the edit state.
   * @param field Field name, which may use dot notation for nested values.
   * @returns A label and validation summary, or `undefined` if no message applies.
   */
  public invalidFieldMessage(row: SharepointChoiceRow, field?: string): string | undefined {
    if (!field) return undefined;
    const state = row._editState?.fields[field];
    if (!state?.invalid || state.disabled) return undefined;

    const label =
      this.fields(this.selectedTab ?? "")
        .flatMap((column) => (column.children?.length ? column.children : [column]))
        .find((column) => column.field === field)?.headerName ?? field;
    const errors = Object.keys(state.errors);
    const descriptions = [
      ...new Set(
        errors.map((error) => {
          switch (error) {
            case "paste":
              return "pasted value is invalid";
            case "required":
            case "valueMissing":
              return "a required value is missing";
            case "pattern":
            case "patternMismatch":
              return "value does not match the required format";
            case "min":
            case "rangeUnderflow":
              return "value is below the allowed minimum";
            case "max":
            case "rangeOverflow":
              return "value is above the allowed maximum";
            case "step":
            case "stepMismatch":
              return "value does not match the allowed increment";
            case "typeMismatch":
              return "value has an invalid format";
            default:
              return `value is invalid (${error})`;
          }
        }),
      ),
    ];

    return `${label}: ${descriptions.join("; ") || "value is invalid"}`;
  }

  /**
   * Calculates the row hyperlink only if there isnt editable, cell click, row click or clicked first.
   * Consumer callback failures are reported to the error handler and render without a link.
   */
  private hyperlink(row: SharepointChoiceRow): string | undefined {
    try {
      return this.hyperlinkRow?.(row);
    } catch (error) {
      this.errorHandler.handleError(error);
      return undefined;
    }
  }

  private sharepointChoiceField(field: string): string {
    return field.substring(field.lastIndexOf(".") + 1);
  }

  private sharepointChoiceSpec(spec: SharepointChoiceField, field: string): SharepointChoiceList {
    const fieldName = this.sharepointChoiceField(field);
    const choiceSpec: SharepointChoiceList = {};
    choiceSpec[fieldName] = {
      ...spec,
      Title: "",
    };
    return choiceSpec;
  }

  private sharepointChoiceRefreshKey(row: SharepointChoiceRow, field?: string): string {
    return `${row["_tracking"] ?? ""}:${field ?? ""}:${this._rowRefreshKeys.get(row) ?? this._refreshCycle}`;
  }

  private sharepointChoiceForm(row: SharepointChoiceRow, field: string): SharepointChoiceForm {
    const fieldParts = this.fieldPart(field);
    let formValue: unknown = row;
    for (let index = 0; index < fieldParts.length - 1; index++) {
      formValue = (formValue as Record<string, unknown>)[fieldParts[index]!];
    }
    return formValue as SharepointChoiceForm;
  }

  private isHidden(col: SharepointChoiceColumn, tab: string): boolean {
    if (typeof col.hide == "function") return col.hide(tab);
    const identityKey = this.columnIdentityKey(col);
    if (!identityKey || !this.allowHideColumns) return false;
    return this.hiddenColumns[tab]?.includes(identityKey) ?? false;
  }

  // get columns based on tab and hidden state
  private fields(tab: string): SharepointChoiceColumn[] {
    // Return cached result if available (cache cleared on hide changes)
    const cached = this._colsCache.get(tab);
    if (cached && cached.length > 0) return cached;

    const order = new Map<string, number>();
    (this.columnOrder[tab] || []).forEach((field, index) => {
      if (!order.has(field)) order.set(field, index);
    });

    // hide based on tab function or hide state
    const columns = this.allCols
      .filter((column) => {
        return !this.isHidden(column, tab);
      })
      .map((column) => {
        if (column.children) {
          const visibleColumn = { ...column };
          visibleColumn.children = visibleColumn.children?.filter((child) => !this.isHidden(child, tab));
          return visibleColumn;
        }
        return column;
      })
      .filter((column) => {
        if (column.children) return column.children.length > 0;
        return true;
      });

    const ordered = this.orderColumns(columns, order);

    // Cache the result
    this._colsCache.set(tab, ordered);
    return ordered;
  }

  // utility functions
  private niceName(col: SharepointChoiceColumn): string {
    if (col.headerName) return col.headerName;
    if (!col.field) return "";
    const fieldName = col.field.substring(col.field.lastIndexOf(".") + 1);
    return fieldName ? fieldName.charAt(0).toUpperCase() + fieldName.slice(1).replace(/([a-z])([A-Z])/g, "$1 $2") : "";
  }

  private fieldValue(row: SharepointChoiceRow, field?: string): SharepointChoiceRowValue {
    if (!field) return null;
    const fieldParts = this.fieldPart(field);
    let value: SharepointChoiceRowValue = row[fieldParts[0]!];
    for (let index = 1; value && index < fieldParts.length; index++) {
      if (typeof value !== "object" || value instanceof Date || Array.isArray(value)) return undefined;
      value = value[fieldParts[index]!];
    }
    return value;
  }

  private compareFilterValues(fieldValue: SharepointChoiceRowValue, filterValue: number | Date): number | undefined {
    const fieldNumber = fieldValue instanceof Date ? fieldValue.getTime() : Number(fieldValue);
    const filterNumber = filterValue instanceof Date ? filterValue.getTime() : Number(filterValue);
    if (Number.isNaN(fieldNumber) || Number.isNaN(filterNumber)) return undefined;
    if (fieldNumber < filterNumber) return -1;
    if (fieldNumber > filterNumber) return 1;
    return 0;
  }

  private compareRowValues(leftValue: SharepointChoiceRowValue, rightValue: SharepointChoiceRowValue): number {
    const toComparableValue = (value: SharepointChoiceRowValue): string | number | boolean | null | undefined => {
      if (value instanceof Date) return value.getTime();
      if (typeof value === "object" && value !== null) return String(value);
      return value;
    };
    const left = toComparableValue(leftValue);
    const right = toComparableValue(rightValue);

    if (typeof left === "string" && typeof right === "string") {
      if (left < right) return -1;
      if (left > right) return 1;
      return 0;
    }

    const leftNumber = Number(left);
    const rightNumber = Number(right);
    if (Number.isNaN(leftNumber) || Number.isNaN(rightNumber)) return 0;
    if (leftNumber < rightNumber) return -1;
    if (leftNumber > rightNumber) return 1;
    return 0;
  }

  private fieldPart(field: string): Array<string> {
    const cached = this._fieldMapCache.get(field);
    if (cached && cached.length > 0) return cached;
    const parts = field.split(".");
    this._fieldMapCache.set(field, parts);
    return parts;
  }

  private canDropColumn(col: SharepointChoiceColumn, parent?: SharepointChoiceColumn): boolean {
    if (!this.isReorderable(col, parent) || !this._dragColumn) return false;
    const draggedKey = this.getColumnDragKey(this._dragColumn, this._dragParent);
    const targetKey = this.getColumnDragKey(col, parent);
    if (!draggedKey || !targetKey) return false;
    if (draggedKey == targetKey) return false;
    if (!this._dragParent && !parent) return true;
    return this._dragParent === parent;
  }

  private getColumnDragKey(col: SharepointChoiceColumn, parent?: SharepointChoiceColumn): string | undefined {
    const identityKey = this.columnIdentityKey(col);
    if (identityKey) return identityKey;
    if (parent || !col.children?.length) return undefined;

    const explicitName = col.headerName?.trim();
    if (explicitName) return `__group__:${explicitName}`;

    const childKey = col.children
      .map((child) => this.columnIdentityKey(child) || child.headerName || "")
      .filter((value) => !!value)
      .join("|");
    return childKey ? `__group__:${childKey}` : undefined;
  }

  private getColumnIdentityKeys(col: SharepointChoiceColumn): string[] {
    const identityKey = this.columnIdentityKey(col);
    if (identityKey) return [identityKey];
    return col.children?.flatMap((child) => this.getColumnIdentityKeys(child)) || [];
  }

  private moveColumnGroup(
    order: string[],
    draggedColumn: SharepointChoiceColumn,
    targetColumn: SharepointChoiceColumn,
    siblings: SharepointChoiceColumn[],
  ): string[] {
    const nextOrder = order.filter((field, index, values) => !!field && values.indexOf(field) == index);
    const siblingKeys = siblings.flatMap((col) => this.getColumnIdentityKeys(col));
    siblingKeys.forEach((key) => {
      if (!nextOrder.includes(key)) nextOrder.push(key);
    });

    const draggedKeys = this.getColumnIdentityKeys(draggedColumn);
    const targetKeys = this.getColumnIdentityKeys(targetColumn);
    if (draggedKeys.length == 0 || targetKeys.length == 0) return nextOrder;

    const remaining = nextOrder.filter((key) => !draggedKeys.includes(key));
    const targetKey = targetKeys.find((key) => remaining.includes(key));
    if (!targetKey) return nextOrder;

    const targetIndex = remaining.indexOf(targetKey);
    remaining.splice(targetIndex, 0, ...draggedKeys.filter((key) => siblingKeys.includes(key)));
    return remaining;
  }

  private moveField(order: string[], draggedField: string, targetField: string, siblings: string[]): string[] {
    const nextOrder = order.filter((field, index, values) => !!field && values.indexOf(field) == index);

    siblings.forEach((field) => {
      if (!nextOrder.includes(field)) nextOrder.push(field);
    });

    const from = nextOrder.indexOf(draggedField);
    const to = nextOrder.indexOf(targetField);

    if (from < 0 || to < 0) return nextOrder;

    nextOrder.splice(from, 1);
    nextOrder.splice(from < to ? to - 1 : to, 0, draggedField);
    return nextOrder;
  }

  private orderColumns(columns: SharepointChoiceColumn[], order: Map<string, number>): SharepointChoiceColumn[] {
    const ordered = this.sortColumns(columns, order);

    return ordered.map((col) => {
      if (!col.children || col.children.length < 2) return col;

      return {
        ...col,
        children: this.sortColumns(col.children, order, col),
      };
    });
  }

  private sortColumns(
    columns: SharepointChoiceColumn[],
    order: Map<string, number>,
    parent?: SharepointChoiceColumn,
  ): SharepointChoiceColumn[] {
    if (columns.length < 2 || order.size == 0) return columns;

    const reorderable = columns
      .map((col, index) => ({
        col,
        index,
        sortIndex: this.getColumnSortIndex(col, order, parent),
      }))
      .filter((item) => item.sortIndex < Number.MAX_SAFE_INTEGER);
    if (reorderable.length < 2) return columns;

    const sorted = [...reorderable]
      .sort((leftItem, rightItem) => {
        if (leftItem.sortIndex == rightItem.sortIndex) return leftItem.index - rightItem.index;
        return leftItem.sortIndex - rightItem.sortIndex;
      })
      .map((item) => item.col);

    let position = 0;
    return columns.map((col) => {
      if (this.getColumnSortIndex(col, order, parent) >= Number.MAX_SAFE_INTEGER) return col;

      return sorted[position++] ?? col;
    });
  }

  private getColumnSortIndex(
    col: SharepointChoiceColumn,
    order: Map<string, number>,
    parent?: SharepointChoiceColumn,
  ): number {
    if (parent) {
      const identityKey = this.columnIdentityKey(col);
      return identityKey && order.has(identityKey) ? order.get(identityKey)! : Number.MAX_SAFE_INTEGER;
    }

    const indices = this.getColumnIdentityKeys(col)
      .filter((key) => order.has(key))
      .map((key) => order.get(key)!);
    return indices.length > 0 ? Math.min(...indices) : Number.MAX_SAFE_INTEGER;
  }

  private hasActiveValue(value: unknown): boolean {
    if (value === null || value === undefined || value === "") return false;
    if (value instanceof Date) return !isNaN(value.getTime());
    if (Array.isArray(value)) return value.some((item) => this.hasActiveValue(item));
    if (typeof value === "object") return Object.values(value).some((item) => this.hasActiveValue(item));
    return true;
  }

  private isBlank(value: unknown): value is null | undefined | string {
    return value === null || value === undefined || (typeof value === "string" && value.trim() === "");
  }

  private filterDistinct(field?: string, split: boolean = false): SharepointChoiceDistinctValue[] {
    if (!field || !this.allData || !this.selectedTab) return [];

    const tab = this.selectedTab;
    const cacheKey = JSON.stringify([tab, field, split]);
    if (this._distinctCache.has(cacheKey)) return this._distinctCache.get(cacheKey)!;

    const tabData = this.allData[tab];
    if (!tabData) return [];

    const values: SharepointChoiceDistinctValue[] = [];
    tabData.forEach((row) => {
      const cellValue = this.fieldValue(row, field);
      if (this.isBlank(cellValue) && !values.includes("(blanks)")) {
        values.push("(blanks)");
      } else if (cellValue === 0 || cellValue === false || cellValue) {
        // if filter is split then split the value by comma or semicolon and trim to get distinct values for multi choice fields
        if (split && typeof cellValue === "string" && (cellValue.includes(",") || cellValue.includes(";"))) {
          cellValue
            .split(/[,;]/)
            .map((value) => value.trim())
            .forEach((value) => {
              if (!values.includes(value)) values.push(value);
            });
        } else if (!values.includes(cellValue)) {
          values.push(cellValue);
        }
      }
    });
    const sorted = values.sort((leftValue, rightValue) => {
      if (leftValue === "(blanks)") return -1;
      if (rightValue === "(blanks)") return 1;
      const left =
        leftValue instanceof Date ? leftValue.getTime() : typeof leftValue === "object" ? String(leftValue) : leftValue;
      const right =
        rightValue instanceof Date
          ? rightValue.getTime()
          : typeof rightValue === "object"
            ? String(rightValue)
            : rightValue;
      if (typeof left === "string" && typeof right === "string") {
        if (left < right) return -1;
        if (left > right) return 1;
        return 0;
      }
      const leftNumber = Number(left);
      const rightNumber = Number(right);
      if (Number.isNaN(leftNumber) || Number.isNaN(rightNumber)) return 0;
      if (leftNumber < rightNumber) return -1;
      if (leftNumber > rightNumber) return 1;
      return 0;
    });
    this._distinctCache.set(cacheKey, sorted);
    return sorted;
  }

  private currentPageRows(rows: SharepointChoiceRow[]): SharepointChoiceRow[] {
    const cached = this._pageCache;
    if (cached && cached.length > 0) return cached;

    const result = rows.slice((this.pageNumber - 1) * this.pageSize, this.pageNumber * this.pageSize);
    this._pageCache = result;

    return result;
  }

  private trackRow(index: number, row: SharepointChoiceRow): string | number {
    return row._tracking ?? index;
  }

  // get rows based on tab, sort and filter
  private rows(tab: string): SharepointChoiceRow[] {
    // Return cached result if available (cache cleared on filter/sort changes)
    if (this._rowsCache.has(tab)) return this._rowsCache.get(tab)!;

    this._pageCache = [];
    this._isObserved = !!this.rowClicked || this.clicked.observed;
    this._nodeCache.clear();

    const sourceFilters = this.filter[tab] || {};
    let activeFilters: SharepointChoiceFilter[string] = {};

    for (const fieldName in sourceFilters) {
      const fieldFilter = sourceFilters[fieldName];
      if (!fieldFilter) continue;

      activeFilters[fieldName] = { ...fieldFilter };
      if (typeof fieldFilter.greater === "string") activeFilters[fieldName].greater = new Date(fieldFilter.greater);
      if (typeof fieldFilter.less === "string") activeFilters[fieldName].less = new Date(fieldFilter.less);
    }

    const sortEntries = this.sort[tab] || [];

    if (activeFilters["_selected"]) activeFilters = { _selected: activeFilters["_selected"] };

    const hasFilter = Object.keys(activeFilters).some((fieldName) => {
      if (this.isHidden({ field: fieldName }, tab)) return false;
      return true;
    });

    const hasSort =
      sortEntries.length > 0 &&
      sortEntries.some((sortEntry) => {
        if (this.isHidden({ field: sortEntry.field }, tab)) return false;
        return true;
      });

    // never mutate the input array (this.allData[tab]) if there is sorting
    let resultRows: SharepointChoiceRow[] = hasSort ? [...(this.allData[tab] ?? [])] : (this.allData[tab] ?? []);

    if (hasFilter) {
      resultRows = resultRows.filter((row) => {
        // apply all filters
        for (const fieldName in activeFilters) {
          // user hidden columns to skip filters
          if (this.isHidden({ field: fieldName }, tab)) continue;

          const operations = activeFilters[fieldName];
          if (!operations) continue;
          for (const operation of ["contains", "equals", "greater", "less"] as const) {
            const filterValue = operations[operation];
            if (filterValue === null || filterValue === undefined) continue;
            // get the field value
            const cellValue = this.fieldValue(row, fieldName);
            // apply the operation, all inverted as its easier to think about what is required
            if (operation == "contains") {
              if (filterValue === "(blanks)") {
                if (!this.isBlank(cellValue)) return false;
              } else if (!cellValue?.toString()?.toLowerCase()?.includes(filterValue.toString().toLowerCase()))
                return false;
            } else if (operation == "equals") {
              if (Array.isArray(filterValue)) {
                if (
                  !filterValue.some(
                    (selectedValue: string) =>
                      cellValue?.toString() === selectedValue.toString() ||
                      (selectedValue === "(blanks)" && this.isBlank(cellValue)),
                  )
                )
                  return false;
              } else if (
                !(
                  cellValue?.toString() === filterValue.toString() ||
                  (filterValue === "(blanks)" && this.isBlank(cellValue))
                )
              )
                return false;
            } else if (operation == "greater" || operation == "less") {
              if (this.isBlank(cellValue)) return false;
              const comparisonValue = operation === "greater" ? operations.greater : operations.less;
              if (comparisonValue === null || comparisonValue === undefined) continue;
              const comparison = this.compareFilterValues(cellValue, comparisonValue);
              if (comparison === undefined) return false;
              if (operation == "greater" && comparison < 0) return false;
              if (operation == "less" && comparison > 0) return false;
            }
          }
        }
        return true;
      });
    }

    if (hasSort)
      resultRows.sort((leftRow, rightRow) => {
        for (const sortEntry of sortEntries) {
          // user hidden columns to skip sorts
          if (this.isHidden({ field: sortEntry.field }, tab)) continue;

          const leftValue = this.fieldValue(leftRow, sortEntry.field);
          const rightValue = this.fieldValue(rightRow, sortEntry.field);
          const direction = sortEntry.direction == "desc" ? -1 : 1;

          if (leftValue === null && rightValue === null) continue;
          if (leftValue === null) return 1;
          if (rightValue === null) return -1;
          const comparison = this.compareRowValues(leftValue, rightValue);
          if (comparison !== 0) return comparison * direction;
        }

        return 0;
      });

    // Cache the result
    this._rowsCache.set(tab, resultRows);
    return resultRows;
  }

  /**
   * Returns cached or freshly rendered cell content for a column renderer.
   * Consumer renderer failures are reported to the error handler and render as empty content.
   */
  private renderNode(
    col: SharepointChoiceColumn,
    value: SharepointChoiceRowValue,
    row: SharepointChoiceRow,
    rowIndex: number,
    colIndex: number,
    childIndex?: number,
  ): SharepointChoiceRenderContent {
    if (!col.cellRenderer) return null;

    // could return issues if cols hidden and many aren't named at all
    const key = JSON.stringify([
      this.selectedTab ?? "",
      row["_tracking"] ?? rowIndex,
      col.field ?? col.headerName ?? (1000 * colIndex + (childIndex ?? 0)).toString(),
    ]);

    if (!this._nodeCache.has(key)) {
      try {
        this._nodeCache.set(key, col.cellRenderer(value, row, rowIndex));
      } catch (error) {
        this.errorHandler.handleError(error);
        this._nodeCache.set(key, null);
      }
    }
    const content = this._nodeCache.get(key);

    const hyperlink = this.beingObserved(col) ? undefined : this.hyperlink(row);
    if (!hyperlink) return content;

    return {
      content,
      hyperlink,
      hyperlinkTarget: this.hyperlinkTarget,
    };
  }

  // Helper method to determine cell type (reduces template complexity)
  private getCellType(
    col: SharepointChoiceColumn,
    value: SharepointChoiceRowValue,
  ): "renderer" | "date" | "number" | "boolean" | "default" {
    // quick checks for type
    if (col.cellRenderer) return "renderer";
    if (col.filter === "date") return "date";
    if (col.filter === "number") return "number";
    // slower checks based on value
    switch (typeof value) {
      case "number":
        return "number";
      case "boolean":
        return "boolean";
    }
    // check for date object
    return value instanceof Date ? "date" : "default";
  }

  // Helper to format boolean values
  private formatBoolean(value: SharepointChoiceRowValue): string {
    return value === true ? "✔" : value === false ? "✘" : "";
  }

  private datePipeValue(value: SharepointChoiceRowValue): string | number | Date | null | undefined {
    return typeof value === "string" || typeof value === "number" || value instanceof Date ? value : null;
  }

  private numberPipeValue(value: SharepointChoiceRowValue): string | number | null | undefined {
    return typeof value === "string" || typeof value === "number" ? value : null;
  }

  private ceil(number: number): number {
    return Math.ceil(number);
  }
}
