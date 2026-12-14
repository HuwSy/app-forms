import { ChangeDetectorRef, Component, ElementRef, Input, OnInit } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import {
  SharepointChoiceComponent,
  SharepointChoiceLogging,
  SharepointChoiceTable,
  SharepointChoiceUtils,
} from 'sharepoint-choice';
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
} from 'sharepoint-choice';

import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/site-groups';

interface SampleField {
  name: string;
  definition: SharepointChoiceField;
}

@Component({
  selector: 'app-sample',
  templateUrl: './sample.html',
  styleUrls: ['./sample.scss'],
  standalone: true,
  imports: [CommonModule, FormsModule, SharepointChoiceComponent, SharepointChoiceTable],
})
export class SampleComponent implements OnInit {
  @Input() description = 'SharePoint list controls in Angular';
  @Input() context = '';

  readonly columns = [
    { headerName: 'ID', field: 'Id', width: 80 },
    { headerName: 'Title', field: 'Title', cellClicked: (row: SharepointChoiceRow) => this.openDetails(row) },
    { headerName: 'Created', field: 'Created' },
    { headerName: 'Modified', field: 'Modified' },
  ];
  readonly exportOptions: SharepointChoiceExportOptions = {
    fileName: (context) => `${context.tab}.xlsx`,
    sourceRows: 'filtered',
  };
  readonly fileOptions: SharepointChoiceFileOptions = {
    extract: true,
    check: true,
    accept: '.pdf,.docx,.xlsx,.zip,.eml,.msg',
    download: true,
    uploadonly: false,
  };
  readonly rowClicked: SharepointChoiceRowClickHandler = (row) => {
    this.statusMessage = `Selected item ${this.itemId(row) ?? '(unknown ID)'}.`;
    return true;
  };

  listTitle = new URLSearchParams(document.location.search).get('list')?.trim() || 'List';
  loading = true;
  saving = false;
  isFormVisible = false;
  errorMessage: string | undefined;
  statusMessage: string | undefined;
  searchText = '';
  search: SharepointChoiceRowChild = {};
  selectedCount = 0;
  tableData: SharepointChoiceTabs = { 'List items': [] };
  fields: SharepointChoiceList = {};
  permissions: SharepointChoicePermission = { userId: 0, perms: {} };
  selectedRow: SharepointChoiceRow | undefined;
  form: SharepointChoiceForm = {};
  private originalForm: SharepointChoiceForm = {};
  private modalResolve: ((refresh: boolean) => void) | undefined;

  private readonly sharepoint: SharepointChoiceUtils;
  private readonly logger = new SharepointChoiceLogging();

  constructor(
    element: ElementRef<HTMLElement>,
    private readonly changeDetector: ChangeDetectorRef,
  ) {
    this.description = this.description || element.nativeElement.getAttribute('description') || 'SharePoint list controls in Angular';
    this.context = this.context || element.nativeElement.getAttribute('context') || '';
    this.sharepoint = new SharepointChoiceUtils(this.context);
  }

  get editableFields(): SampleField[] {
    return Object.entries(this.fields)
      .filter(
        ([name, field]) =>
          field.ReadOnlyField !== true &&
          field.TypeAsString !== undefined &&
          name !== 'ID' &&
          name !== 'Id',
      )
      .map(([name, definition]) => ({ name, definition }));
  }

  async ngOnInit(): Promise<void> {
    await this.loadList();
  }

  async loadList(): Promise<void> {
    this.loading = true;
    this.errorMessage = undefined;
    this.statusMessage = undefined;
    this.changeDetector.detectChanges();

    try {
      const [fields, permissions, rows] = await Promise.all([
        this.sharepoint.fields(this.listTitle),
        this.sharepoint.permissions(),
        this.sharepoint.listItems<SharepointChoiceRow>(this.listTitle, {
          select: ['Id', 'Title', 'Created', 'Modified'],
          orderBy: { field: 'Modified', ascending: false },
          pageSize: 100,
        }),
      ]);

      this.fields = fields;
      this.permissions = permissions;
      this.tableData = { 'List items': rows };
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

  onSelected(event: { data: SharepointChoiceRow[]; tab: string | undefined }): void {
    this.selectedCount = event.data.length;
  }

  onCleared(): void {
    this.searchText = '';
    this.search = {};
  }

  onClicked(event: { row: SharepointChoiceRow; target: HTMLElement | EventTarget | undefined }): void {
    this.statusMessage = `Table action received for item ${this.itemId(event.row) ?? '(unknown ID)'}.`;
  }

  startNewItem(): void {
    this.form = { Title: '' };
    this.originalForm = {};
    this.isFormVisible = true;
    this.statusMessage = undefined;
  }

  async editSelectedItem(): Promise<void> {
    const row = this.selectedRow;
    const id = row ? this.itemId(row) : undefined;
    if (id === undefined) {
      this.errorMessage = 'The selected row does not contain a valid SharePoint item ID.';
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
    const id = row['Id'];
    return typeof id === 'number' && Number.isInteger(id) ? id : undefined;
  }

  private reportError(error: unknown): void {
    this.errorMessage = error instanceof Error ? error.message : String(error);
    this.logger.handleError(error);
  }
}
