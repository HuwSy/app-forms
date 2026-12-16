import { ChangeDetectorRef, ElementRef, provideZonelessChangeDetection } from "@angular/core";
import { TestBed } from "@angular/core/testing";
import { SharepointChoiceRefresh, SharepointChoiceUtils } from "sharepoint-choice";
import type {
  SharepointChoiceField,
  SharepointChoiceList,
  SharepointChoicePermission,
  SharepointChoiceRow,
} from "sharepoint-choice";
import { afterEach, describe, expect, it, vi } from "vitest";
import { SampleComponent } from "./sample";

vi.hoisted(() => {
  globalThis.fetch = async () => new Response(JSON.stringify({ environmentMappings: [] }), { status: 200 });
});

class TestChangeDetectorRef extends ChangeDetectorRef {
  override detach(): void {}
  override detectChanges(): void {}
  override markForCheck(): void {}
  override reattach(): void {}
}

function createSample(attributes: Record<string, string | null> = {}): SampleComponent {
  return new SampleComponent(
    new ElementRef({ getAttribute: (name: string) => attributes[name] ?? null } as unknown as HTMLElement),
    new TestChangeDetectorRef(),
    TestBed.inject(SharepointChoiceRefresh),
  );
}

afterEach(() => vi.restoreAllMocks());

describe("SampleComponent", () => {
  it("uses the query-string list before the host list attribute", () => {
    const originalUrl = document.location.href;
    window.history.replaceState(null, "", "/?list=Query%20List");

    try {
      expect(createSample({ list: "Host List" }).listTitle).toBe("Query List");
    } finally {
      window.history.replaceState(null, "", originalUrl);
    }
  });

  it("uses the trimmed host list attribute, then falls back to List", () => {
    const originalUrl = document.location.href;
    window.history.replaceState(null, "", "/");

    try {
      expect(createSample({ list: "  Host List  " }).listTitle).toBe("Host List");
      expect(createSample({ list: "  " }).listTitle).toBe("List");
      expect(createSample().listTitle).toBe("List");
    } finally {
      window.history.replaceState(null, "", originalUrl);
    }
  });

  it("opens and closes the SharePoint utilities modal", () => {
    const sample = createSample();

    sample.openUtilitiesModal();
    expect(sample.utilityModalVisible).toBe(true);

    sample.closeUtilitiesModal();
    expect(sample.utilityModalVisible).toBe(false);
  });

  it("opens item details when the ID cell is clicked", async () => {
    const sample = createSample();
    const row: SharepointChoiceRow = { Id: 12, Title: "Example" };
    const idColumn = sample.columns
      .flatMap((column) => (column.children?.length ? column.children : [column]))
      .find(({ field }) => field === "Id");

    expect(idColumn?.cellClicked).toBeDefined();
    const opened = idColumn?.cellClicked?.(row, undefined);

    expect(sample.selectedRow).toBe(row);
    sample.closeDetails();
    await expect(opened).resolves.toBe(false);
  });

  it("shows the document-type dropdown and notes textbox in the demo file list", async () => {
    await TestBed.configureTestingModule({
      imports: [SampleComponent],
      providers: [provideZonelessChangeDetection()],
    }).compileComponents();
    const fixture = TestBed.createComponent(SampleComponent);
    vi.spyOn(fixture.componentInstance, "ngOnInit").mockResolvedValue();
    fixture.componentInstance.startDemo();
    fixture.detectChanges();
    await fixture.whenStable();

    const documents = [...fixture.nativeElement.querySelectorAll("app-choice")].find(
      (field) => field.getAttribute("field") === "Documents",
    );
    const headers = [...(documents?.querySelectorAll("table.files th") ?? [])].map((header) =>
      header.textContent?.trim(),
    );

    expect(headers.some((header) => header?.startsWith("File type"))).toBe(true);
    expect(headers).toContain("Notes");
    expect(documents?.querySelector('app-choice[field="DocumentType"]')).not.toBeNull();
    expect(documents?.querySelector('app-choice[field="Notes"]')).not.toBeNull();
    fixture.destroy();
  });

  it("preserves an invalid required field when pasting into comments on another tab", async () => {
    await TestBed.configureTestingModule({
      imports: [SampleComponent],
      providers: [provideZonelessChangeDetection()],
    }).compileComponents();
    const fixture = TestBed.createComponent(SampleComponent);
    vi.spyOn(fixture.componentInstance, "ngOnInit").mockResolvedValue();
    fixture.componentInstance.startDemo();
    fixture.detectChanges();
    await fixture.whenStable();

    const title = fixture.nativeElement.querySelector('app-choice[field="Title"]') as HTMLElement;
    const titleInput = title.querySelector("input") as HTMLInputElement;
    titleInput.value = "A";
    titleInput.dispatchEvent(new Event("input", { bubbles: true }));
    titleInput.dispatchEvent(new Event("change", { bubbles: true }));
    titleInput.dispatchEvent(new Event("blur"));
    titleInput.dispatchEvent(new FocusEvent("focusout", { bubbles: true }));
    await fixture.whenStable();
    fixture.detectChanges();

    expect(titleInput.classList.contains("ng-invalid")).toBe(true);
    expect(titleInput.classList.contains("ng-touched")).toBe(true);

    const commentsTab = fixture.nativeElement.querySelector("#demo-comments-tab") as HTMLButtonElement;
    commentsTab.click();
    fixture.detectChanges();
    await fixture.whenStable();

    const editor = fixture.nativeElement.querySelector(
      'app-choice[field="NoteField"] [contenteditable="true"]',
    ) as HTMLElement;
    const event = new Event("paste", { bubbles: true, cancelable: true });
    Object.defineProperty(event, "clipboardData", {
      value: {
        items: [],
        getData: (type: string) => (type === "text/html" ? "<p>Pasted comment</p>" : "Pasted comment"),
      },
    });
    editor.dispatchEvent(event);
    await fixture.whenStable();
    fixture.detectChanges();

    expect(fixture.componentInstance.demoForm["NoteField"]).toContain("Pasted comment");
    expect(titleInput.classList.contains("ng-invalid")).toBe(true);
    expect(titleInput.classList.contains("ng-touched")).toBe(true);

    const detailsTab = fixture.nativeElement.querySelector("#demo-details-tab") as HTMLButtonElement;
    detailsTab.click();
    fixture.detectChanges();
    await fixture.whenStable();

    expect(title.querySelector(".Required")).not.toBeNull();
    expect(titleInput.classList.contains("ng-invalid")).toBe(true);
    expect(titleInput.classList.contains("ng-touched")).toBe(true);
    fixture.destroy();
  });

  it("searches live SharePoint titles for suggestions and tracks field feedback", async () => {
    const sample = createSample();
    const listItems = vi
      .spyOn(SharepointChoiceUtils.prototype, "listItems")
      .mockResolvedValue([
        { Id: 1, Title: "Alpha Request" },
        { Id: 3, Title: "ALPHA Follow-up" },
      ]);

    await expect(sample.titleTextOptions.search?.(" alpha ")).resolves.toEqual([
      { Id: 1, Title: "Alpha Request" },
      { Id: 3, Title: "ALPHA Follow-up" },
    ]);
    expect(listItems).toHaveBeenCalledWith(
      "List",
      expect.objectContaining({ select: ["Id", "Title"], filter: "substringof('alpha',Title)", pageSize: 10 }),
    );

    sample.tableData["List items"] = [
      { Id: 1, Title: "Alpha Request" },
      { Id: 2, Title: "Beta Request" },
      { Id: 3, Title: "ALPHA Follow-up" },
    ];

    sample.onChoiceChange({ field: "Title", value: "Alpha Request", target: document.createElement("input") });
    const state = {
      dirty: true,
      pristine: false,
      touched: true,
      untouched: false,
      valid: false,
      invalid: true,
      pending: false,
      disabled: false,
      errors: { required: true },
    };
    sample.onChoiceStateChange({ field: "Title", state });

    expect(sample.titleLastChange).toBe("Alpha Request");
    expect(sample.titleFieldState).toEqual(state);
  });

  it("renders loaded item history even when the Title value did not change", async () => {
    await TestBed.configureTestingModule({
      imports: [SampleComponent],
      providers: [provideZonelessChangeDetection()],
    }).compileComponents();
    const fixture = TestBed.createComponent(SampleComponent);
    const sample = fixture.componentInstance;
    vi.spyOn(sample, "ngOnInit").mockResolvedValue();
    const versions = [
      { Title: "Example", VersionLabel: "2.0", Created: "2026-12-15T10:00:00Z", Modified: "2026-12-15T10:00:00Z" },
      { Title: "Example", VersionLabel: "1.0", Created: "2026-12-14T10:00:00Z", Modified: "2026-12-14T10:00:00Z" },
    ];
    const loadVersions = vi.spyOn(SharepointChoiceUtils.prototype, "version").mockResolvedValue(versions);
    sample.fields = { Title: { TypeAsString: "Text", Title: "Title" } };
    sample.selectedRow = { Id: 12, Title: "Example" };
    fixture.detectChanges();

    await sample.loadHistory();
    fixture.detectChanges();
    await fixture.whenStable();

    const history = fixture.nativeElement.querySelector(".DetailsModal .History pre");
    expect(loadVersions).toHaveBeenCalledWith(12, "List", sample.fields);
    expect(sample.history).toEqual(versions);
    expect(history?.textContent).toContain('"VersionLabel": "2.0"');
    expect(history?.textContent).toContain('"VersionLabel": "1.0"');
    fixture.destroy();
  });

  it("runs change detection when version history finishes loading", async () => {
    const changeDetector = new TestChangeDetectorRef();
    const sample = new SampleComponent(
      new ElementRef({ getAttribute: () => null } as unknown as HTMLElement),
      changeDetector,
      TestBed.inject(SharepointChoiceRefresh),
    );
    sample.selectedRow = { Id: 12, Title: "Example" };
    vi.spyOn(SharepointChoiceUtils.prototype, "version").mockResolvedValue([
      { Title: "Example", VersionLabel: "1.0" },
    ]);
    const detectChanges = vi.spyOn(changeDetector, "detectChanges");

    await sample.loadHistory();

    expect(detectChanges).toHaveBeenCalled();
    expect(sample.historyLoading).toBe(false);
  });

  it("loads every SharePoint field type into the schema editor and inline table", async () => {
    const types: SharepointChoiceField["TypeAsString"][] = [
      "Boolean",
      "MultiChoice",
      "Choice",
      "Integer",
      "Number",
      "Currency",
      "DateTime",
      "Text",
      "Lookup",
      "LookupMulti",
      "Note",
      "Geolocation",
      "URL",
      "Attachments",
      "User",
      "UserMulti",
    ];
    const fields: SharepointChoiceList = {
      Title: { TypeAsString: "Text", Title: "Title" },
      MetaInfo: { TypeAsString: "Text", Title: "MetaInfo" },
      ...Object.fromEntries(
        types.map((type, index) => [
          type === "Attachments" ? "Attachments" : `Field${index}`,
          { TypeAsString: type, Title: `Field ${index}` },
        ]),
      ),
    };
    vi.spyOn(SharepointChoiceUtils.prototype, "fields").mockResolvedValue(fields);
    vi.spyOn(SharepointChoiceUtils.prototype, "permissions").mockResolvedValue({
      userId: 7,
      perms: {},
    } satisfies SharepointChoicePermission);
    const listItems = vi
      .spyOn(SharepointChoiceUtils.prototype, "listItems")
      .mockResolvedValue([{ Id: 1, Title: "Example" }]);
    const sample = createSample();

    await sample.loadList();

    expect(sample.editableFields.map(({ definition }) => definition.TypeAsString)).toEqual(["Text", ...types]);
    const specColumns = sample.columns
      .flatMap((column) => (column.children?.length ? column.children : [column]))
      .filter((column) => column.spec);
    expect(specColumns.map((column) => column.spec?.TypeAsString)).toEqual([
      "Text",
      ...types.filter((type) => type !== "Attachments"),
    ]);
    expect(sample.columns.find((column) => column.field === "Field9")?.filter).toBe("text");
    expect(sample.editableFields.some(({ name }) => name.toLowerCase() === "metainfo")).toBe(false);
    expect(sample.columns.some(({ field }) => field?.toLowerCase() === "metainfo")).toBe(false);
    expect(listItems.mock.calls[0]?.[1]?.select).not.toContain("MetaInfo");
    // auto expands instead
    //expect(listItems.mock.calls[0]?.[1]?.expand).toEqual(["Author", "Editor"]);
  });

  it("loads list items without waiting for the permission lookup", async () => {
    vi.spyOn(SharepointChoiceUtils.prototype, "fields").mockResolvedValue({
      Title: { TypeAsString: "Text", Title: "Title" },
    });
    let resolvePermissions!: (permissions: SharepointChoicePermission) => void;
    vi.spyOn(SharepointChoiceUtils.prototype, "permissions").mockImplementation(
      () =>
        new Promise((resolve) => {
          resolvePermissions = resolve;
        }),
    );
    const listItems = vi
      .spyOn(SharepointChoiceUtils.prototype, "listItems")
      .mockResolvedValue([{ Id: 1, Title: "Example" }]);
    const sample = createSample();
    const loadPromise = sample.loadList();

    try {
      await vi.waitFor(() => expect(listItems).toHaveBeenCalled());
      await loadPromise;
      expect(sample.loading).toBe(false);
      expect(sample.tableData["List items"]).toEqual([{ Id: 1, Title: "Example" }]);
    } finally {
      resolvePermissions({ userId: 7, perms: {} });
      await vi.waitFor(() => expect(sample.permissions.userId).toBe(7));
    }
  });

  it("renders a field control for every supported type in the live sample editor", async () => {
    const types: SharepointChoiceField["TypeAsString"][] = [
      "Boolean",
      "MultiChoice",
      "Choice",
      "Integer",
      "Number",
      "Currency",
      "DateTime",
      "Text",
      "Lookup",
      "LookupMulti",
      "Note",
      "Geolocation",
      "URL",
      "Attachments",
      "User",
      "UserMulti",
    ];
    const fields: SharepointChoiceList = {
      Title: { TypeAsString: "Text", Title: "Title" },
      ...Object.fromEntries(
        types.map((type, index) => [
          type === "Attachments" ? "Attachments" : `Field${index}`,
          { TypeAsString: type, Title: `Field ${index}` },
        ]),
      ),
    };
    vi.spyOn(SharepointChoiceUtils.prototype, "fields").mockResolvedValue(fields);
    vi.spyOn(SharepointChoiceUtils.prototype, "permissions").mockResolvedValue({ userId: 7, perms: {} });
    vi.spyOn(SharepointChoiceUtils.prototype, "listItems").mockResolvedValue([{ Id: 1, Title: "Example" }]);
    await TestBed.configureTestingModule({
      imports: [SampleComponent],
      providers: [provideZonelessChangeDetection()],
    }).compileComponents();
    const fixture = TestBed.createComponent(SampleComponent);
    vi.spyOn(fixture.componentInstance, "ngOnInit").mockResolvedValue();
    fixture.detectChanges();
    await fixture.componentInstance.loadList();
    expect(fixture.nativeElement.querySelector(".Loading")).toBeNull();
    expect(fixture.nativeElement.querySelector("app-table")).not.toBeNull();
    expect(fixture.componentInstance.editableFields).toHaveLength(types.length + 1);
    fixture.componentInstance.startNewItem();
    fixture.detectChanges();
    await fixture.whenStable();

    expect(fixture.nativeElement.querySelectorAll("app-choice")).toHaveLength(types.length + 1);
    for (const type of types) expect(fixture.nativeElement.querySelector(`app-choice .${type}`)).not.toBeNull();
    fixture.destroy();
  });

  it("loads tenant configuration and calls the API with the chosen request options", async () => {
    const sample = createSample();
    const uploaded = { text: async () => JSON.stringify({ tenancy: "tenant-id", graphClient: "client-id" }) };
    const callApi = vi.spyOn(SharepointChoiceUtils.prototype, "callApi").mockResolvedValue({ ok: true });

    await sample.loadApiConfiguration(uploaded as File);
    sample.apiScope = "api://service/items.read";
    sample.apiUrl = "https://api.example.test/items";
    sample.apiMethod = "POST";
    sample.apiBody = '{"itemId":42}';
    await sample.callApi();

    expect(sample.apiTenant).toBe("tenant-id");
    expect(sample.apiClientId).toBe("client-id");
    expect(callApi).toHaveBeenCalledWith(
      "tenant-id",
      "client-id",
      "api://service/items.read",
      "https://api.example.test/items",
      "POST",
      { itemId: 42 },
      "json",
    );
    expect(sample.apiResult).toEqual({ ok: true });
  });

  it("rejects malformed configuration and reports API request failures", async () => {
    const sample = createSample();
    await sample.loadApiConfiguration({ text: async () => "[]" } as File);
    expect(sample.apiConfigMessage).toContain("JSON object");

    vi.spyOn(SharepointChoiceUtils.prototype, "callApi").mockRejectedValue(new Error("Request failed"));
    await sample.callApi();
    expect(sample.apiError).toBe("Request failed");
    expect(sample.apiLoading).toBe(false);
  });

  it("calls a configured endpoint through the library's mapped API helper", async () => {
    const sample = createSample();
    sample.apiMode = "mapped";
    sample.apiEndpoint = "items/list";
    sample.apiScope = "Items.Read";
    sample.apiMethod = "GET";
    sample.apiEnvironment = "SIT";
    const msalApi = vi.spyOn(SharepointChoiceUtils.prototype, "msalApi").mockResolvedValue([{ id: 1 }]);

    await sample.callApi();

    expect(msalApi).toHaveBeenCalledWith("items/list", "Items.Read", "GET", undefined, "json", "SIT");
    expect(sample.apiResult).toEqual([{ id: 1 }]);
  });

  it("validates site search input and reports search failures", async () => {
    const sample = createSample();
    const search = vi.spyOn(SharepointChoiceUtils.prototype, "search").mockRejectedValue(new Error("Search failed"));

    await sample.searchSite();
    expect(search).not.toHaveBeenCalled();
    expect(sample.errorMessage).toBe("Enter a SharePoint search query.");

    sample.siteSearchQuery = "title:sample";
    await sample.searchSite();
    expect(search).toHaveBeenCalledWith("title:sample");
    expect(sample.errorMessage).toBe("Search failed");
    expect(sample.siteSearchLoading).toBe(false);

    sample.siteSearchPageSize = 0;
    await sample.searchSite();
    expect(search).toHaveBeenCalledTimes(1);
    expect(sample.errorMessage).toBe("Search page size must be a positive whole number.");

    sample.siteSearchPageSize = 25;
    await sample.searchSite();
    expect(search).toHaveBeenLastCalledWith("title:sample", 25);
  });

  it("saves only dirty, valid inline rows without table-only metadata", async () => {
    const sample = createSample();
    const row: SharepointChoiceRow = { Id: 3, Title: "Before", Modified: new Date().toISOString() };
    const listItems = vi
      .spyOn(SharepointChoiceUtils.prototype, "listItems")
      .mockResolvedValueOnce([row])
      .mockResolvedValueOnce([{ Id: 3, Title: "After", Modified: new Date().toISOString() }]);
    vi.spyOn(SharepointChoiceUtils.prototype, "fields").mockResolvedValue({
      Title: { TypeAsString: "Text" },
    });
    vi.spyOn(SharepointChoiceUtils.prototype, "permissions").mockResolvedValue({ userId: 7, perms: {} });
    const save = vi.spyOn(SharepointChoiceUtils.prototype, "save").mockResolvedValue(3);

    await sample.loadList();
    row["Title"] = "After";
    row._tracking = "test-row";
    row._editState = {
      complete: true,
      dirty: true,
      pristine: false,
      touched: true,
      untouched: false,
      valid: true,
      invalid: false,
      pending: false,
      disabled: false,
      errors: {},
      fields: {},
    };

    sample.onRowStateChange({
      row,
      tab: "List items",
      field: "Title",
      fieldState: row._editState.fields["Title"]!,
      state: row._editState,
    });
    expect(sample.dirtyRowCount).toBe(1);
    expect(sample.tableData["Recently modified"]).toContain(row);

    await sample.saveInlineChanges();

    expect(save).toHaveBeenCalledWith(
      { Id: 3, Title: "After", Modified: row["Modified"] },
      { Id: 3, Title: "Before", Modified: row["Modified"] },
      "List",
    );
    expect(save).toHaveBeenCalledTimes(1);
    expect(listItems).toHaveBeenCalledTimes(2);
    expect(sample.dirtyRowCount).toBe(0);
    expect(sample.statusMessage).toBe("Saved 1 inline edit.");
  });

  it("blocks saving invalid inline rows", async () => {
    const sample = createSample();
    const row: SharepointChoiceRow = { Id: 4, Title: "Invalid" };
    sample.tableData = { "List items": [row] };
    row._editState = {
      complete: true,
      dirty: true,
      pristine: false,
      touched: true,
      untouched: false,
      valid: false,
      invalid: true,
      pending: false,
      disabled: false,
      errors: {},
      fields: {},
    };
    const save = vi.spyOn(SharepointChoiceUtils.prototype, "save");

    await sample.saveInlineChanges();

    expect(save).not.toHaveBeenCalled();
    expect(sample.errorMessage).toBe("Correct invalid inline edits before saving.");
  });

  it("uses the SharePoint folder, file, and folder-item helpers from the sample", async () => {
    const sample = createSample();
    const getRoot = vi.spyOn(SharepointChoiceUtils.prototype, "getRoot").mockResolvedValue("/sites/demo/Shared");
    const ensurePath = vi.spyOn(SharepointChoiceUtils.prototype, "ensurePath").mockResolvedValue();
    const getFiles = vi.spyOn(SharepointChoiceUtils.prototype, "getFiles").mockResolvedValue([]);
    const relocateFolder = vi
      .spyOn(SharepointChoiceUtils.prototype, "relocateFolder")
      .mockResolvedValue("/sites/demo/Archive");
    const saveFiles = vi.spyOn(SharepointChoiceUtils.prototype, "saveFiles").mockResolvedValue();
    const saveFolderListItem = vi
      .spyOn(SharepointChoiceUtils.prototype, "saveFolderListItem")
      .mockResolvedValue({ id: 8, folderPath: "/sites/demo/Shared/item" });

    await sample.loadFolderRoot();
    sample.folderStart = 3;
    await sample.ensureFolderPath();
    await sample.loadFolderFiles();
    sample.folderDestination = "/sites/demo/Archive";
    await sample.moveFolder();
    await sample.saveFolderItem();
    await sample.saveFolderFiles(null);

    expect(getRoot).toHaveBeenCalledWith("List");
    expect(ensurePath).toHaveBeenCalledWith("/sites/demo/Shared", 3);
    expect(getFiles).toHaveBeenCalledWith("/sites/demo/Shared", undefined);
    expect(relocateFolder).toHaveBeenCalledWith("/sites/demo/Shared", "/sites/demo/Archive");
    expect(saveFolderListItem).toHaveBeenCalledWith(
      { Title: "Sample folder item" },
      {},
      "List",
      "/sites/demo/Shared",
      undefined,
    );
    expect(saveFiles).toHaveBeenCalledWith("/sites/demo/Shared", undefined, undefined, { results: [] }, {});
  });

  it("renders async folder updates without another user interaction", async () => {
    await TestBed.configureTestingModule({
      imports: [SampleComponent],
      providers: [provideZonelessChangeDetection()],
    }).compileComponents();
    const fixture = TestBed.createComponent(SampleComponent);
    const sample = fixture.componentInstance;
    vi.spyOn(sample, "ngOnInit").mockResolvedValue();
    sample.utilityModalVisible = true;
    vi.spyOn(SharepointChoiceUtils.prototype, "getRoot").mockResolvedValue("/sites/demo/Shared");
    fixture.detectChanges();

    await sample.loadFolderRoot();
    await fixture.whenStable();

    const folderPath = fixture.nativeElement.querySelector('input[name="folderPath"]') as HTMLInputElement;
    expect(folderPath.value).toBe("/sites/demo/Shared");
    fixture.destroy();
  });
});
