import { ChangeDetectorRef, ElementRef, provideZonelessChangeDetection } from "@angular/core";
import { TestBed } from "@angular/core/testing";
import { SharepointChoiceUtils } from "sharepoint-choice";
import type {
  SharepointChoiceField,
  SharepointChoiceList,
  SharepointChoicePermission,
  SharepointChoiceRow,
} from "sharepoint-choice";
import { afterEach, describe, expect, it, vi } from "vitest";
import { SampleComponent } from "./sample";

vi.hoisted(() => {
  globalThis.fetch = async () =>
    new Response(JSON.stringify({ environmentMappings: [] }), { status: 200 });
});

class TestChangeDetectorRef extends ChangeDetectorRef {
  override detach(): void {}
  override detectChanges(): void {}
  override markForCheck(): void {}
  override reattach(): void {}
}

function createSample(): SampleComponent {
  return new SampleComponent(
    new ElementRef({ getAttribute: () => null } as unknown as HTMLElement),
    new TestChangeDetectorRef(),
  );
}

afterEach(() => vi.restoreAllMocks());

describe("SampleComponent", () => {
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
    vi.spyOn(SharepointChoiceUtils.prototype, "listItems").mockResolvedValue([{ Id: 1, Title: "Example" }]);
    const sample = createSample();

    await sample.loadList();

    expect(sample.editableFields.map(({ definition }) => definition.TypeAsString)).toEqual(["Text", ...types]);
    expect(sample.columns.filter((column) => column.spec).map((column) => column.spec?.TypeAsString)).toEqual([
      "Text",
      ...types.filter((type) => type !== "Attachments"),
    ]);
    expect(sample.columns.find((column) => column.field === "Field9")?.filter).toBe("text");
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
  });

  it("saves only dirty, valid inline rows without table-only metadata", async () => {
    const sample = createSample();
    const row: SharepointChoiceRow = { Id: 3, Title: "Before" };
    const listItems = vi.spyOn(SharepointChoiceUtils.prototype, "listItems")
      .mockResolvedValueOnce([row])
      .mockResolvedValueOnce([{ Id: 3, Title: "After" }]);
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

    await sample.saveInlineChanges();

    expect(save).toHaveBeenCalledWith({ Id: 3, Title: "After" }, { Id: 3, Title: "Before" }, "List");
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
    expect(saveFiles).toHaveBeenCalledWith(
      "/sites/demo/Shared",
      undefined,
      undefined,
      { results: [] },
      {},
    );
  });
});
