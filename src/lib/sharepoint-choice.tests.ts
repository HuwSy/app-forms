import {
  ChangeDetectorRef,
  Component,
  ElementRef,
  ErrorHandler,
  provideZonelessChangeDetection,
  type Type,
} from "@angular/core";
import { TestBed } from "@angular/core/testing";
import { By } from "@angular/platform-browser";
import { Workbook } from "devextreme-exceljs-fork";
import JSZip from "@turbowarp/jszip";
import { PermissionKind } from "@pnp/sp/security";
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import {
  SharepointChoiceColumn,
  SharepointChoiceForm,
  SharepointChoiceSearchResult,
  SharepointChoiceRow,
  SharepointChoiceTabs,
  SharepointChoiceList,
  SharepointChoiceAttachment,
  SharepointChoiceChangeEvent,
  SharepointChoiceFieldStateEvent,
  MAX_PASTED_IMAGE_SIZE_BYTES,
  SharepointChoiceRowStateChangeEvent,
} from "./sharepoint-choice.models";
import type { SharepointChoiceComponent as SharepointChoiceComponentType } from "./sharepoint-choice.component";
import type { SharepointChoiceTable as SharepointChoiceTableType } from "./sharepoint-choice.table";
import type {
  SharepointChoiceRequestError,
  SharepointChoiceUtils as SharepointChoiceUtilsType,
} from "./sharepoint-choice.utils";
import { SharepointChoiceRefresh, type SharepointChoiceEvent } from "./sharepoint-choice.refresh";
import { SharepointChoiceRender, type SharepointChoiceRenderContent } from "./sharepoint-choice.render";

const fixtures: Array<{ destroy(): void }> = [];

@Component({
  standalone: true,
  imports: [SharepointChoiceRender],
  template: '<div [spcRenderNode]="content"></div>',
})
class SharepointChoiceRenderTestHost {
  content: SharepointChoiceRenderContent = "<strong>Safe content</strong><script>unsafe()</script>";
}

async function createFixture<T>(component: Type<T>) {
  await TestBed.configureTestingModule({
    imports: [component],
    providers: [provideZonelessChangeDetection()],
  }).compileComponents();
  const fixture = TestBed.createComponent(component);
  fixtures.push(fixture);
  return fixture;
}

const { mockWeb } = vi.hoisted(() => ({ mockWeb: vi.fn() }));

vi.mock("@pnp/sp/webs", async (importOriginal) => {
  const actual = await importOriginal<typeof import("@pnp/sp/webs")>();
  return { ...actual, Web: mockWeb };
});

class TestChangeDetectorRef extends ChangeDetectorRef {
  override detach(): void {}
  override detectChanges(): void {}
  override markForCheck(): void {}
  override reattach(): void {}
}

const tables: SharepointChoiceTableType[] = [];
const components: SharepointChoiceComponentType[] = [];
const storage = new Map<string, string>();
let SharepointChoiceTableCtor: typeof SharepointChoiceTableType;
let SharepointChoiceComponentCtor: typeof SharepointChoiceComponentType;
let SharepointChoiceUtilsCtor: typeof SharepointChoiceUtilsType;
let MapErrors: typeof import("./sharepoint-choice.utils").MapErrors;
let isRecord: typeof import("./sharepoint-choice.utils").isRecord;

type SharepointChoiceTableTestSubject = Omit<SharepointChoiceTableType, never> & {
  fields(tab: string): SharepointChoiceColumn[];
  rows(tab: string): SharepointChoiceRow[];
  currentPageRows(rows: SharepointChoiceRow[]): SharepointChoiceRow[];
  filterChange(
    column: SharepointChoiceColumn,
    operation: string,
    value: Array<string> | Date | string | number | null,
  ): void;
  filterToggle(column: SharepointChoiceColumn, event: Event): void;
  headerClick(column: SharepointChoiceColumn): void;
  toggleColumnPin(
    column: SharepointChoiceColumn,
    event: Event,
    visibleColumns?: SharepointChoiceColumn[],
    parent?: SharepointChoiceColumn,
  ): void;
  isColumnPinned(column: SharepointChoiceColumn, parent?: SharepointChoiceColumn): boolean;
  columnToggle(column: SharepointChoiceColumn, tab: string): void;
  clearTable(event?: Event): void;
  filterDistinct(field?: string, split?: boolean): unknown[];
  trackRow(index: number, row: SharepointChoiceRow): string | number;
  renderNode(
    column: SharepointChoiceColumn,
    value: unknown,
    row: SharepointChoiceRow,
    rowIndex: number,
    columnIndex: number,
  ): string;
  startResize(event: MouseEvent, column: SharepointChoiceColumn): void;
  exportTable(rows: SharepointChoiceRow[]): Promise<void>;
  shareTable(): Promise<void>;
  fieldValue(row: SharepointChoiceRow, field?: string): unknown;
};

type SharepointChoiceComponentTestSubject = Omit<SharepointChoiceComponentType, never> & {
  chRef: ChangeDetectorRef;
  errorHandler: ErrorHandler;
  get(propertyName: string): unknown;
  initializeField(force?: boolean): void;
  onUpTextSearch(searchText: string): Promise<void>;
  onUpUser(pressedKey: string | undefined): void;
  onUpUserSearch(searchText: string): Promise<void>;
  changed(): void;
  appendFile(
    fileName: string | null | undefined,
    data: ArrayBuffer,
    results: SharepointChoiceAttachment[],
    description?: string,
    depth?: number,
  ): Promise<void>;
  emls(data: ArrayBuffer, results: SharepointChoiceAttachment[], sourceFile: string, depth?: number): Promise<void>;
  zips(data: ArrayBuffer, results: SharepointChoiceAttachment[], sourceFile: string, depth?: number): Promise<void>;
  choices(): string[];
  selectedText(selectedResult: SharepointChoiceSearchResult | null): Promise<void>;
  selectedUser(selectedUser: { Id: number; Title: string; LoginName: string } | null): Promise<void>;
  outlook(transfer: DataTransfer): Promise<void>;
};

function createTable(): SharepointChoiceTableTestSubject {
  const table = new SharepointChoiceTableCtor(new TestChangeDetectorRef(), new ErrorHandler());
  tables.push(table);
  return table as unknown as SharepointChoiceTableTestSubject;
}

function tableForTests(table: SharepointChoiceTableType): SharepointChoiceTableTestSubject {
  return table as unknown as SharepointChoiceTableTestSubject;
}

function createComponent(
  refreshBus: SharepointChoiceRefresh = new SharepointChoiceRefresh(),
): SharepointChoiceComponentTestSubject {
  const component = new SharepointChoiceComponentCtor(
    new ElementRef(document.createElement("app-choice")),
    new TestChangeDetectorRef(),
    refreshBus,
    new ErrorHandler(),
  );
  components.push(component);
  return component as unknown as SharepointChoiceComponentTestSubject;
}

function componentForTests(component: SharepointChoiceComponentType): SharepointChoiceComponentTestSubject {
  return component as unknown as SharepointChoiceComponentTestSubject;
}

function createUtils(): SharepointChoiceUtilsType {
  const contextWindow = window as typeof window & {
    _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string };
  };
  const previousContext = contextWindow._spPageContextInfo;
  contextWindow._spPageContextInfo = {
    webAbsoluteUrl: "https://example.test/sites/test",
    userLoginName: "test-user",
  };
  const utils = new SharepointChoiceUtilsCtor();
  if (previousContext) contextWindow._spPageContextInfo = previousContext;
  else delete contextWindow._spPageContextInfo;
  return utils;
}

async function createComponentFixture() {
  await TestBed.configureTestingModule({
    imports: [SharepointChoiceComponentCtor],
  }).compileComponents();
  return TestBed.createComponent(SharepointChoiceComponentCtor);
}

beforeAll(async () => {
  storage.clear();
  vi.stubGlobal(
    "fetch",
    vi.fn(async () => ({
      ok: true,
      json: async () => ({ environmentMappings: [] }),
    })),
  );
  vi.stubGlobal("localStorage", {
    getItem: vi.fn((key: string) => storage.get(key) ?? null),
    setItem: vi.fn((key: string, value: string) => storage.set(key, value)),
  });
  SharepointChoiceTableCtor = (await import("./sharepoint-choice.table")).SharepointChoiceTable;
  SharepointChoiceComponentCtor = (await import("./sharepoint-choice.component")).SharepointChoiceComponent;
  const utils = await import("./sharepoint-choice.utils");
  SharepointChoiceUtilsCtor = utils.SharepointChoiceUtils;
  MapErrors = utils.MapErrors;
  isRecord = utils.isRecord;
}, 60_000);

beforeEach(() => {
  storage.clear();
  mockWeb.mockReset();
  vi.stubGlobal(
    "fetch",
    vi.fn(async () => ({
      ok: true,
      json: async () => ({ environmentMappings: [] }),
    })),
  );
  vi.stubGlobal("localStorage", {
    getItem: vi.fn((key: string) => storage.get(key) ?? null),
    setItem: vi.fn((key: string, value: string) => storage.set(key, value)),
  });
});

afterEach(() => {
  fixtures.splice(0).forEach((fixture) => fixture.destroy());
  components.splice(0).forEach((component) => component.ngOnDestroy());
  tables.splice(0).forEach((table) => table.ngOnDestroy());
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

describe("rich text clipboard images", () => {
  it("embeds pasted raster image files as data URLs", async () => {
    const component = createComponent();
    component.field = "Body";
    component.form = { Body: "" };
    component.spec = { Body: { TypeAsString: "Note", RichText: true } };

    const editor = component.editor;
    expect(editor).toBeDefined();
    if (!editor) throw new Error("Rich text editor was not initialized.");

    const dataUrl = "data:image/png;base64,aGVsbG8=";
    vi.spyOn(FileReader.prototype, "readAsDataURL").mockImplementation(function (this: FileReader) {
      Object.defineProperty(this, "result", { configurable: true, value: dataUrl });
      this.dispatchEvent(new ProgressEvent("load"));
    });

    const item = {
      kind: "file",
      type: "image/png",
      getAsFile: () => new File(["image"], "pasted.png", { type: "image/png" }),
    } as DataTransferItem;
    const preventDefault = vi.fn();
    const event = { clipboardData: { items: [item] }, preventDefault } as unknown as ClipboardEvent;
    const handled = editor.view.someProp("handlePaste", (handlePaste) =>
      handlePaste(editor.view, event, editor.view.state.selection.content(), false),
    );

    expect(handled).toBe(true);
    expect(preventDefault).toHaveBeenCalledOnce();
    await vi.waitFor(() => {
      let pastedImageSource: string | undefined;
      editor.view.state.doc.descendants((node) => {
        if (node.type.name === "image") pastedImageSource = node.attrs["src"];
      });
      expect(pastedImageSource).toBe(dataUrl);
    });
  });

  it("skips pasted images larger than the attachment size limit", () => {
    const component = createComponent();
    component.field = "Body";
    component.form = { Body: "" };
    component.spec = { Body: { TypeAsString: "Note", RichText: true } };

    const editor = component.editor;
    expect(editor).toBeDefined();
    if (!editor) throw new Error("Rich text editor was not initialized.");

    const alert = vi.fn();
    vi.stubGlobal("alert", alert);
    const oversizedFile = { size: MAX_PASTED_IMAGE_SIZE_BYTES + 1 } as File;
    const item = {
      kind: "file",
      type: "image/png",
      getAsFile: () => oversizedFile,
    } as DataTransferItem;
    const preventDefault = vi.fn();
    const event = { clipboardData: { items: [item] }, preventDefault } as unknown as ClipboardEvent;
    const handled = editor.view.someProp("handlePaste", (handlePaste) =>
      handlePaste(editor.view, event, editor.view.state.selection.content(), false),
    );

    expect(handled).toBe(true);
    expect(preventDefault).toHaveBeenCalledOnce();
    expect(alert).toHaveBeenCalledOnce();
    expect(alert).toHaveBeenCalledWith(expect.stringContaining("25 MB"));
    let hasImage = false;
    editor.view.state.doc.descendants((node) => {
      if (node.type.name === "image") hasImage = true;
    });
    expect(hasImage).toBe(false);
  });
});

describe("zoneless OnPush rendering", () => {
  it("refreshes only matching fields when a shared form field changes", () => {
    const form: SharepointChoiceForm = { Booking: "", CommentHistory: "" };
    const spec: SharepointChoiceList = {
      Booking: { TypeAsString: "Text", Required: true },
      CommentHistory: { TypeAsString: "Note", RichText: true },
    };
    const refreshBus = new SharepointChoiceRefresh();
    const createBoundChoice = (field: string, sharedForm: SharepointChoiceForm) => {
      const component = createComponent(refreshBus);
      component.field = field;
      component.spec = spec;
      component.form = sharedForm;
      component.ngOnInit();
      return component;
    };

    const richText = createBoundChoice("CommentHistory", form);
    const unrelatedField = createBoundChoice("Booking", form);
    const duplicateField = createBoundChoice("CommentHistory", form);
    const otherFormField = createBoundChoice("CommentHistory", { CommentHistory: "" });
    const unrelatedRefresh = vi.spyOn(unrelatedField, "initializeField");
    const duplicateRefresh = vi.spyOn(duplicateField, "initializeField");
    const otherFormRefresh = vi.spyOn(otherFormField, "initializeField");

    richText.changed();

    expect(unrelatedRefresh).not.toHaveBeenCalled();
    expect(duplicateRefresh).toHaveBeenCalledWith(true);
    expect(otherFormRefresh).not.toHaveBeenCalled();
  });

  it("refreshes sibling fields after a text-selection callback mutates the shared form", async () => {
    const form: SharepointChoiceForm = { "Policy Search": "", PolicyNumber: "" };
    const spec: SharepointChoiceList = {
      "Policy Search": { TypeAsString: "Text" },
      PolicyNumber: { TypeAsString: "Text", Required: true },
    };
    const refreshBus = new SharepointChoiceRefresh();
    const createBoundChoice = (field: string) => {
      const component = createComponent(refreshBus);
      component.field = field;
      component.spec = spec;
      component.form = form;
      component.ngOnInit();
      return component;
    };

    const policySearch = createBoundChoice("Policy Search");
    const policyNumber = createBoundChoice("PolicyNumber");
    const siblingRefresh = vi.spyOn(policyNumber, "initializeField");
    policySearch.text = {
      search: async () => [],
      select: async (result) => {
        form["PolicyNumber"] = result["PolicyNumber"];
      },
    };

    await policySearch.selectedText({ "Policy Search": "Policy 1234567", PolicyNumber: "1234567" });

    expect(form["PolicyNumber"]).toBe("1234567");
    expect(siblingRefresh).toHaveBeenCalledWith(true);
  });

  it("updates native form validity after selecting a policy that fills required sibling fields", async () => {
    class PolicySelectionHost {
      form: SharepointChoiceForm = {
        "Policy Search": "",
        PolicyNumber: "",
        Sequence: "",
        UnderwritingYear: "",
      };
      spec: SharepointChoiceList = {
        PolicyNumber: { TypeAsString: "Text" },
        Sequence: { TypeAsString: "Text" },
        UnderwritingYear: { TypeAsString: "Text" },
      };
      search = async () => [];
      select = async (result: SharepointChoiceSearchResult) => {
        this.form["PolicyNumber"] = result["PolicyNumber"];
        this.form["Sequence"] = result["Sequence"];
        this.form["UnderwritingYear"] = result["UnderwritingYear"];
      };
    }

    Component({
      standalone: true,
      imports: [SharepointChoiceComponentCtor],
      template: `
        <form #policyForm>
          <app-choice
            [form]="form"
            [spec]="spec"
            [field]="'Policy Search'"
            [override]="{ TypeAsString: 'Text' }"
            [text]="{ search: search, select: select }">
          </app-choice>
          <app-choice
            [form]="form"
            [spec]="spec"
            [field]="'PolicyNumber'"
            [override]="{ Required: true }"
            [text]="{ pattern: '^[0-9]{7}$' }">
          </app-choice>
          <app-choice
            [form]="form"
            [spec]="spec"
            [field]="'Sequence'"
            [override]="{ Required: true }"
            [text]="{ pattern: '^[0-9]+$' }">
          </app-choice>
          <app-choice
            [form]="form"
            [spec]="spec"
            [field]="'UnderwritingYear'"
            [override]="{ Required: true }"
            [text]="{ pattern: '^20[0-9]{2}$' }">
          </app-choice>
          <button [disabled]="!policyForm.checkValidity()">Submit</button>
        </form>
      `,
    })(PolicySelectionHost);

    const fixture = await createFixture(PolicySelectionHost);
    fixture.detectChanges();
    await fixture.whenStable();
    fixture.detectChanges();

    const formElement = fixture.nativeElement.querySelector("form") as HTMLFormElement;
    const button = fixture.nativeElement.querySelector("button") as HTMLButtonElement;
    expect(formElement.checkValidity()).toBe(false);
    expect(button.disabled).toBe(true);

    const search = fixture.debugElement.queryAll(By.directive(SharepointChoiceComponentCtor))[0];
    if (!search) throw new Error("Policy search field was not rendered.");
    await componentForTests(search.componentInstance).selectedText({
      "Policy Search": "1234567",
      PolicyNumber: "1234567",
      Sequence: "4",
      UnderwritingYear: "2026",
    });
    await fixture.whenStable();
    fixture.detectChanges();

    expect(formElement.checkValidity()).toBe(true);
    expect(button.disabled).toBe(false);
    const inputs = fixture.nativeElement.querySelectorAll("app-choice input") as NodeListOf<HTMLInputElement>;
    expect(Array.from(inputs).map((input) => input.value)).toContain("1234567");
  });

  it("updates native form validity while required text fields are entered directly", async () => {
    class ManualPolicyHost {
      form: SharepointChoiceForm = { PolicyNumber: "", Sequence: "", UnderwritingYear: "", Tty: "" };
      spec: SharepointChoiceList = {
        PolicyNumber: { TypeAsString: "Text" },
        Sequence: { TypeAsString: "Text" },
        UnderwritingYear: { TypeAsString: "Text" },
        Tty: { TypeAsString: "Choice", Choices: ["Treaty"] },
      };
    }

    Component({
      standalone: true,
      imports: [SharepointChoiceComponentCtor],
      template: `
        <form #policyForm>
          <app-choice
            [form]="form"
            [spec]="spec"
            [field]="'PolicyNumber'"
            [override]="{ Required: true }"
            [text]="{ pattern: '^[0-9]{7}$' }">
          </app-choice>
          <app-choice
            [form]="form"
            [spec]="spec"
            [field]="'Sequence'"
            [override]="{ Required: true }"
            [text]="{ pattern: '^[0-9]+$' }">
          </app-choice>
          <app-choice
            [form]="form"
            [spec]="spec"
            [field]="'UnderwritingYear'"
            [override]="{ Required: true }"
            [text]="{ pattern: '^20[0-9]{2}$' }">
          </app-choice>
          <app-choice
            [form]="form"
            [spec]="spec"
            [field]="'Tty'"
            [hidden]="form.PolicyNumber && !form.Tty"
            [override]="{ Required: true }">
          </app-choice>
          <button [disabled]="!policyForm.checkValidity()">Submit</button>
        </form>
      `,
    })(ManualPolicyHost);

    const fixture = await createFixture(ManualPolicyHost);
    fixture.detectChanges();
    await fixture.whenStable();
    fixture.detectChanges();

    const button = fixture.nativeElement.querySelector("button") as HTMLButtonElement;
    expect(button.disabled).toBe(true);

    const inputs = fixture.nativeElement.querySelectorAll("app-choice input") as NodeListOf<HTMLInputElement>;
    for (const [index, input] of Array.from(inputs).entries()) {
      input.value = ["1234567", "4", "2026"][index] ?? "";
      input.dispatchEvent(new Event("input", { bubbles: true }));
    }
    await fixture.whenStable();

    const ttyHost = fixture.nativeElement.querySelector('app-choice[field="Tty"]') as HTMLElement;
    const ttySelect = ttyHost.querySelector("select") as HTMLSelectElement;
    expect(ttyHost.hidden).toBe(true);
    expect(ttySelect.required).toBe(false);
    expect((fixture.nativeElement.querySelector("form") as HTMLFormElement).checkValidity()).toBe(true);
    expect(button.disabled).toBe(false);
  });

  it("updates native form validity when a required choice is selected", async () => {
    class SecureDocHost {
      form: SharepointChoiceForm = { SecureDoc: "" };
      spec: SharepointChoiceList = {
        SecureDoc: { TypeAsString: "Choice", Choices: ["No", "Yes"] },
      };
    }

    Component({
      standalone: true,
      imports: [SharepointChoiceComponentCtor],
      template: `
        <form #choiceForm>
          <app-choice
            [form]="form"
            [spec]="spec"
            [field]="'SecureDoc'"
            [override]="{ Required: true }">
          </app-choice>
          <button [disabled]="!choiceForm.checkValidity()">Save</button>
        </form>
      `,
    })(SecureDocHost);

    const fixture = await createFixture(SecureDocHost);
    fixture.detectChanges();
    await fixture.whenStable();
    fixture.detectChanges();

    const button = fixture.nativeElement.querySelector("button") as HTMLButtonElement;
    const select = fixture.nativeElement.querySelector("app-choice select") as HTMLSelectElement;
    expect(button.disabled).toBe(true);

    select.value = "Yes";
    select.dispatchEvent(new Event("change", { bubbles: true }));
    await fixture.whenStable();

    expect(button.disabled).toBe(false);
  });

  it("renders invalid date field values as empty instead of throwing", async () => {
    class InvalidDateHost {
      form: SharepointChoiceForm = {
        InvalidString: "Invalid Date",
        InvalidDate: new Date(Number.NaN),
        ValidDate: "2026-12-17",
      };
      spec: SharepointChoiceList = {
        InvalidString: { TypeAsString: "DateTime", DisplayFormat: 0 },
        InvalidDate: { TypeAsString: "DateTime", DisplayFormat: 0 },
        ValidDate: { TypeAsString: "DateTime", DisplayFormat: 0 },
      };
    }

    Component({
      standalone: true,
      imports: [SharepointChoiceComponentCtor],
      template: `
        <app-choice [form]="form" [spec]="spec" [field]="'InvalidString'"></app-choice>
        <app-choice [form]="form" [spec]="spec" [field]="'InvalidDate'"></app-choice>
        <app-choice [form]="form" [spec]="spec" [field]="'ValidDate'"></app-choice>
      `,
    })(InvalidDateHost);

    const fixture = await createFixture(InvalidDateHost);
    fixture.detectChanges();
    await fixture.whenStable();

    const inputs = fixture.nativeElement.querySelectorAll("input[type='date']") as NodeListOf<HTMLInputElement>;
    expect(Array.from(inputs).map((input) => input.value)).toEqual(["", "", "2026-12-17"]);
  });

  it("refreshes dependent values and choice options after an EndDate change callback", async () => {
    class EndDateHost {
      form: SharepointChoiceForm = { EndDate: "", EventDate: "", Repeat: "None" };
      spec: SharepointChoiceList = {
        EndDate: { TypeAsString: "DateTime", DisplayFormat: 0 },
        EventDate: { TypeAsString: "Text" },
        Repeat: { TypeAsString: "Choice", Choices: ["None", "Monthly"] },
      };

      endDateChanged(): void {
        this.form["EventDate"] = "2026-11-19";
        this.form["Repeat"] = "Weekly";
        const repeatSpec = this.spec["Repeat"];
        if (!repeatSpec) throw new Error("Repeat field metadata is missing.");
        repeatSpec.Choices = ["None", "Weekly"];
      }
    }

    Component({
      standalone: true,
      imports: [SharepointChoiceComponentCtor],
      template: `
        <app-choice [form]="form" [spec]="spec" [field]="'EndDate'" (change)="endDateChanged()"></app-choice>
        <app-choice [form]="form" [spec]="spec" [field]="'EventDate'"></app-choice>
        <app-choice [form]="form" [spec]="spec" [field]="'Repeat'"></app-choice>
      `,
    })(EndDateHost);

    const fixture = await createFixture(EndDateHost);
    fixture.detectChanges();
    await fixture.whenStable();

    const endDate = fixture.debugElement.queryAll(By.directive(SharepointChoiceComponentCtor))[0];
    if (!endDate) throw new Error("EndDate field was not rendered.");
    const endDateControl = fixture.nativeElement.querySelector(
      "app-choice[field='EndDate'] input",
    ) as HTMLInputElement;
    endDateControl.value = "2026-12-17";
    endDateControl.dispatchEvent(new Event("input", { bubbles: true }));
    await fixture.whenStable();
    fixture.detectChanges();

    const eventDateControl = fixture.nativeElement.querySelector(
      "app-choice[field='EventDate'] input",
    ) as HTMLInputElement;
    const repeatControl = fixture.nativeElement.querySelector(
      "app-choice[field='Repeat'] select",
    ) as HTMLSelectElement;
    expect(componentForTests(endDate.componentInstance).form["EventDate"]).toBe("2026-11-19");
    expect(eventDateControl.value).toBe("2026-11-19");
    expect(repeatControl.value).toBe("Weekly");
    expect(Array.from(repeatControl.options).map((option) => option.textContent?.trim())).toContain("Weekly");
  });

  it("appends successive MultiChoice selections and keeps emitted and displayed values in sync", async () => {
    class MultiChoiceHost {
      form: SharepointChoiceForm = { Tags: { results: [] } };
      spec: SharepointChoiceList = {
        Tags: { TypeAsString: "MultiChoice", Choices: ["Alpha", "Beta", "Gamma"] },
      };
      changes: SharepointChoiceChangeEvent[] = [];

      recordChange(event: SharepointChoiceChangeEvent): void {
        this.changes.push(event);
      }
    }

    Component({
      standalone: true,
      imports: [SharepointChoiceComponentCtor],
      template: `
        <app-choice
          [form]="form"
          [spec]="spec"
          [field]="'Tags'"
          (change)="recordChange($event)">
        </app-choice>
      `,
    })(MultiChoiceHost);

    const fixture = await createFixture(MultiChoiceHost);
    fixture.detectChanges();
    await fixture.whenStable();
    fixture.detectChanges();

    const host = fixture.componentInstance;
    const select = fixture.nativeElement.querySelector("app-choice select[multiple]") as HTMLSelectElement;
    const selectOption = async (value: string) => {
      const option = Array.from(select.options).find((candidate) => candidate.textContent?.trim() === value);
      if (!option) throw new Error(`Missing MultiChoice option ${value} in ${select.outerHTML}.`);
      const mouseDown = new MouseEvent("mousedown", { bubbles: true, cancelable: true });
      option.dispatchEvent(mouseDown);
      expect(mouseDown.defaultPrevented).toBe(true);
      option.dispatchEvent(new MouseEvent("click", { bubbles: true }));
      await fixture.whenStable();
      fixture.detectChanges();
    };

    await selectOption("Alpha");
    expect(host.form["Tags"]).toMatchObject({ results: ["Alpha"] });
    expect(Array.from(select.selectedOptions).map((option) => option.textContent?.trim())).toEqual(["Alpha"]);

    await selectOption("Beta");
    expect(host.form["Tags"]).toMatchObject({ results: ["Alpha", "Beta"] });
    expect(
      Array.from(select.options).map((option) => [option.textContent?.trim(), option.selected]),
    ).toEqual([
      ["Alpha", true],
      ["Beta", true],
      ["Gamma", false],
    ]);
    expect(host.changes.map((event) => ({ field: event.field, value: event.value }))).toEqual([
      { field: "Tags", value: ["Alpha"] },
      { field: "Tags", value: ["Alpha", "Beta"] },
    ]);
  });

  it("refreshes sibling fields after a change listener mutates the shared form", () => {
    const form: SharepointChoiceForm = { EndDate: "", Repeat: "None" };
    const spec: SharepointChoiceList = {
      EndDate: { TypeAsString: "Text" },
      Repeat: { TypeAsString: "Choice", Choices: ["None", "Weekly"] },
    };
    const refreshBus = new SharepointChoiceRefresh();
    const createBoundChoice = (field: string) => {
      const component = createComponent(refreshBus);
      component.field = field;
      component.spec = spec;
      component.form = form;
      component.ngOnInit();
      return component;
    };

    const endDate = createBoundChoice("EndDate");
    const repeat = createBoundChoice("Repeat");
    const siblingRefresh = vi.spyOn(repeat, "initializeField");
    endDate.change.subscribe(() => {
      form["Repeat"] = "Weekly";
    });

    endDate.changed();

    expect(form["Repeat"]).toBe("Weekly");
    expect(siblingRefresh).toHaveBeenCalledWith(true);
  });

  it("emits field dirty, touched, and validity state as users edit", async () => {
    const fixture = await createFixture(SharepointChoiceComponentCtor);
    const component = componentForTests(fixture.componentInstance);
    const states: Array<SharepointChoiceFieldStateEvent["state"]> = [];
    component.field = "Contact";
    component.spec = { Contact: { TypeAsString: "Text", Required: true } };
    component.form = { Contact: "Ada" };
    component.stateChange.subscribe((event) => states.push(event.state));
    fixture.detectChanges();
    await fixture.whenStable();

    const input = fixture.nativeElement.querySelector(".Text input") as HTMLInputElement;
    const labelId = input.getAttribute("aria-labelledby");
    expect(fixture.nativeElement.querySelector(".choice")?.getAttribute("role")).toBe("group");
    expect(fixture.nativeElement.querySelector(`#${labelId}`)?.textContent).toContain("Contact");
    expect(fixture.nativeElement.querySelector(".choice")?.getAttribute("lang")).toBe("en-GB");
    input.value = "";
    input.dispatchEvent(new Event("input", { bubbles: true }));

    expect(component.form["Contact"]).toBe("");
    expect(states.at(-1)).toMatchObject({ dirty: true, pristine: false, valid: false, invalid: true });

    input.dispatchEvent(new FocusEvent("focusout", { bubbles: true }));
    expect(states.at(-1)).toMatchObject({ touched: true, untouched: false });
  });

  it("keeps rich-text fields pristine while the editor initializes", async () => {
    const fixture = await createFixture(SharepointChoiceComponentCtor);
    const component = componentForTests(fixture.componentInstance);
    const changes: SharepointChoiceChangeEvent[] = [];
    const states: Array<SharepointChoiceFieldStateEvent["state"]> = [];
    component.field = "Body";
    component.form = { Body: "<p>Existing note</p>" };
    component.spec = { Body: { TypeAsString: "Note", RichText: true } };
    component.change.subscribe((event) => changes.push(event));
    component.stateChange.subscribe((event) => states.push(event.state));
    fixture.detectChanges();
    await fixture.whenStable();
    fixture.detectChanges();
    await fixture.whenStable();

    expect(component.form["Body"]).toBe("<p>Existing note</p>");
    expect(changes).toHaveLength(0);
    expect(states.at(-1)).toMatchObject({ dirty: false, pristine: true });
    fixture.destroy();
  });

  it("announces table results and exposes keyboard sorting state", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    table.allData = { Records: [{ Title: "Alpha" }] };
    table.allCols = [{ field: "Title", headerName: "Title" }];
    table.selectedTab = "Records";
    fixture.detectChanges();

    const tab = fixture.nativeElement.querySelector('.Tabs button[aria-controls="table-results"]') as HTMLButtonElement;
    expect(tab.getAttribute("aria-pressed")).toBe("true");
    expect(fixture.nativeElement.querySelector("table")?.getAttribute("aria-label")).toBe("Records results");
    expect(fixture.nativeElement.querySelector('[role="status"]')?.textContent).toContain("1 result");

    const heading = fixture.nativeElement.querySelector('th[data-column-field="Title"]') as HTMLTableCellElement;
    expect(heading.getAttribute("aria-sort")).toBe("none");
    heading.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    fixture.detectChanges();

    expect(heading.getAttribute("aria-sort")).toBe("ascending");
    expect(fixture.nativeElement.querySelector('[role="status"]')?.textContent).toContain("Title sorted ascending");
  });

  it("stores and emits aggregated edit state for an edited table row", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row: SharepointChoiceRow = { Title: "Existing", Status: "Ready" };
    const rowStateChanges: Array<SharepointChoiceRowStateChangeEvent> = [];
    table.prefix = "row-edit-state";
    table.allData = { Records: [row] };
    table.allCols = [
      { field: "Title", spec: { TypeAsString: "Text", Required: true } },
      { field: "Status", spec: { TypeAsString: "Text", Required: true } },
    ];
    table.selectedTab = "Records";
    table.rowStateChange.subscribe((event) => rowStateChanges.push(event));
    fixture.detectChanges();

    (fixture.nativeElement.querySelector("tbody td[role='cell']") as HTMLTableCellElement).click();
    fixture.detectChanges();
    await fixture.whenStable();
    const input = fixture.nativeElement.querySelector(".Text input") as HTMLInputElement;
    input.value = "";
    expect(input.required).toBe(true);
    expect(input.validity.valid).toBe(false);
    input.dispatchEvent(new Event("input", { bubbles: true }));
    await fixture.whenStable();
    expect(row["Title"]).toBe("");
    fixture.detectChanges();

    expect(row._editState).toMatchObject({
      complete: false,
      dirty: true,
      invalid: true,
      fields: { Title: { dirty: true, invalid: true } },
    });
    const invalidCell = fixture.nativeElement.querySelector(
      'tbody td[role="cell"][data-column-field="Title"]',
    ) as HTMLTableCellElement;
    expect(invalidCell.classList.contains("invalid-field")).toBe(true);
    expect(invalidCell.getAttribute("aria-invalid")).toBe("true");
    expect(invalidCell.title).toContain("Title: a required value is missing");
    input.value = "Corrected";
    input.dispatchEvent(new Event("input", { bubbles: true }));
    await fixture.whenStable();
    fixture.detectChanges();

    expect(row._editState).toMatchObject({
      invalid: false,
      fields: { Title: { valid: true, invalid: false } },
    });
    expect(invalidCell.classList.contains("invalid-field")).toBe(false);
    expect(invalidCell.getAttribute("aria-invalid")).toBeNull();
    expect(Object.keys(row)).not.toContain("_editState");
    expect(rowStateChanges.at(-1)).toMatchObject({
      row,
      tab: "Records",
      field: "Title",
      fieldState: { dirty: true, invalid: false },
      state: { complete: false, dirty: true, invalid: false },
    });

    table.allData = { Records: [row] };
    await fixture.whenStable();
    fixture.detectChanges();

    expect(row._editState?.dirty).toBe(true);
    expect(table.allData["Records"]?.filter((item) => item._editState?.dirty)).toContain(row);
    expect(fixture.nativeElement.querySelector("tbody tr[role='row']")?.classList.contains("dirty")).toBe(true);

    table.refreshKey = 1;
    await fixture.whenStable();
    fixture.detectChanges();
    expect(row._editState?.dirty).toBe(true);
  });

  it("refreshes pristine rows without resetting dirty rows", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const dirtyRow: SharepointChoiceRow = { Title: "Before edit" };
    const pristineRow: SharepointChoiceRow = { Title: "Before refresh" };
    table.allEditing = true;
    table.allData = { Records: [dirtyRow, pristineRow] };
    table.allCols = [{ field: "Title", spec: { TypeAsString: "Text" } }];
    table.selectedTab = "Records";
    fixture.detectChanges();
    await fixture.whenStable();

    const dirtyInput = fixture.nativeElement.querySelector(
      "tbody tr[role='row']:first-child app-choice input",
    ) as HTMLInputElement;
    dirtyInput.value = "Local edit";
    dirtyInput.dispatchEvent(new Event("input", { bubbles: true }));
    await fixture.whenStable();
    expect(dirtyRow["Title"]).toBe("Local edit");

    pristineRow["Title"] = "Server refresh";
    table.refreshKey = 1;
    await fixture.whenStable();
    fixture.detectChanges();

    const inputs = fixture.nativeElement.querySelectorAll("tbody app-choice input") as NodeListOf<HTMLInputElement>;
    expect(inputs[0]?.value).toBe("Local edit");
    expect(inputs[1]?.value).toBe("Server refresh");
    expect(dirtyRow._editState?.dirty).toBe(true);
  });

  it("pastes tab-delimited values across editable table cells and rows", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const firstRow: SharepointChoiceRow = { First: "Old 1", Second: "Old 2" };
    const secondRow: SharepointChoiceRow = { First: "Old 3", Second: "Old 4" };
    table.allEditing = true;
    table.allData = { Records: [firstRow, secondRow] };
    table.allCols = [
      { field: "First", spec: { TypeAsString: "Text" } },
      { field: "Second", spec: { TypeAsString: "Text" } },
    ];
    table.selectedTab = "Records";
    fixture.detectChanges();
    await fixture.whenStable();
    const fieldChecks = fixture.debugElement
      .queryAll(By.directive(SharepointChoiceComponentCtor))
      .map((debugElement) =>
        vi.spyOn(componentForTests(debugElement.componentInstance).chRef, "detectChanges"),
      );

    const cell = fixture.nativeElement.querySelector("tbody tr[role='row'] td[role='cell']") as HTMLTableCellElement;
    const event = new Event("paste", { bubbles: true, cancelable: true });
    Object.defineProperty(event, "clipboardData", {
      value: { getData: (type: string) => (type === "text/plain" ? "New 1\tNew 2\r\nNew 3\tNew 4\r\n" : "") },
    });

    expect(cell.dispatchEvent(event)).toBe(false);
    expect(fieldChecks.every((check) => check.mock.calls.length === 0)).toBe(true);
    await fixture.whenStable();

    expect(firstRow).toMatchObject({ First: "New 1", Second: "New 2" });
    expect(secondRow).toMatchObject({ First: "New 3", Second: "New 4" });
    expect(firstRow._editState).toMatchObject({
      touched: true,
      fields: {
        First: { dirty: true, touched: true, valid: true },
        Second: { dirty: true, touched: true, valid: true },
      },
    });
    expect(secondRow._editState).toMatchObject({
      touched: true,
      fields: {
        First: { dirty: true, touched: true, valid: true },
        Second: { dirty: true, touched: true, valid: true },
      },
    });
    expect(fixture.nativeElement.querySelector("tbody tr[role='row']")?.classList.contains("dirty")).toBe(true);
  });

  it("leaves rich-text paste and other fields' validation untouched", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row: SharepointChoiceRow = { Note: "<p>Before</p>", Title: "" };
    table.allEditing = true;
    table.allData = { Records: [row] };
    table.allCols = [
      { field: "Note", spec: { TypeAsString: "Note", RichText: true } },
      { field: "Title", spec: { TypeAsString: "Text", Required: true } },
    ];
    table.selectedTab = "Records";
    fixture.detectChanges();
    await fixture.whenStable();

    const requiredField = fixture.nativeElement.querySelector(
      "tbody tr[role='row'] td[data-column-field='Title'] app-choice",
    ) as HTMLElement;
    const requiredInput = requiredField.querySelector("input") as HTMLInputElement;
    requiredInput.focus();
    requiredInput.dispatchEvent(new Event("blur"));
    await fixture.whenStable();
    fixture.detectChanges();

    const requiredMarker = requiredField.querySelector(".Required");
    expect(requiredMarker).not.toBeNull();
    expect(requiredInput.classList.contains("ng-invalid")).toBe(true);
    expect(requiredInput.classList.contains("ng-touched")).toBe(true);

    const editor = fixture.nativeElement.querySelector(
      "tbody tr[role='row'] td[data-column-field='Note'] [contenteditable='true']",
    ) as HTMLElement;
    expect(editor).not.toBeNull();
    const event = new Event("paste", { bubbles: true, cancelable: true });
    Object.defineProperty(event, "clipboardData", {
      value: { getData: (type: string) => (type === "text/plain" ? "Pasted\tValue\nMore\tRows" : "") },
    });

    editor.dispatchEvent(event);
    await fixture.whenStable();
    fixture.detectChanges();

    expect(row["Title"]).toBe("");
    expect(requiredField.querySelector(".Required")).not.toBeNull();
    expect(requiredInput.classList.contains("ng-invalid")).toBe(true);
    expect(requiredInput.classList.contains("ng-touched")).toBe(true);
  });

  it("pastes the matching part of multi-choice values and flags unmatched values", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row: SharepointChoiceRow = {
      Tags: { results: ["A"] },
      Title: "Original",
    };
    table.allEditing = true;
    table.allData = { Records: [row] };
    table.allCols = [
      { field: "Tags", spec: { TypeAsString: "MultiChoice", Choices: ["A", "B"] } },
      { field: "Title", spec: { TypeAsString: "Text" } },
    ];
    table.selectedTab = "Records";
    fixture.detectChanges();
    await fixture.whenStable();

    const cell = fixture.nativeElement.querySelector("tbody tr[role='row'] td[role='cell']") as HTMLTableCellElement;
    const event = new Event("paste", { bubbles: true, cancelable: true });
    Object.defineProperty(event, "clipboardData", {
      value: { getData: (type: string) => (type === "text/plain" ? "B; Unknown\tUpdated" : "") },
    });

    cell.dispatchEvent(event);
    await fixture.whenStable();
    fixture.detectChanges();

    expect(row["Title"]).toBe("Updated");
    expect(row["Tags"]).toMatchObject({ results: ["B"] });
    expect(row._editState).toMatchObject({
      dirty: true,
      invalid: true,
      touched: true,
      fields: {
        Tags: { dirty: true, touched: true, invalid: true, errors: { paste: true } },
        Title: { dirty: true, touched: true, valid: true },
      },
    });
    expect(cell.classList.contains("paste-invalid")).toBe(true);
    expect(fixture.nativeElement.querySelector("tbody tr[role='row']")?.classList.contains("invalid")).toBe(true);

    const multiChoiceSearch = cell.querySelector("app-choice input[aria-label='Search Tags']") as HTMLInputElement;
    multiChoiceSearch.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    await fixture.whenStable();
    fixture.detectChanges();

    expect(row._editState).toMatchObject({
      valid: true,
      fields: { Tags: { touched: true, valid: true, invalid: false } },
    });
    expect(cell.classList.contains("paste-invalid")).toBe(false);
  });

  it("pastes unresolved person text into its search field and retries search on click", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row: SharepointChoiceRow = { ContactId: null, Title: "Original" };
    table.allEditing = true;
    table.allData = { Records: [row] };
    table.allCols = [
      { field: "Contact", spec: { TypeAsString: "User" } },
      { field: "Title", spec: { TypeAsString: "Text" } },
    ];
    table.selectedTab = "Records";
    fixture.detectChanges();
    await fixture.whenStable();

    const cell = fixture.nativeElement.querySelector("tbody tr[role='row'] td[role='cell']") as HTMLTableCellElement;
    const event = new Event("paste", { bubbles: true, cancelable: true });
    Object.defineProperty(event, "clipboardData", {
      value: { getData: (type: string) => (type === "text/plain" ? "Ada Lovelace\tUpdated" : "") },
    });

    cell.dispatchEvent(event);
    await fixture.whenStable();
    fixture.detectChanges();

    const personSearch = cell.querySelector<HTMLInputElement>("app-choice input[role='combobox']");
    expect(personSearch?.value).toBe("Ada Lovelace");
    expect(row["Title"]).toBe("Updated");
    expect(row._editState).toMatchObject({
      fields: {
        Contact: { dirty: true, touched: true, invalid: true, errors: { paste: true } },
        Title: { dirty: true, touched: true, valid: true },
      },
    });

    const choiceDebug = fixture.debugElement.query(By.directive(SharepointChoiceComponentCtor));
    const choice = componentForTests(choiceDebug.componentInstance);
    const search = vi.spyOn(choice, "onUpUser").mockImplementation(() => {});
    personSearch?.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    await fixture.whenStable();
    fixture.detectChanges();

    expect(search).toHaveBeenCalledWith(undefined);
    expect(row._editState).toMatchObject({
      fields: { Contact: { touched: true, valid: true, invalid: false } },
    });
    expect(cell.classList.contains("paste-invalid")).toBe(false);
  });

  it("keeps a fill-in choice value while flagging a value outside the available options", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row: SharepointChoiceRow = { Status: "Open", Title: "Original" };
    table.allEditing = true;
    table.allData = { Records: [row] };
    table.allCols = [
      { field: "Status", spec: { TypeAsString: "Choice", Choices: ["Open", "Closed"], FillInChoice: "Other" } },
      { field: "Title", spec: { TypeAsString: "Text" } },
    ];
    table.selectedTab = "Records";
    fixture.detectChanges();
    await fixture.whenStable();

    const cell = fixture.nativeElement.querySelector("tbody tr[role='row'] td[role='cell']") as HTMLTableCellElement;
    const event = new Event("paste", { bubbles: true, cancelable: true });
    Object.defineProperty(event, "clipboardData", {
      value: { getData: (type: string) => (type === "text/plain" ? "Pending\tUpdated" : "") },
    });

    cell.dispatchEvent(event);
    await fixture.whenStable();
    fixture.detectChanges();

    expect(row).toMatchObject({ Status: "Pending", Title: "Updated" });
    expect(row._editState).toMatchObject({
      fields: {
        Status: { dirty: true, touched: true, invalid: true, errors: { paste: true } },
        Title: { dirty: true, touched: true, valid: true },
      },
    });
    expect(cell.classList.contains("paste-invalid")).toBe(true);
  });

  it("marks a currency cell paste-invalid when pasted text cannot be parsed as a number", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row: SharepointChoiceRow = { Amount: 12.5 };
    table.allEditing = true;
    table.allData = { Records: [row] };
    table.allCols = [{ field: "Amount", spec: { TypeAsString: "Currency" } }];
    table.selectedTab = "Records";
    fixture.detectChanges();
    await fixture.whenStable();

    const cell = fixture.nativeElement.querySelector("tbody tr[role='row'] td[role='cell']") as HTMLTableCellElement;
    const event = new Event("paste", { bubbles: true, cancelable: true });
    Object.defineProperty(event, "clipboardData", {
      value: { getData: (type: string) => (type === "text/plain" ? "not a currency amount\t" : "") },
    });

    cell.dispatchEvent(event);
    await fixture.whenStable();
    fixture.detectChanges();

    expect(row["Amount"]).toBeNull();
    expect(row._editState).toMatchObject({
      dirty: true,
      invalid: true,
      fields: { Amount: { dirty: true, touched: true, invalid: true, errors: { paste: true } } },
    });
    expect(cell.classList.contains("paste-invalid")).toBe(true);

    const input = cell.querySelector("app-choice input") as HTMLInputElement;
    input.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    await fixture.whenStable();
    fixture.detectChanges();

    expect(row._editState).toMatchObject({
      valid: true,
      invalid: false,
      fields: { Amount: { touched: true, valid: true, invalid: false } },
    });
    expect(cell.classList.contains("paste-invalid")).toBe(false);

    input.value = "20";
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
    await fixture.whenStable();
    fixture.detectChanges();

    expect(row["Amount"]).toBe(20);
    expect(cell.classList.contains("paste-invalid")).toBe(false);
  });

  it("flags a pasted number outside its configured range even when the field clamps it", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row: SharepointChoiceRow = { Amount: 15 };
    table.allEditing = true;
    table.allData = { Records: [row] };
    table.allCols = [{ field: "Amount", spec: { TypeAsString: "Number", Min: 10, Max: 20 } }];
    table.selectedTab = "Records";
    fixture.detectChanges();
    await fixture.whenStable();

    const cell = fixture.nativeElement.querySelector("tbody tr[role='row'] td[role='cell']") as HTMLTableCellElement;
    const event = new Event("paste", { bubbles: true, cancelable: true });
    Object.defineProperty(event, "clipboardData", {
      value: { getData: (type: string) => (type === "text/plain" ? "5\t" : "") },
    });

    cell.dispatchEvent(event);
    await fixture.whenStable();
    fixture.detectChanges();

    expect(row["Amount"]).toBe(10);
    expect(row._editState).toMatchObject({
      invalid: true,
      fields: { Amount: { dirty: true, touched: true, invalid: true, errors: { paste: true } } },
    });
    expect(cell.classList.contains("paste-invalid")).toBe(true);
  });

  it("renders async choice suggestions after markForCheck without an extra detectChanges call", async () => {
    const fixture = await createFixture(SharepointChoiceComponentCtor);
    const component = componentForTests(fixture.componentInstance);
    const suggestion: SharepointChoiceForm = { Contact: "Ada Lovelace" };
    let resolveSearch!: (matches: SharepointChoiceSearchResult[]) => void;
    const search = vi.fn(
      () =>
        new Promise<SharepointChoiceSearchResult[]>((resolve) => {
          resolveSearch = resolve;
        }),
    );

    component.field = "Contact";
    component.spec = { Contact: { TypeAsString: "Text", Title: "Contact" } };
    component.form = { Contact: "Ada" };
    component.text = { search };
    fixture.detectChanges();

    const pendingSearch = component.onUpTextSearch("Ada");
    resolveSearch([suggestion]);
    await pendingSearch;
    await fixture.whenStable();

    expect(fixture.nativeElement.querySelector(".AutoComplete li")?.textContent?.trim()).toBe("Ada Lovelace");
  });

  it("opens suggestions above when less than one row fits below the input", async () => {
    const fixture = await createFixture(SharepointChoiceComponentCtor);
    const component = componentForTests(fixture.componentInstance);
    const rowHeight = 34;
    const viewport = window.visualViewport;
    const viewportBottom = viewport ? viewport.offsetTop + viewport.height : window.innerHeight;
    const spaceBelow = rowHeight - 1;
    vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (this: HTMLElement) {
      if (this.matches('input[role="combobox"]'))
        return new DOMRect(0, viewportBottom - spaceBelow - 40, 300, 40);
      if (this.matches(".AutoComplete li")) return new DOMRect(0, 0, 350, rowHeight);
      return new DOMRect();
    });

    component.field = "Contact";
    component.spec = { Contact: { TypeAsString: "Text", Title: "Contact" } };
    component.form = { Contact: "Ada" };
    component.results = [{ Contact: "Ada Lovelace" }];
    fixture.detectChanges();

    expect(fixture.nativeElement.querySelector(".AutoComplete")?.classList.contains("above")).toBe(true);
  });

  it("keeps suggestions below when one row fits below the input", async () => {
    const fixture = await createFixture(SharepointChoiceComponentCtor);
    const component = componentForTests(fixture.componentInstance);
    const rowHeight = 34;
    const viewport = window.visualViewport;
    const viewportBottom = viewport ? viewport.offsetTop + viewport.height : window.innerHeight;
    const spaceBelow = rowHeight;
    vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (this: HTMLElement) {
      if (this.matches('input[role="combobox"]'))
        return new DOMRect(0, viewportBottom - spaceBelow - 40, 300, 40);
      if (this.matches(".AutoComplete li")) return new DOMRect(0, 0, 350, rowHeight);
      return new DOMRect();
    });

    component.field = "Contact";
    component.spec = { Contact: { TypeAsString: "Text", Title: "Contact" } };
    component.form = { Contact: "Ada" };
    component.results = [{ Contact: "Ada Lovelace" }];
    fixture.detectChanges();

    expect(fixture.nativeElement.querySelector(".AutoComplete")?.classList.contains("above")).toBe(false);
  });

  it("uses a scrollable modal boundary instead of the browser viewport", async () => {
    const fixture = await createFixture(SharepointChoiceComponentCtor);
    const component = componentForTests(fixture.componentInstance);
    const modal = document.createElement("section");
    modal.style.overflowY = "auto";
    Object.defineProperty(modal, "clientHeight", { value: 200 });
    document.body.append(modal);
    try {
      modal.append(fixture.nativeElement);
      const rowHeight = 34;
      vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (this: HTMLElement) {
        if (this === modal) return new DOMRect(0, 0, 500, 200);
        if (this.matches('input[role="combobox"]')) return new DOMRect(0, 140, 300, 40);
        if (this.matches(".AutoComplete li")) return new DOMRect(0, 0, 350, rowHeight);
        return new DOMRect();
      });

      component.field = "Contact";
      component.spec = { Contact: { TypeAsString: "Text", Title: "Contact" } };
      component.form = { Contact: "Ada" };
      component.results = [{ Contact: "Ada Lovelace" }];
      fixture.detectChanges();

      expect(fixture.nativeElement.querySelector(".AutoComplete")?.classList.contains("above")).toBe(true);
    } finally {
      modal.remove();
    }
  });

  it("clears stale choice suggestions when an async search rejects", async () => {
    const fixture = await createFixture(SharepointChoiceComponentCtor);
    const component = componentForTests(fixture.componentInstance);
    const error = new Error("Search failed");
    component.field = "Contact";
    component.spec = { Contact: { TypeAsString: "Text", Title: "Contact" } };
    component.form = { Contact: "Ada" };
    component.text = { search: vi.fn().mockRejectedValue(error) };
    fixture.detectChanges();
    component.results = [{ Contact: "Stale result" }];
    fixture.detectChanges();
    const handleError = vi.spyOn(component["errorHandler"] as ErrorHandler, "handleError").mockImplementation(() => {});

    await component.onUpTextSearch("Ada");
    await fixture.whenStable();

    expect(fixture.nativeElement.querySelector(".AutoComplete")).toBeNull();
    expect(handleError).toHaveBeenCalledWith(error);
  });

  it("keeps only the latest result when overlapping searches finish out of order", async () => {
    const fixture = await createFixture(SharepointChoiceComponentCtor);
    const component = componentForTests(fixture.componentInstance);
    const pending: Array<(matches: SharepointChoiceSearchResult[]) => void> = [];
    component.field = "Contact";
    component.spec = { Contact: { TypeAsString: "Text", Title: "Contact" } };
    component.form = { Contact: "Ada" };
    component.text = {
      search: vi.fn(
        () =>
          new Promise<SharepointChoiceSearchResult[]>((resolve) => {
            pending.push(resolve);
          }),
      ),
    };
    fixture.detectChanges();

    const firstSearch = component.onUpTextSearch("A");
    const secondSearch = component.onUpTextSearch("Ad");
    pending[1]!([{ Contact: "Latest result" }]);
    await secondSearch;
    pending[0]!([{ Contact: "Outdated result" }]);
    await firstSearch;
    await fixture.whenStable();

    expect(fixture.nativeElement.querySelector(".AutoComplete li")?.textContent?.trim()).toBe("Latest result");
  });

  it("renders input changes made after the initial render without manually checking the view", async () => {
    const fixture = await createFixture(SharepointChoiceComponentCtor);
    const component = componentForTests(fixture.componentInstance);
    component.field = "Title";
    component.spec = { Title: { TypeAsString: "Text", Title: "Title" } };
    component.form = { Title: "Initial" };
    fixture.detectChanges();

    component.form = { Title: "Updated by input setter" };
    await fixture.whenStable();

    expect((fixture.nativeElement.querySelector(".Text input") as HTMLInputElement).value).toBe(
      "Updated by input setter",
    );
  });

  it("updates a table cell after an awaited row callback and ignores malformed rows", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row: SharepointChoiceRow = { Id: 1, Name: "Before" };
    const consoleError = vi.spyOn(console, "error").mockImplementation(() => {});
    let releaseCallback!: () => void;
    const callbackGate = new Promise<void>((resolve) => {
      releaseCallback = resolve;
    });
    const rowClicked = vi.fn(async (clickedRow: SharepointChoiceRow) => {
      await callbackGate;
      clickedRow["Name"] = "After async callback";
      return true;
    });

    table.prefix = "zoneless-async-table";
    table.rowClicked = rowClicked;
    table.allData = { Records: [null, row] } as unknown as SharepointChoiceTabs;
    table.allCols = [{ field: "Name" }];
    table.selectedTab = "Records";
    fixture.detectChanges();

    expect(consoleError).toHaveBeenCalled();
    expect(fixture.nativeElement.querySelector('tbody td[role="cell"]')?.textContent?.trim()).toBe("Before");

    const cell = fixture.nativeElement.querySelector('tbody td[role="cell"]') as HTMLTableCellElement;
    cell.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    expect(rowClicked).toHaveBeenCalledOnce();

    releaseCallback();
    await rowClicked.mock.results[0]!.value;
    await fixture.whenStable();

    expect(fixture.nativeElement.querySelector('tbody td[role="cell"]')?.textContent?.trim()).toBe(
      "After async callback",
    );
  });

  it("renders in-place row mutations when refreshKey changes and invalidates cached cell content", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row = { Id: 2, Name: "Before refresh" };
    table.prefix = "zoneless-refresh-key";
    table.allData = { Records: [row] };
    table.allCols = [{ field: "Name" }];
    table.selectedTab = "Records";
    fixture.detectChanges();
    expect(fixture.nativeElement.querySelector('tbody td[role="cell"]')?.textContent?.trim()).toBe("Before refresh");

    row.Name = "After refresh";
    table.refreshKey = "row-updated";
    await fixture.whenStable();

    expect(fixture.nativeElement.querySelector('tbody td[role="cell"]')?.textContent?.trim()).toBe("After refresh");
  });

  it("reports rejected row callbacks and leaves the view stable", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row = { Id: 3, Name: "Stable row" };
    const error = new Error("Row callback failed");
    table.prefix = "zoneless-rejected-row-callback";
    table.rowClicked = vi.fn().mockRejectedValue(error);
    table.allData = { Records: [row] };
    table.allCols = [{ field: "Name" }];
    table.selectedTab = "Records";
    fixture.detectChanges();
    const handleError = vi.spyOn(table["errorHandler"] as ErrorHandler, "handleError").mockImplementation(() => {});

    (fixture.nativeElement.querySelector('tbody td[role="cell"]') as HTMLTableCellElement).dispatchEvent(
      new MouseEvent("click", { bubbles: true }),
    );
    await fixture.whenStable();

    expect(handleError).toHaveBeenCalledWith(error);
    expect(fixture.nativeElement.querySelector('tbody td[role="cell"]')?.textContent?.trim()).toBe("Stable row");
  });

  it("renders changed columns and loading state from OnPush input setters", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    table.prefix = "zoneless-table-inputs";
    table.allData = { Records: [{ Id: 4, Name: "Visible" }] };
    table.allCols = [{ field: "Name" }];
    table.selectedTab = "Records";
    fixture.detectChanges();

    table.allCols = [{ field: "Name", headerName: "Updated name" }];
    table.loading = true;
    await fixture.whenStable();

    expect(fixture.nativeElement.textContent).toContain("Updated name");
    expect(fixture.nativeElement.querySelector('tbody tr[role="row"]')?.classList.contains("loading")).toBe(true);
  });
});

describe("SharepointChoiceRefresh", () => {
  it("publishes direct events and convenience refresh requests", () => {
    const refresh = new SharepointChoiceRefresh();
    const events: SharepointChoiceEvent[] = [];
    const subscription = refresh.changes$.subscribe((event) => events.push(event));
    const form: SharepointChoiceForm = { Title: "Title" };
    const spec: SharepointChoiceList = { Title: { TypeAsString: "Text" } };

    refresh.emit({ sourceId: 7, form, field: "Title" });
    refresh.refreshForm(form, "Title");
    refresh.refreshSpec(spec, "Title");
    refresh.refresh({ form, spec, field: "Title" });
    subscription.unsubscribe();

    expect(events).toEqual([
      { sourceId: 7, form, field: "Title" },
      { sourceId: 0, form, field: "Title" },
      { sourceId: 0, spec, field: "Title" },
      { sourceId: 0, form, spec, field: "Title" },
    ]);
  });
});

describe("SharepointChoiceRender", () => {
  it("sanitizes string content provided through the directive input", async () => {
    const fixture = await createFixture(SharepointChoiceRenderTestHost);
    fixture.detectChanges();

    const renderedHost = fixture.nativeElement.querySelector("div") as HTMLDivElement;
    expect(renderedHost.querySelector("strong")?.textContent).toBe("Safe content");
    expect(renderedHost.querySelector("script")).toBeNull();
  });
});

describe("SharepointChoiceLogging", () => {
  it("uses the original Error.stack in Grafana logs", async () => {
    vi.useFakeTimers();
    vi.spyOn(console, "error").mockImplementation(() => {});

    const error = new Error("Native stack trace test");
    const { SharepointChoiceLogging } = await import("./sharepoint-choice.logging");
    const logger = new SharepointChoiceLogging();
    logger.handleError(error);

    const state = (
      window as typeof window & {
        GrafanaLogging?: { values: Array<[string, string]>; flushTimer: number | undefined };
      }
    ).GrafanaLogging;
    const entry = state?.values
      .map(([, line]) => JSON.parse(line) as { Message?: string; StackTrace?: string })
      .find((value) => value.Message === error.message);

    expect(entry?.StackTrace).toBe(error.stack);
  });

  it("logs mapped messages and the original cause stack", async () => {
    vi.useFakeTimers();
    vi.spyOn(console, "error").mockImplementation(() => {});

    const cause = new Error("Underlying SharePoint failure");
    cause.stack = "Original SharePoint stack";
    const { attachRequestContext } = await import("./sharepoint-choice.utils");
    const error = attachRequestContext(
      new Error("Error saving item:\n\nReadable validation message\n\nDebug details:\nRaw response", { cause }),
      {
        method: "POST",
        target: "list 'Requests'",
        payload: { Title: "Item" },
      },
    );
    const { SharepointChoiceLogging } = await import("./sharepoint-choice.logging");
    new SharepointChoiceLogging().handleError(error);

    const state = (window as typeof window & { GrafanaLogging?: { values: Array<[string, string]> } })
      .GrafanaLogging;
    const entry = state?.values
      .map(([, line]) => JSON.parse(line) as { Message?: string; StackTrace?: string; Request?: unknown })
      .find((value) => value.Message?.includes("Readable validation message"));

    expect(entry?.Message).toContain("Debug details:");
    expect(entry?.StackTrace).toBe(cause.stack);
    expect(entry?.Request).toEqual({ Method: "POST", Target: "list 'Requests'" });
  });

  it("logs the request target and payload attached to a wrapped error", async () => {
    vi.useFakeTimers();
    vi.spyOn(console, "error").mockImplementation(() => {});

    const { attachRequestContext } = await import("./sharepoint-choice.utils");
    const error = attachRequestContext(new Error("Payload logging test"), {
      method: "POST",
      target: "https://api.example.test/items",
      payload: JSON.stringify({ mapped: true }),
      status: 400,
    });
    const { SharepointChoiceLogging } = await import("./sharepoint-choice.logging");
    new SharepointChoiceLogging().handleError({ error, form: { Title: "Unmapped form" } });

    const state = (window as typeof window & { GrafanaLogging?: { values: Array<[string, string]> } })
      .GrafanaLogging;
    const entry = state?.values
      .map(([, line]) => JSON.parse(line) as { Message?: string; Request?: unknown; Payload?: unknown })
      .find((value) => value.Message === "Payload logging test");

    expect(entry?.Request).toEqual({ Method: "POST", Target: "https://api.example.test/items", Status: 400 });
    expect(entry?.Payload).toEqual({ mapped: true });
    expect(JSON.stringify(entry)).not.toContain("Unmapped form");
  });

  it("logs aggregated request contexts without file data", async () => {
    vi.useFakeTimers();
    vi.spyOn(console, "error").mockImplementation(() => {});

    const { attachRequestContext } = await import("./sharepoint-choice.utils");
    const error = attachRequestContext(new Error("File transfer failed"), {
      method: "multiple file operations",
      target: "/sites/test/Shared",
      payload: null,
      requests: [
        {
          method: "upload file",
          target: "/sites/test/Shared/report.txt",
          payload: { FileName: "report.txt", ListItemAllFields: { Title: "Report" } },
        },
      ],
    });
    const { SharepointChoiceLogging } = await import("./sharepoint-choice.logging");
    new SharepointChoiceLogging().handleError(error);

    const state = (window as typeof window & { GrafanaLogging?: { values: Array<[string, string]> } })
      .GrafanaLogging;
    const entry = state?.values
      .map(([, line]) => JSON.parse(line) as { Message?: string; Requests?: Array<{ Request: unknown; Payload: unknown }> })
      .find((value) => value.Message === "File transfer failed");

    expect(entry?.Requests).toEqual([
      {
        Request: { Method: "upload file", Target: "/sites/test/Shared/report.txt" },
        Payload: { FileName: "report.txt", ListItemAllFields: { Title: "Report" } },
      },
    ]);
  });

  it("logs grouped request failures as structured requests", async () => {
    vi.useFakeTimers();
    vi.spyOn(console, "error").mockImplementation(() => {});

    const { attachRequestContext } = await import("./sharepoint-choice.utils");
    const firstError = attachRequestContext(new Error("First API failure"), {
      method: "POST",
      target: "https://api.example.test/items/1",
      payload: { id: 1 },
      status: 500,
    });
    const failures = [
      {
        method: "POST",
        target: "https://api.example.test/items/1",
        payload: { id: 1 },
        error: firstError,
        message: "First API failure",
      },
      {
        method: "PATCH",
        target: "https://api.example.test/items/2",
        payload: { id: 2 },
        error: new Error("Second API failure"),
        message: "Second API failure",
      },
    ];
    const { SharepointChoiceLogging } = await import("./sharepoint-choice.logging");
    new SharepointChoiceLogging().handleError(failures);

    const state = (window as typeof window & { GrafanaLogging?: { values: Array<[string, string]> } })
      .GrafanaLogging;
    const entry = state?.values
      .map(([, line]) => JSON.parse(line) as { Message?: string; Requests?: Array<{ Request: unknown; Payload: unknown }> })
      .find((value) => value.Message?.includes("Second API failure"));

    expect(entry?.Requests).toEqual([
      {
        Request: { Method: "POST", Target: "https://api.example.test/items/1", Status: 500 },
        Payload: { id: 1 },
      },
      {
        Request: { Method: "PATCH", Target: "https://api.example.test/items/2" },
        Payload: { id: 2 },
      },
    ]);
  });
});

describe("SharepointChoiceTable", () => {
  it("keeps only one filter menu open across top-level, nested, and selection columns", () => {
    const table = createTable();
    const firstColumn: SharepointChoiceColumn = { field: "First", filter: "text" };
    const nestedColumn: SharepointChoiceColumn = { field: "Nested", filter: "text" };
    const selectionColumn: SharepointChoiceColumn = { field: "_selected" };
    table.allCols = [
      { field: "Group", children: [nestedColumn] },
      firstColumn,
    ];

    table.filterToggle(firstColumn, new Event("click"));
    expect(firstColumn._filtervisible).toBe(true);

    table.filterToggle(nestedColumn, new Event("click"));
    expect(firstColumn._filtervisible).toBe(false);
    expect(nestedColumn._filtervisible).toBe(true);

    table.filterToggle(selectionColumn, new Event("click"));
    expect(nestedColumn._filtervisible).toBe(false);
    expect(selectionColumn._filtervisible).toBe(true);

    table.filterToggle(selectionColumn, new Event("click"));
    expect(selectionColumn._filtervisible).toBe(false);
  });

  it("copies and restores a share URL while preserving existing query and hash values", async () => {
    const previousUrl = window.location.href;
    window.history.replaceState(null, "", "/records?existing=value#section");
    const writeText = vi.fn(async (_text: string) => {});
    vi.stubGlobal("navigator", { clipboard: { writeText } });

    try {
      const table = createTable();
      table.prefix = "share-link";
      table.allTabs = ["Records", "Archive"];
      table.allCols = [{ field: "Name", width: 240 }];
      table.allData = {
        Records: [],
        Archive: ["report one", "report two", "report three", "report four", "report five"].map((Name, index) => ({
          Id: index + 1,
          Name,
        })),
      };
      table.search = { Name: "report" };
      table.selectedTab = "Archive";
      table.sort = { Archive: [{ field: "Name", direction: "desc" }] };
      table.filter = { Archive: { Name: { contains: "report" } } };
      table.columnOrder = { Archive: ["Name", "Status"] };
      table.hiddenColumns = { Archive: ["Status"] };
      table.pinnedColumns = { Archive: ["Name"] };
      table.pageSize = 2;
      table.pageNumber = 3;

      await table.shareTable();

      expect(writeText).toHaveBeenCalledOnce();
      const copiedUrl = new URL(writeText.mock.calls[0]![0]);
      expect(copiedUrl.searchParams.get("existing")).toBe("value");
      expect(copiedUrl.hash).toBe("#section");
      const payload: unknown = JSON.parse(copiedUrl.searchParams.get("spc-table")!);
      expect(payload).toMatchObject({
        prefix: "share-link",
        selectedTab: "Archive",
        sort: { Archive: [{ field: "Name", direction: "desc" }] },
        filter: { Archive: { Name: { contains: "report" } } },
        columnOrder: { Archive: ["Name", "Status"] },
        hiddenColumns: { Archive: ["Status"] },
        pinnedColumns: { Archive: ["Name"] },
        pageSize: 2,
        pageNumber: 3,
        search: { Name: "report" },
        columnWidths: [{ field: "Name", width: 240 }],
      });

      storage.set(
        "SharepointTable-share-link",
        JSON.stringify({
          Tab: "Records",
          Sort: {},
          Filter: {},
          Order: { Records: ["Status"] },
          Hide: {},
          Pin: {},
          Size: 100,
        }),
      );
      window.history.replaceState(null, "", copiedUrl.toString());
      const recipientTable = createTable();
      recipientTable.prefix = "share-link";
      recipientTable.allTabs = ["Records", "Archive"];
      recipientTable.allCols = [{ field: "Name", width: 80 }];
      recipientTable.allData = {
        Records: [],
        Archive: ["report one", "report two", "report three"].map((Name, index) => ({ Id: index + 1, Name })),
      };
      recipientTable.search = {};
      recipientTable.ngOnInit();
      recipientTable.ngAfterViewInit();

      expect(recipientTable.selectedTab).toBe("Archive");
      expect(recipientTable.search).toEqual({ Name: "report" });
      expect(recipientTable.sort).toEqual({ Archive: [{ field: "Name", direction: "desc" }] });
      expect(recipientTable.filter).toEqual({ Archive: { Name: { contains: "report" } } });
      expect(recipientTable.columnOrder).toEqual({ Archive: ["Name", "Status"] });
      expect(recipientTable.hiddenColumns).toEqual({ Archive: ["Status"] });
      expect(recipientTable.pinnedColumns).toEqual({ Archive: ["Name"] });
      expect(recipientTable.pageSize).toBe(2);
      expect(recipientTable.pageNumber).toBe(2);
      expect(recipientTable.allCols[0]?.width).toBe(240);
    } finally {
      window.history.replaceState(null, "", previousUrl);
    }
  });

  it("renders URL-restored rows and keeps row callbacks active after search updates", async () => {
    const previousUrl = window.location.href;
    const sharedState = {
      prefix: "share-render",
      selectedTab: "Records",
      sort: {},
      filter: { Records: { Name: { contains: "match" } } },
      columnOrder: {},
      hiddenColumns: {},
      pinnedColumns: {},
      pageSize: 100,
    };
    const url = new URL("/records", window.location.origin);
    url.searchParams.set("spc-table", JSON.stringify(sharedState));
    window.history.replaceState(null, "", url.toString());

    try {
      storage.set("SharepointTable-share-render", JSON.stringify({ Tab: "Records", Sort: {}, Filter: {}, Size: 100 }));
      const fixture = await createFixture(SharepointChoiceTableCtor);
      const table = fixture.componentInstance;
      const rowClicked = vi.fn();
      table.prefix = "share-render";
      table.allTabs = ["Records"];
      table.allData = {
        Records: [{ Name: "match row" }, { Name: "other row" }],
      };
      table.allCols = [{ field: "Name" }];
      table.rowClicked = rowClicked;
      table.search = {};

      fixture.detectChanges();

      expect(fixture.nativeElement.textContent).toContain("match row");
      expect(fixture.nativeElement.textContent).not.toContain("other row");

      table.search = {};
      fixture.detectChanges();
      (fixture.nativeElement.querySelector('tbody td[role="cell"]') as HTMLTableCellElement).click();

      expect(rowClicked).toHaveBeenCalledOnce();
    } finally {
      window.history.replaceState(null, "", previousUrl);
    }
  });

  it("emits the initial selection after restoring the saved tab", () => {
    const table = createTable();
    table.prefix = "initial-selection";
    table.allTabs = ["Records"];
    table.allData = { Records: [{ Id: 1, Name: "Record", _selected: true }] };
    storage.set("SharepointTable-initial-selection", JSON.stringify({ Tab: "Records" }));
    const selected = vi.fn();
    table.selected.subscribe(selected);

    table.ngOnInit();
    table.ngAfterViewInit();

    expect(selected).toHaveBeenCalledWith({ data: table.allData["Records"], tab: "Records" });
  });

  it("emits again when updated tabs make the saved tab valid", () => {
    const table = createTable();
    table.prefix = "delayed-tab-selection";
    table.allTabs = ["Records"];
    table.allData = {
      Records: [{ Id: 1, Name: "Record", _selected: true }],
      Tasks: [{ Id: 2, Name: "Task", _selected: true }],
    };
    storage.set("SharepointTable-delayed-tab-selection", JSON.stringify({ Tab: "Tasks" }));
    const selected = vi.fn();
    table.selected.subscribe(selected);

    table.ngOnInit();
    selected.mockClear();
    table.allTabs = ["Records", "Tasks"];

    expect(selected).toHaveBeenCalledWith({ data: table.allData["Tasks"], tab: "Tasks" });
  });

  it("supports string and styled tab definitions with accent class names", () => {
    const table = new SharepointChoiceTableCtor(new TestChangeDetectorRef(), new ErrorHandler());
    tables.push(table);
    table.allTabs = [
      "Records",
      { tabName: "Tasks", className: "TabAccent1" },
      { tabName: "Dark", className: "Accent1" },
    ];

    expect(table.allTabs).toEqual(["Records", "Tasks", "Dark"]);
    expect(table.tabClasses("Tasks")).toEqual(["TabAccent1"]);
    expect(table.tabClasses("Dark")).toEqual(["Accent1"]);

    table.selectedTab = "Tasks";
    expect(table.tabClasses("Tasks")).toEqual(["Active", "TabAccent1"]);
    expect(table.tabClasses("Records")).toEqual([]);
    table.selectedTab = "Dark";
    expect(table.tabClasses("Dark")).toEqual(["Active", "Accent1"]);
  });

  it("applies column header accent classes and inherits parent accents unless overridden", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    table.allData = { Records: [{ Id: 1, Inherited: "A", Override: "B", Dark: "C" }] };
    table.allCols = [
      {
        headerName: "Group",
        className: "TabAccent1",
        children: [
          { field: "Inherited", headerName: "Inherited" },
          { field: "Override", headerName: "Override", className: "TabAccent3" },
          { field: "Dark", headerName: "Dark", className: "Accent3" },
        ],
      },
    ];
    table.selectedTab = "Records";
    fixture.detectChanges();

    const headers = fixture.nativeElement.querySelectorAll("thead th") as NodeListOf<HTMLTableCellElement>;
    expect(headers[0]?.classList.contains("TabAccent1")).toBe(true);
    expect(headers[1]?.classList.contains("TabAccent1")).toBe(true);
    expect(headers[2]?.classList.contains("TabAccent3")).toBe(true);
    expect(headers[2]?.classList.contains("TabAccent1")).toBe(false);
    expect(headers[3]?.classList.contains("Accent3")).toBe(true);
    expect(headers[3]?.classList.contains("TabAccent1")).toBe(false);
  });

  it("provides columns and current-page rows for the grid to display", () => {
    const table = createTable();
    table.allData = {
      Records: [
        { Id: 1, Name: "Alpha", Score: 2 },
        { Id: 2, Name: "Beta", Score: 1 },
      ],
    };
    table.allCols = [{ field: "Name" }, { field: "Score" }];
    table.selectedTab = "Records";

    expect(table.fields("Records").map((column) => column.field)).toEqual(["Name", "Score"]);
    expect(table.currentPageRows(table.rows("Records")).map((row) => [row["Name"], row["Score"]])).toEqual([
      ["Alpha", 2],
      ["Beta", 1],
    ]);
  });

  it("filters displayed rows through the column filter handler", () => {
    const table = createTable();
    table.allData = {
      Records: [
        { Id: 1, Name: "Alpha", Score: 1 },
        { Id: 2, Name: "Beta", Score: 2 },
        { Id: 3, Name: "beta-block", Score: 4 },
      ],
    };
    table.selectedTab = "Records";

    table.filterChange({ field: "Name", filter: "text" }, "contains", "BETA");

    expect(table.rows("Records").map((row) => row["Name"])).toEqual(["Beta", "beta-block"]);

    table.filterChange({ field: "Score", filter: "number" }, "greater", "1");
    table.filterChange({ field: "Score", filter: "number" }, "less", "3");

    expect(table.currentPageRows(table.rows("Records")).map((row) => row["Name"])).toEqual(["Beta"]);
  });

  it("filters blank values in select and split columns without treating false or zero as blank", () => {
    const table = createTable();
    table.allData = {
      Records: [
        { Id: 1, SelectValue: null, SplitValue: null, WhitespaceOnly: " \t\n" },
        { Id: 2, SelectValue: undefined, SplitValue: undefined },
        { Id: 3, SelectValue: "", SplitValue: "" },
        { Id: 4, SelectValue: "   ", SplitValue: "   " },
        { Id: 5, SelectValue: "\t", SplitValue: "\t" },
        { Id: 6, SelectValue: false, SplitValue: false },
        { Id: 7, SelectValue: 0, SplitValue: 0 },
      ],
    };
    table.selectedTab = "Records";

    expect(table.filterDistinct("WhitespaceOnly")).toEqual(["(blanks)"]);

    table.filterChange({ field: "SelectValue", filter: "select" }, "equals", ["(blanks)"]);
    expect(table.rows("Records").map((row) => row["Id"])).toEqual([1, 2, 3, 4, 5]);

    table.filterChange({ field: "SelectValue", filter: "select" }, "equals", null);
    table.filterChange({ field: "SplitValue", filter: "split" }, "contains", "(blanks)");
    expect(table.rows("Records").map((row) => row["Id"])).toEqual([1, 2, 3, 4, 5]);
  });

  it("shares filter state between columns with the same field despite distinct layout keys", () => {
    const table = createTable();
    const title = { field: "Title", filter: "text" as const };
    const status = { field: "Title", key: "status", filter: "text" as const };
    table.allData = { Records: [{ Title: "Alpha" }, { Title: "Beta" }] };
    table.allCols = [title, status];
    table.selectedTab = "Records";

    table.filterChange(status, "contains", "alp");
    expect(table.rows("Records").map((row) => row["Title"])).toEqual(["Alpha"]);

    table.filterChange(title, "contains", "bet");
    expect(table.rows("Records").map((row) => row["Title"])).toEqual(["Beta"]);
    expect(table.filter["Records"]?.["Title"]?.contains).toBe("bet");
  });

  it("sorts displayed rows in both directions from header clicks without mutating source data", () => {
    const table = createTable();
    table.allData = {
      Records: [
        { Id: 1, Score: 3 },
        { Id: 2, Score: 1 },
        { Id: 3, Score: 2 },
      ],
    };
    table.selectedTab = "Records";
    const scoreColumn = { field: "Score" };
    const originalScores = table.allData["Records"]!.map((row) => row["Score"]);

    table.headerClick(scoreColumn);
    expect(table.rows("Records").map((row) => row["Score"])).toEqual([1, 2, 3]);

    table.headerClick(scoreColumn);
    expect(table.rows("Records").map((row) => row["Score"])).toEqual([3, 2, 1]);

    table.headerClick(scoreColumn);
    expect(table.rows("Records").map((row) => row["Score"])).toEqual(originalScores);
    expect(table.allData["Records"]!.map((row) => row["Score"])).toEqual(originalScores);
  });

  it("shows the requested page and returns to the first page when page size changes", () => {
    const table = createTable();
    table.allData = {
      Records: [{ Value: "one" }, { Value: "two" }, { Value: "three" }, { Value: "four" }, { Value: "five" }],
    };
    table.selectedTab = "Records";
    table.pageSize = 2;

    expect(table.currentPageRows(table.rows("Records")).map((row) => row["Value"])).toEqual(["one", "two"]);

    table.pageNumber = 2;
    expect(table.currentPageRows(table.rows("Records")).map((row) => row["Value"])).toEqual(["three", "four"]);

    table.pageNumber = 3;
    expect(table.currentPageRows(table.rows("Records")).map((row) => row["Value"])).toEqual(["five"]);

    table.pageSize = 3;
    expect(table.pageNumber).toBe(1);
    expect(table.currentPageRows(table.rows("Records")).map((row) => row["Value"])).toEqual(["one", "two", "three"]);
  });

  it("keeps column order and visibility scoped to each tab", () => {
    const table = createTable();
    table.allData = { Records: [], Archive: [] };
    table.allCols = [{ field: "Name" }, { field: "Status" }];
    table.columnOrder = { Records: ["Status", "Name"] };

    expect(table.fields("Records").map((column) => column.field)).toEqual(["Status", "Name"]);
    expect(table.fields("Archive").map((column) => column.field)).toEqual(["Name", "Status"]);

    table.columnToggle({ field: "Status" }, "Records");

    expect(table.fields("Records").map((column) => column.field)).toEqual(["Name"]);
    expect(table.fields("Archive").map((column) => column.field)).toEqual(["Name", "Status"]);
  });

  it("pins and restores columns independently for each tab", () => {
    const table = createTable();
    table.prefix = "pinned-columns";
    table.allTabs = ["Records", "Archive"];
    table.selectedTab = "Records";
    const column = { field: "Status", pinnable: true };
    const event = new Event("click");

    table.toggleColumnPin(column, event);
    expect(table.isColumnPinned(column)).toBe(true);
    expect(table.pinnedColumns).toEqual({ Records: ["Status"] });

    table.selectedTab = "Archive";
    expect(table.isColumnPinned(column)).toBe(false);
    table.toggleColumnPin(column, event);
    expect(table.pinnedColumns).toEqual({ Records: ["Status"], Archive: ["Status"] });

    const restoredTable = createTable();
    restoredTable.prefix = "pinned-columns";
    restoredTable.ngOnInit();
    expect(restoredTable.pinnedColumns).toEqual({ Records: ["Status"], Archive: ["Status"] });
  });

  it("clears pinned columns and their sides from table settings reset", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    table.prefix = "reset-pinned-columns";
    table.allTabs = ["Records"];
    table.selectedTab = "Records";
    table.allData = { Records: [] };
    table.allCols = [{ field: "Name" }];
    table.sort = { Records: [{ field: "Name", direction: "asc" }] };
    table.filter = { Records: { Name: { contains: "example" } } };
    table.columnOrder = { Records: ["Name"] };
    table.hiddenColumns = { Records: ["Name"] };
    table.pinnedColumns = { Records: ["Name"] };
    table.pinnedSides = { Records: { Name: "right" } };
    fixture.detectChanges();

    (fixture.nativeElement.querySelector('[aria-label="Open table settings"]') as HTMLButtonElement).click();
    fixture.detectChanges();
    (fixture.nativeElement.querySelector(".Reset") as HTMLInputElement).click();
    fixture.detectChanges();

    expect(table.sort).toEqual({});
    expect(table.filter).toEqual({});
    expect(table.columnOrder).toEqual({});
    expect(table.hiddenColumns).toEqual({});
    expect(table.pinnedColumns).toEqual({});
    expect(table.pinnedSides).toEqual({});
    fixture.destroy();
  });

  it("pins groups and leaves independently, rejects blocked columns, and anchors by original position", () => {
    const table = createTable();
    table.allTabs = ["Records"];
    table.selectedTab = "Records";
    const left = { field: "Left", pinnable: true };
    const right = { field: "Right", pinnable: true };
    const group = { headerName: "Details", pinnable: true, children: [left, right] };
    const blocked = { field: "Title", key: "status", pinnable: false };
    const tail = { field: "Tail", pinnable: true };
    table.allCols = [group, { field: "Middle" }, tail, blocked];

    table.toggleColumnPin(group, new Event("click"), table.allCols);
    expect(table.isColumnPinned(group)).toBe(true);
    expect(table.isColumnPinned(left, group)).toBe(true);
    expect(table.isColumnPinned(right, group)).toBe(true);

    table.toggleColumnPin(left, new Event("click"), table.allCols, group);
    expect(table.isColumnPinned(left, group)).toBe(false);
    expect(table.isColumnPinned(right, group)).toBe(true);
    expect(table.pinnedColumns["Records"]).toContain("Right");

    table.toggleColumnPin(blocked, new Event("click"), table.allCols);
    expect(table.isColumnPinned(blocked)).toBe(false);
    expect(table.pinnedColumns["Records"]).not.toContain("status");

    table.toggleColumnPin(tail, new Event("click"), table.allCols);
    expect(table.pinnedSides["Records"]?.["Tail"]).toBe("right");
  });

  it("shows a direct pin control only for explicitly pinnable groups and non-filtered columns", () => {
    const table = createTable();
    expect(table.showPinToggle({ headerName: "Group", pinnable: true, children: [{ field: "Child", pinnable: true }] })).toBe(true);
    expect(table.showPinToggle({ field: "NoFilter" })).toBe(false);
    expect(table.showPinToggle({ field: "Enabled", pinnable: true })).toBe(true);
    expect(table.showPinToggle({ field: "Filterable", filter: "text" })).toBe(false);
    expect(table.showPinToggle({ field: "Blocked", pinnable: false })).toBe(false);
  });

  it("hides filter menus for columns with filtering disabled", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    table.allData = {
      Records: [{ Disabled: "standalone", GroupedDisabled: "grouped", Enabled: "filterable" }],
    };
    table.allCols = [
      { field: "Disabled", filter: "none", pinnable: true },
      {
        headerName: "Group",
        pinnable: true,
        children: [{ field: "GroupedDisabled", filter: "none", pinnable: true }],
      },
      { field: "Enabled", filter: "text" },
    ];
    table.selectedTab = "Records";
    fixture.detectChanges();

    const disabledHeaders = fixture.nativeElement.querySelectorAll(
      'thead th[data-column-field="Disabled"], thead th[data-column-field="GroupedDisabled"]',
    ) as NodeListOf<HTMLTableCellElement>;
    const enabledHeader = fixture.nativeElement.querySelector(
      'thead th[data-column-field="Enabled"]',
    ) as HTMLTableCellElement;

    expect(disabledHeaders).toHaveLength(2);
    disabledHeaders.forEach((header) => {
      expect(header.querySelector(".FilterToggle")).toBeNull();
      expect(header.querySelector(".PinHeaderToggle")).not.toBeNull();
    });
    expect(enabledHeader.querySelector(".FilterToggle")).not.toBeNull();
    fixture.destroy();
  });

  it("enters edit mode when a cell with a custom renderer is clicked", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const row: SharepointChoiceRow = { Tags: { results: ["Alpha"] } };
    table.allData = { Records: [row] };
    table.allCols = [
      {
        field: "Tags",
        spec: { TypeAsString: "MultiChoice", Choices: ["Alpha", "Beta"] },
        cellRenderer: () => "Alpha",
      },
    ];
    table.selectedTab = "Records";
    fixture.detectChanges();

    const cell = fixture.nativeElement.querySelector('tbody td[data-column-field="Tags"]') as HTMLTableCellElement;
    expect(cell.textContent).toContain("Alpha");
    cell.click();
    fixture.detectChanges();

    expect(row._editing).toBe("Tags");
    expect(cell.querySelector("app-choice")).not.toBeNull();

    cell.dispatchEvent(new FocusEvent("focusout", { bubbles: true, relatedTarget: document.createElement("button") }));
    fixture.detectChanges();
    expect(row._editing).toBeUndefined();
    expect(cell.querySelector("app-choice")).toBeNull();

    cell.click();
    table.allEditing = true;
    fixture.detectChanges();
    table.allEditing = false;
    fixture.detectChanges();
    expect(row._editing).toBeUndefined();
    expect(cell.querySelector("app-choice")).toBeNull();
    fixture.destroy();
  });

  it("uses a column key instead of its field for layout identity", () => {
    const table = createTable();
    table.allTabs = ["Records"];
    table.selectedTab = "Records";
    const original = { field: "Title", headerName: "Original" };
    const keyed = { field: "Title", key: "Status", headerName: "Status", pinnable: true };
    table.allCols = [original, keyed];
    table.columnOrder = { Records: ["Status", "Title"] };

    expect(table.fields("Records")).toEqual([keyed, original]);

    table.columnToggle(keyed, "Records");
    expect(table.hiddenColumns["Records"]).toEqual(["Status"]);
    expect(table.fields("Records")).toEqual([original]);

    table.toggleColumnPin(keyed, new Event("click"), table.allCols);
    expect(table.pinnedColumns["Records"]).toEqual(["Status"]);
  });

  it("highlights active filter and pin controls on unaccented headers", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    table.allData = { Records: [{ Flag: false, Title: "Pinned" }] };
    table.allCols = [
      { field: "Flag", filter: "select" },
      { field: "Title", filter: "text", pinnable: true },
    ];
    table.selectedTab = "Records";
    table.filter = { Records: { Flag: { equals: false } } };
    table.pinnedColumns = { Records: ["Title"] };
    fixture.detectChanges();

    const filterButton = fixture.nativeElement.querySelector(
      'thead th[data-column-field="Flag"] .FilterToggle',
    ) as HTMLButtonElement;
    const pinButton = fixture.nativeElement.querySelector(
      'thead th[data-column-field="Title"] .FilterToggle',
    ) as HTMLButtonElement;

    expect(filterButton.classList.contains("inuse")).toBe(true);
    expect(pinButton.classList.contains("pinned-control")).toBe(true);
    fixture.destroy();
  });

  it("highlights a pinned group heading without highlighting inherited child pin states", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    const group = {
      headerName: "Dates",
      pinnable: true,
      children: [
        { field: "Created", filter: "date" as const, pinnable: true },
        { field: "Modified", filter: "date" as const, pinnable: true },
      ],
    };
    table.allData = { Records: [{ Created: "2025-01-01", Modified: "2025-01-02" }] };
    table.allCols = [group];
    table.selectedTab = "Records";
    table.toggleColumnPin(group, new Event("click"), table.allCols);
    fixture.detectChanges();

    const groupHeader = fixture.nativeElement.querySelector(
      'thead th[data-column-key="group:Dates"]',
    ) as HTMLTableCellElement;
    const childHeaders = fixture.nativeElement.querySelectorAll(
      'thead th[data-column-field="Created"], thead th[data-column-field="Modified"]',
    ) as NodeListOf<HTMLTableCellElement>;

    expect(groupHeader.querySelector(".PinHeaderToggle")?.getAttribute("aria-pressed")).toBe("true");
    expect(childHeaders).toHaveLength(2);
    childHeaders.forEach((header) => {
      expect(header.classList.contains("pinned")).toBe(true);
      expect(header.querySelector(".FilterToggle")?.classList.contains("pinned-control")).toBe(false);
    });
    fixture.destroy();
  });

  it("raises an open filter above pinned header cells", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    table.allData = { Records: [{ First: "A", Second: "B", Third: "C" }] };
    table.allCols = [
      { field: "First", filter: "text", pinnable: true },
      { field: "Second", filter: "text", pinnable: true },
      { field: "Third", filter: "text" },
    ];
    table.selectedTab = "Records";
    table.pinnedColumns = { Records: ["First", "Second"] };
    table.pinnedSides = { Records: { First: "left", Second: "left" } };
    fixture.detectChanges();

    const secondHeader = fixture.nativeElement.querySelector(
      'thead th[data-column-field="Second"]',
    ) as HTMLTableCellElement;
    const thirdHeader = fixture.nativeElement.querySelector(
      'thead th[data-column-field="Third"]',
    ) as HTMLTableCellElement;
    expect(secondHeader.style.zIndex).toBe("13");

    (thirdHeader.querySelector(".FilterToggle") as HTMLButtonElement).click();
    fixture.detectChanges();

    expect(thirdHeader.style.zIndex).toBe("20");
    expect(thirdHeader.querySelector(".options")).not.toBeNull();
    fixture.destroy();
  });

  it("resets the scroll wrapper to its top-left when table inputs update", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    table.allData = { Records: [] };
    table.allCols = [{ field: "Value" }];
    fixture.detectChanges();

    const wrapper = fixture.nativeElement.querySelector(".table-wrapper") as HTMLElement;
    wrapper.scrollLeft = 120;
    wrapper.scrollTop = 80;
    table.allCols = [{ field: "Updated" }];

    expect(wrapper.scrollLeft).toBe(0);
    expect(wrapper.scrollTop).toBe(0);
    fixture.destroy();
  });

  it("keeps pinned columns docked to their assigned horizontal edges", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    table.allData = { Records: [{ Start: "A", Middle: "B", End: "C" }] };
    table.allCols = [
      { field: "Start", width: 50, pinnable: true },
      { field: "Middle", width: 100 },
      { field: "End", width: 70, pinnable: true },
    ];
    table.selectedTab = "Records";
    table.pinnedColumns = { Records: ["Start", "End"] };
    table.pinnedSides = { Records: { Start: "left", End: "right" } };
    fixture.detectChanges();

    const leftHeader = fixture.nativeElement.querySelector(
      'thead th[data-column-field="Start"]',
    ) as HTMLTableCellElement;
    const rightHeader = fixture.nativeElement.querySelector(
      'thead th[data-column-field="End"]',
    ) as HTMLTableCellElement;
    const leftCell = fixture.nativeElement.querySelector(
      'tbody td[data-column-field="Start"]',
    ) as HTMLTableCellElement;
    const rightCell = fixture.nativeElement.querySelector(
      'tbody td[data-column-field="End"]',
    ) as HTMLTableCellElement;

    expect(leftHeader.style.left).toBe("0px");
    expect(leftHeader.style.right).toBe("70px");
    expect(rightHeader.style.right).toBe("0px");
    expect(rightHeader.style.left).toBe("50px");
    expect(leftCell.classList.contains("pinned")).toBe(true);
    expect(rightCell.classList.contains("pinned")).toBe(true);

    const wrapper = fixture.nativeElement.querySelector(".table-wrapper") as HTMLElement;
    wrapper.scrollLeft = 120;
    expect(leftHeader.style.left).toBe("0px");
    expect(leftHeader.style.right).toBe("70px");
    expect(rightHeader.style.right).toBe("0px");
    expect(rightHeader.style.left).toBe("50px");
    fixture.destroy();
  });

  it("keeps pinned leaf headers above row-spanning sibling headers", async () => {
    const fixture = await createFixture(SharepointChoiceTableCtor);
    const table = fixture.componentInstance;
    table.allData = { Records: [{ Id: 1, Title: "Alpha", BooleanField: true }] };
    table.allCols = [
      {
        headerName: "Item",
        pinnable: true,
        children: [
          { field: "Id", headerName: "ID", pinnable: true },
          { field: "Title", headerName: "Title" },
        ],
      },
      { field: "BooleanField", headerName: "Boolean" },
    ];
    table.selectedTab = "Records";
    table.pinnedColumns = { Records: ["Id"] };
    fixture.detectChanges();

    const pinnedHeader = fixture.nativeElement.querySelector(
      'thead th[data-column-field="Id"]',
    ) as HTMLTableCellElement;
    const spanningHeader = fixture.nativeElement.querySelector(
      'thead th[data-column-field="BooleanField"]',
    ) as HTMLTableCellElement;
    expect(pinnedHeader.classList.contains("pinned")).toBe(true);
    expect(spanningHeader.classList.contains("rowspan-header")).toBe(true);
    expect(spanningHeader.rowSpan).toBe(2);
    expect(pinnedHeader.style.zIndex).toBe("13");
    expect(spanningHeader.style.zIndex).toBe("1");
    fixture.destroy();
  });

  it("clears sorting and filters while retaining search and column layout", () => {
    const table = createTable();
    table.search = { Name: "match" };
    table.allData = {
      Records: [
        { Name: "match row", Status: "open" },
        { Name: "other row", Status: "closed" },
      ],
    };
    table.allCols = [{ field: "Name" }, { field: "Status" }];
    table.selectedTab = "Records";
    table.sort = { Records: [{ field: "Name", direction: "desc" }] };
    table.filter = { Records: { Status: { equals: "open" } } };
    table.columnOrder = { Records: ["Status", "Name"] };
    table.hiddenColumns = { Records: ["Status"] };
    const cleared = vi.fn();
    table.cleared.subscribe(cleared);

    table.clearTable();

    expect(table.sort).toEqual({});
    expect(table.filter).toEqual({});
    expect(table.rows("Records").map((row) => row["Name"])).toEqual(["match row"]);
    expect(table.search).toEqual({ Name: "match" });
    expect(table.columnOrder).toEqual({ Records: ["Status", "Name"] });
    expect(table.hiddenColumns).toEqual({ Records: ["Status"] });
    expect(table.fields("Records").map((column) => column.field)).toEqual(["Name"]);
    expect(cleared).toHaveBeenCalledOnce();
  });

  it("excludes null, undefined, and empty values from upper-bound filters", () => {
    const table = createTable();
    table.allData = {
      Records: [{ Value: null }, { Value: undefined }, { Value: "" }, { Value: 2 }, { Value: 3 }],
    };
    table.filter = { Records: { Value: { less: 3 } } };

    expect(table.rows("Records").map((row) => row["Value"])).toEqual([2, 3]);
  });

  it("reuses cached empty row results", () => {
    const table = createTable();
    table.allData = { Records: [{ Value: "one" }, { Value: "two" }] };
    table.filter = { Records: { Value: { equals: "missing" } } };
    const fieldValue = vi.spyOn(table, "fieldValue");

    expect(table.rows("Records")).toEqual([]);
    expect(table.rows("Records")).toEqual([]);

    expect(fieldValue).toHaveBeenCalledTimes(2);
  });

  it("caches distinct filter values until the tab data changes", () => {
    const table = createTable();
    table.allData = { Records: [{ Value: "two" }, { Value: "one" }] };
    table.selectedTab = "Records";
    const fieldValue = vi.spyOn(table, "fieldValue");

    expect(table.filterDistinct("Value")).toEqual(["one", "two"]);
    expect(table.filterDistinct("Value")).toEqual(["one", "two"]);
    expect(fieldValue).toHaveBeenCalledTimes(2);

    table.allData = { Records: [{ Value: "three" }] };
    expect(table.filterDistinct("Value")).toEqual(["three"]);
    expect(fieldValue).toHaveBeenCalledTimes(3);
  });

  it("uses row tracking keys rather than page positions", () => {
    const table = createTable();
    table.allData = { Records: [{ Id: 1 }, { Id: 2 }] };
    const [first, second] = table.allData["Records"]!;

    expect(table.trackRow(1, first!)).toBe("id-1");
    expect(table.trackRow(0, second!)).toBe("id-2");
  });

  it("does not reuse rendered content across tabs with matching row IDs", () => {
    const table = createTable();
    const firstRow: SharepointChoiceRow = { Id: 1, Value: "first" };
    const secondRow: SharepointChoiceRow = { Id: 1, Value: "second" };
    const data: SharepointChoiceTabs = { First: [firstRow], Second: [secondRow] };
    const column = { field: "Value", cellRenderer: (value: unknown) => String(value) };
    table.allData = data;
    table.allCols = [column];

    table.selectedTab = "First";
    table.rows("First");
    expect(table.renderNode(column, firstRow["Value"], firstRow, 0, 0)).toBe("first");

    table.selectedTab = "Second";
    table.rows("Second");
    expect(table.renderNode(column, secondRow["Value"], secondRow, 0, 0)).toBe("second");

    table.selectedTab = "First";
    table.rows("First");
    expect(table.renderNode(column, firstRow["Value"], firstRow, 0, 0)).toBe("first");
  });

  it("invalidates rendered content when column renderers change", () => {
    const table = createTable();
    const row: SharepointChoiceRow = { Id: 1, Value: "value" };
    const oldColumn = { field: "Value", cellRenderer: () => "old" };
    table.allData = { Records: [row] };
    table.allCols = [oldColumn];
    table.selectedTab = "Records";
    table.rows("Records");
    expect(table.renderNode(oldColumn, row["Value"], row, 0, 0)).toBe("old");

    const newColumn = { field: "Value", cellRenderer: () => "new" };
    table.allCols = [newColumn];
    expect(table.renderNode(newColumn, row["Value"], row, 0, 0)).toBe("new");
  });

  it("normalizes invalid page sizes and accepts numeric string values", () => {
    const table = createTable();
    vi.spyOn(console, "error").mockImplementation(() => {});

    table.pageSize = -10;
    expect(table.pageSize).toBe(100);

    table.pageSize = 12.8;
    expect(table.pageSize).toBe(12);

    Reflect.set(table, "pageSize", "25");
    expect(table.pageSize).toBe(25);
  });

  it("skips malformed rows and columns while reporting their input paths", () => {
    const table = createTable();
    const consoleError = vi.spyOn(console, "error").mockImplementation(() => {});

    table.allData = {
      Records: [{ Value: "valid" }, null],
      Invalid: 42,
    } as unknown as SharepointChoiceTabs;
    table.allCols = [{ field: 12 }, { field: "Value" }] as unknown as SharepointChoiceColumn[];

    expect(table.allData["Records"]).toHaveLength(1);
    expect(table.allData["Invalid"]).toBeUndefined();
    expect(table.allCols).toEqual([{ field: "Value" }]);
    expect(consoleError).toHaveBeenCalledTimes(3);
  });

  it("normalizes malformed persisted preferences before table rendering", () => {
    const table = createTable();
    const consoleError = vi.spyOn(console, "error").mockImplementation(() => {});
    table.prefix = "malformed-preferences";
    storage.set(
      "SharepointTable-malformed-preferences",
      JSON.stringify({
        Sort: { Records: [{ field: 12, direction: "ascending" }] },
        Filter: { Records: { Value: { contains: 7 } } },
        Order: { Records: 7 },
        Hide: { Records: 7 },
        Tab: "Records",
        Size: 25,
      }),
    );

    table.ngOnInit();
    table.allCols = [{ field: "Value" }];

    expect(() => table.fields("Records")).not.toThrow();
    expect(() => table.rows("Records")).not.toThrow();
    expect(consoleError).toHaveBeenCalled();
  });

  it("keeps table actions working when local storage is unavailable", () => {
    const table = createTable();
    vi.spyOn(console, "error").mockImplementation(() => {});
    vi.stubGlobal("localStorage", {
      getItem: vi.fn(() => {
        throw new Error("storage blocked");
      }),
      setItem: vi.fn(() => {
        throw new Error("storage blocked");
      }),
    });

    expect(() => (table.selectedTab = "Records")).not.toThrow();
    expect(() => (table.pageSize = 25)).not.toThrow();
  });

  it("removes active resize listeners when the table is destroyed", () => {
    const table = createTable();
    const target = document.createElement("span");
    const parent = document.createElement("th");
    parent.append(target);
    vi.spyOn(parent, "offsetWidth", "get").mockReturnValue(120);
    const removeDocumentListener = vi.spyOn(document, "removeEventListener");
    const removeWindowListener = vi.spyOn(window, "removeEventListener");
    const event = {
      preventDefault: vi.fn(),
      stopPropagation: vi.fn(),
      pageX: 100,
      target,
    } as unknown as MouseEvent;

    table.startResize(event, { field: "Name" });
    table.ngOnDestroy();

    expect(removeDocumentListener).toHaveBeenCalledWith("mousemove", expect.any(Function));
    expect(removeDocumentListener).toHaveBeenCalledWith("mouseup", expect.any(Function));
    expect(removeWindowListener).toHaveBeenCalledWith("blur", expect.any(Function));
  });

  it("puts the configured export title above headers and delays object URL cleanup", async () => {
    const table = createTable();
    const anchor = document.createElement("a");
    const anchorClick = vi.spyOn(anchor, "click");
    const nativeCreateElement = document.createElement.bind(document);
    vi.spyOn(document, "createElement").mockImplementation((tagName: string) =>
      tagName === "a" ? anchor : nativeCreateElement(tagName),
    );
    let exportBlob: Blob | undefined;
    vi.spyOn(URL, "createObjectURL").mockImplementation((blob: Blob | MediaSource) => {
      if (!(blob instanceof Blob)) throw new Error("Export did not create a blob");
      exportBlob = blob;
      return "blob:test";
    });
    const revokeObjectURL = vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
    table.allData = { Records: [{ Name: "Row" }] };
    table.allCols = [{ field: "Name" }];
    table.selectedTab = "Records";
    table.export = { title: "Report title" };

    await table.exportTable([{ Name: "Row" }]);

    expect(revokeObjectURL).not.toHaveBeenCalled();
    expect(anchorClick).toHaveBeenCalledOnce();
    if (!exportBlob) throw new Error("Export did not create a workbook blob");

    const exportedWorkbook = new Workbook();
    await exportedWorkbook.xlsx.load(await exportBlob.arrayBuffer());
    const worksheet = exportedWorkbook.worksheets[0]!;
    expect(worksheet.getCell(1, 1).value).toBe("Report title");
    expect(worksheet.getCell(2, 1).value).toBe("Name");
    expect(worksheet.getCell(3, 1).value).toBe("Row");

    await new Promise((resolve) => setTimeout(resolve, 1100));
    expect(revokeObjectURL).toHaveBeenCalledWith("blob:test");
  });

  it("reports rejected export callbacks to the error handler", async () => {
    const error = new Error("Export source failed");
    const errorHandler = new ErrorHandler();
    const handleError = vi.spyOn(errorHandler, "handleError").mockImplementation(() => {});
    const tableInstance = new SharepointChoiceTableCtor(new TestChangeDetectorRef(), errorHandler);
    tables.push(tableInstance);
    const table = tableForTests(tableInstance);
    table.allData = { Records: [{ Value: "Row" }] };
    table.allCols = [{ field: "Value" }];
    table.selectedTab = "Records";
    table.export = {
      sourceRows: async () => {
        throw error;
      },
    };

    await expect(table.exportTable(table.rows("Records"))).resolves.toBeUndefined();
    expect(handleError).toHaveBeenCalledWith(error);
  });
});

describe("SharepointChoiceComponent", () => {
  it("allows metadata lookups before a field is assigned", () => {
    const component = createComponent();

    expect(component.get("TypeAsString")).toBeUndefined();
    expect(component.get("Title")).toBe("");
  });

  it("extracts EML attachments without filenames under generated names", async () => {
    const component = createComponent();
    vi.spyOn(component, "changed").mockImplementation(() => {});
    const results: Parameters<typeof component.appendFile>[2] = [];
    const eml = [
      "From: sender@example.com",
      "To: recipient@example.com",
      "Subject: Missing attachment name",
      "MIME-Version: 1.0",
      'Content-Type: multipart/mixed; boundary="test-boundary"',
      "",
      "--test-boundary",
      "Content-Type: application/octet-stream",
      "Content-Disposition: attachment",
      "Content-Transfer-Encoding: base64",
      "",
      "SGVsbG8=",
      "--test-boundary--",
      "",
    ].join("\r\n");

    await component.emls(new TextEncoder().encode(eml).buffer as ArrayBuffer, results, "message.eml");

    expect(results).toHaveLength(1);
    expect(results[0]?.FileName).toMatch(/^Attachment-[0-9a-f-]{36}\.bin$/i);
    expect(results[0]?.Length).toBe(5);
  });

  it("extracts ZIP entries without usable names under generated names", async () => {
    const component = createComponent();
    vi.spyOn(component, "changed").mockImplementation(() => {});
    const results: Parameters<typeof component.appendFile>[2] = [];
    const zip = new JSZip();
    zip.file("   ", "payload");
    const data = (await zip.generateAsync({ type: "arraybuffer" })) as ArrayBuffer;

    await component.zips(data, results, "archive.zip");

    expect(results).toHaveLength(1);
    expect(results[0]?.FileName).toMatch(/^Attachment-[0-9a-f-]{36}\.bin$/i);
  });

  it("assigns a generated filename when an extracted attachment has no name", async () => {
    const component = createComponent();
    vi.spyOn(component, "changed").mockImplementation(() => {});
    const results: Parameters<typeof component.appendFile>[2] = [];

    await component.appendFile(undefined, new Uint8Array([1]).buffer, results);

    expect(results).toHaveLength(1);
    expect(results[0]?.FileName).toMatch(/^Attachment-[0-9a-f-]{36}\.bin$/i);
  });

  it("reports the configured file size limit when rejecting an oversized attachment", async () => {
    const component = createComponent();
    const constructor = SharepointChoiceComponentCtor;
    const originalLimit = Object.getOwnPropertyDescriptor(constructor, "maxFileSizeBytes");
    Object.defineProperty(constructor, "maxFileSizeBytes", { value: 1.5 * 1024 * 1024 });

    try {
      await expect(component.appendFile("large.bin", new ArrayBuffer(2 * 1024 * 1024), [])).rejects.toThrow(
        "large.bin exceeds the 1.5 MB file size limit",
      );
    } finally {
      if (originalLimit) Object.defineProperty(constructor, "maxFileSizeBytes", originalLimit);
    }
  });

  it("applies the custom filter with form context and searches choices case-insensitively", () => {
    const component = createComponent();
    component.field = "Status";
    component.form = { Status: "Alpha", Enabled: true };
    component.spec = {
      Status: { TypeAsString: "Choice", Choices: ["Alpha", "Beta", "Gamma"] },
    };
    component.select = {
      filter: (choice: string, _index: number, _choices: string[], context: { form: SharepointChoiceForm }) =>
        context.form["Enabled"] === true && choice !== "Beta",
    };
    component.otherText = "a";

    expect(component.choices()).toEqual(["Alpha", "Gamma"]);
  });

  it("normalizes multi-choice values and limits disabled fields to selected choices", () => {
    const component = createComponent();
    component.field = "Tags";
    component.form = { Tags: ["Blue"] };
    component.spec = {
      Tags: { TypeAsString: "MultiChoice", Choices: ["Blue", "Green", "Red"] },
    };
    component.disabled = true;

    expect(component.form["Tags"]).toEqual({
      __metadata: { type: "Collection(Edm.String)" },
      results: ["Blue"],
    });
    expect(component.choices()).toEqual(["Blue"]);
  });

  it("refreshes nested document-type controls after a bulk attachment type update", async () => {
    const fixture = await createFixture(SharepointChoiceComponentCtor);
    const component = componentForTests(fixture.componentInstance);
    const selectedAttachment: SharepointChoiceAttachment = {
      FileName: "selected.pdf",
      Checked: true,
      ListItemAllFields: { DocumentType: "Existing" },
    };
    const untouchedAttachment: SharepointChoiceAttachment = {
      FileName: "untouched.pdf",
      ListItemAllFields: { DocumentType: "Existing" },
    };

    component.field = "Submission";
    component.spec = { Submission: { TypeAsString: "Attachments" } };
    component.form = {
      Submission: { results: [selectedAttachment, untouchedAttachment] },
    };
    component.override = { TypeAsString: "Attachments" };
    component.file = {
      check: true,
      doctype: "DocumentType",
      doctypes: ["Existing", "New"],
      spec: {},
    };
    fixture.detectChanges();
    await fixture.whenStable();
    fixture.detectChanges();

    const bulkTypeSelect = fixture.nativeElement.querySelector(
      'select[aria-label="Update file type for selected Submission files"]',
    ) as HTMLSelectElement;
    expect(bulkTypeSelect).not.toBeNull();
    bulkTypeSelect.value = "New";
    bulkTypeSelect.dispatchEvent(new Event("change", { bubbles: true }));
    await fixture.whenStable();
    fixture.detectChanges();

    const rowTypeSelects = fixture.nativeElement.querySelectorAll(
      ".files tr app-choice select",
    ) as NodeListOf<HTMLSelectElement>;
    expect(selectedAttachment.ListItemAllFields?.["DocumentType"]).toBe("New");
    expect(untouchedAttachment.ListItemAllFields?.["DocumentType"]).toBe("Existing");
    expect(Array.from(rowTypeSelects).map((select) => select.value)).toEqual(["New", "Existing"]);
  });

  it("renders a field when its form data is loaded after the initial render", async () => {
    const fixture = await createComponentFixture();
    try {
      const component = componentForTests(fixture.componentInstance);
      component.field = "Title";
      component.spec = { Title: { TypeAsString: "Text", Title: "Title" } };
      component.form = { Title: "" };
      fixture.detectChanges();

      const input = fixture.nativeElement.querySelector(".Text input") as HTMLInputElement | null;
      expect(input?.value).toBe("");

      component.form = { Title: "Loaded from SharePoint" };
      await fixture.whenStable();
      fixture.detectChanges();

      expect(input?.value).toBe("Loaded from SharePoint");
    } finally {
      fixture.destroy();
    }
  });

  it("debounces text search as the user types, renders matches, and applies a selection", async () => {
    const fixture = await createComponentFixture();
    try {
      const component = componentForTests(fixture.componentInstance);
      const form: SharepointChoiceForm = { Contact: "" };
      const match: SharepointChoiceForm = { Contact: "Ada Lovelace" };
      const parent = { source: "directory" };
      const search = vi.fn(async () => [match]);
      const select = vi.fn();

      component.field = "Contact";
      component.spec = { Contact: { TypeAsString: "Text", Title: "Contact" } };
      component.form = form;
      component.text = { search, select, parent };
      fixture.detectChanges();
      vi.useFakeTimers();

      const input = fixture.nativeElement.querySelector(".Text input") as HTMLInputElement;
      input.value = "Ada";
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.dispatchEvent(new KeyboardEvent("keyup", { key: "a", bubbles: true }));
      fixture.detectChanges();

      expect(search).not.toHaveBeenCalled();
      await vi.advanceTimersByTimeAsync(250);
      fixture.detectChanges();

      expect(search).toHaveBeenCalledOnce();
      expect(search).toHaveBeenCalledWith("Ada", parent);
      const suggestion = fixture.nativeElement.querySelector(".AutoComplete li") as HTMLLIElement | null;
      expect(suggestion?.textContent?.trim()).toBe("Ada Lovelace");

      await component.selectedText(match);

      expect(form["Contact"]).toBe("Ada Lovelace");
      expect(select).toHaveBeenCalledWith(match, parent);
    } finally {
      fixture.destroy();
    }
  });

  it("starts user searches only after three characters and renders returned suggestions", async () => {
    const fixture = await createComponentFixture();
    try {
      const component = fixture.componentInstance;
      const user = { Id: 7, Title: "Ada Lovelace", LoginName: "ada@example.test" };
      component.field = "Owner";
      component.spec = { Owner: { TypeAsString: "User", Title: "Owner" } };
      component.form = { OwnerId: null };
      fixture.detectChanges();
      const search = vi.spyOn(component, "onUpUserSearch").mockImplementation(async () => {
        component.users = [user];
        component["chRef"].markForCheck();
      });
      const input = fixture.nativeElement.querySelector(".User > input:not([style])") as HTMLInputElement;
      vi.useFakeTimers();

      input.value = "ad";
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.dispatchEvent(new KeyboardEvent("keyup", { key: "d", bubbles: true }));
      fixture.detectChanges();
      await vi.advanceTimersByTimeAsync(300);
      expect(search).not.toHaveBeenCalled();

      input.value = "ada";
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.dispatchEvent(new KeyboardEvent("keyup", { key: "a", bubbles: true }));
      fixture.detectChanges();
      await vi.advanceTimersByTimeAsync(249);
      expect(search).not.toHaveBeenCalled();
      await vi.advanceTimersByTimeAsync(1);
      fixture.detectChanges();

      expect(search).toHaveBeenCalledOnce();
      expect(search).toHaveBeenCalledWith("ada");
      expect(component.users).toEqual([user]);
      const suggestion = fixture.nativeElement.querySelector(".AutoComplete li") as HTMLLIElement | null;
      expect(suggestion?.textContent?.trim()).toBe("Ada Lovelace");
    } finally {
      fixture.destroy();
    }
  });

  it("stores ensured single and multi-user selections without adding duplicates", async () => {
    const component = createComponent();
    const changes: SharepointChoiceChangeEvent[] = [];
    component.change.subscribe((event) => changes.push(event));
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string };
    };
    const previousContext = contextWindow._spPageContextInfo;
    contextWindow._spPageContextInfo = {
      webAbsoluteUrl: "https://example.test/sites/test",
      userLoginName: "test-user",
    };
    component.field = "Owner";
    component.form = { OwnerId: null, ReviewersId: [] };
    component.spec = {
      Owner: { TypeAsString: "User", Scope: "/sites/people" },
      Reviewers: { TypeAsString: "UserMulti", Scope: "/sites/people" },
    };
    const ensureUser = vi.fn(async (loginName: string) => ({
      Id: loginName === "ada@example.test" ? 7 : loginName === "grace@example.test" ? 8 : 9,
    }));
    mockWeb.mockReturnValue({ ensureUser });

    try {
      await component.selectedUser({
        Id: 0,
        Title: "Ada Lovelace",
        LoginName: "ada@example.test",
      });

      expect(component.form["OwnerId"]).toBe(7);
      expect(changes[0]).toMatchObject({ field: "OwnerId", value: 7 });

      component.field = "Reviewers";
      await component.selectedUser({
        Id: 0,
        Title: "Grace Hopper",
        LoginName: "grace@example.test",
      });
      await component.selectedUser({
        Id: 0,
        Title: "Grace Hopper",
        LoginName: "grace@example.test",
      });
      await component.selectedUser({
        Id: 0,
        Title: "Alan Turing",
        LoginName: "alan@example.test",
      });

      expect(component.form["ReviewersId"]).toMatchObject({ results: [8, 9] });
      expect(changes[1]).toMatchObject({ field: "ReviewersId", value: [8] });
      expect(changes[3]).toMatchObject({ field: "ReviewersId", value: [8, 9] });
      expect(ensureUser).toHaveBeenCalledTimes(3);
      expect(mockWeb).toHaveBeenCalledWith([expect.anything(), "/sites/people"]);
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
    }
  });

  it("emits selected lookup IDs and refreshes sibling fields after a change listener", async () => {
    const refreshBus = new SharepointChoiceRefresh();
    const form: SharepointChoiceForm = { BrokerId: null, BrokerDescription: "" };
    const spec: SharepointChoiceList = {
      Broker: { TypeAsString: "Lookup", LookupList: "brokers", LookupField: "Title" },
      BrokerDescription: { TypeAsString: "Text" },
    };
    const lookup = createComponent(refreshBus);
    lookup.field = "Broker";
    lookup.form = form;
    lookup.spec = spec;
    lookup.ngOnInit();

    const description = createComponent(refreshBus);
    description.field = "BrokerDescription";
    description.form = form;
    description.spec = spec;
    description.ngOnInit();
    const siblingRefresh = vi.spyOn(description, "initializeField");
    const changes: SharepointChoiceChangeEvent[] = [];
    lookup.change.subscribe((event) => {
      changes.push(event);
      form["BrokerDescription"] = "Selected broker";
    });

    await lookup.selectedText({ Id: 42, Title: "Example Broker" });

    expect(form["BrokerId"]).toBe(42);
    expect(changes[0]).toMatchObject({ field: "BrokerId", value: 42 });
    expect(siblingRefresh).toHaveBeenCalledWith(true);
  });

  it("appends multi-lookup IDs without changing earlier emitted values", async () => {
    const component = createComponent();
    component.field = "RelatedBrokers";
    component.form = { RelatedBrokersId: { results: [] } };
    component.spec = {
      RelatedBrokers: {
        TypeAsString: "LookupMulti",
        LookupList: "brokers",
        LookupField: "Title",
      },
    };
    const changes: SharepointChoiceChangeEvent[] = [];
    component.change.subscribe((event) => changes.push(event));

    await component.selectedText({ Id: 42, Title: "Example Broker" });
    await component.selectedText({ Id: 43, Title: "Another Broker" });

    expect(component.form["RelatedBrokersId"]).toMatchObject({ results: [42, 43] });
    expect(changes.map((event) => ({ field: event.field, value: event.value }))).toEqual([
      { field: "RelatedBrokersId", value: [42] },
      { field: "RelatedBrokersId", value: [42, 43] },
    ]);
  });

  it("maps Outlook errors before aggregating them for display", async () => {
    const component = createComponent();
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string };
    };
    const previousContext = contextWindow._spPageContextInfo;
    contextWindow._spPageContextInfo = {
      webAbsoluteUrl: "https://example.test/sites/test/",
      userLoginName: "test-user",
    };
    const error = {
      title: "One or more validation errors occurred.",
      response: {
        data: {
          errors: {
            Code: ["A broker with this code already exists. Choose a different code."],
          },
        },
      },
    };
    vi.spyOn(SharepointChoiceUtilsCtor.prototype, "callApi").mockRejectedValue(error);
    const showAlert = vi.fn();
    vi.stubGlobal("alert", showAlert);
    const transfer = {
      getData: (type: string) =>
        type === "multimaillistmessagerows"
          ? JSON.stringify({
              mailboxInfos: [{ mailboxSmtpAddress: "test@example.com" }],
              subjects: ["Test message"],
              latestItemIds: ["message-id"],
            })
          : "",
    } as DataTransfer;
    const message =
      "Email append error: Test message.eml with error A broker with this code already exists. Choose a different code.";

    try {
      // Aggregated retrieval failures are thrown as Error objects with the combined message.
      await expect(component.outlook(transfer)).rejects.toThrow(message);
      expect(showAlert).toHaveBeenCalledOnce();
      expect(showAlert.mock.calls[0]?.[0]).toContain(`Error retrieving item(s):\n\n${message}`);
      expect(showAlert.mock.calls[0]?.[0]).toContain("Debug details:");
    } finally {
      contextWindow._spPageContextInfo = previousContext;
    }
  });
});

describe("SharepointChoiceUtils", () => {
  it("keeps context-free helpers usable without probing SharePoint", async () => {
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string };
    };
    const previousContext = contextWindow._spPageContextInfo;
    delete contextWindow._spPageContextInfo;
    const testDocument = Object.create(document) as Document;
    Object.defineProperty(testDocument, "location", {
      configurable: true,
      value: {
        href: "http://localhost/?name=Local+Demo",
        origin: "http://localhost",
        search: "?name=Local+Demo",
      },
    });
    vi.stubGlobal("document", testDocument);

    try {
      const utils = new SharepointChoiceUtilsCtor();

      await expect(utils.connectionReady).resolves.toBe(false);
      expect(mockWeb).not.toHaveBeenCalled();
      expect(utils.param("name")).toBe("Local Demo");
      expect(isRecord({ value: 1 })).toBe(true);
      expect(MapErrors(new Error("Local utility error"))).toContain("Local utility error");
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
    }
  });

  it("treats a failed SharePoint web probe as disconnected", async () => {
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string };
    };
    const previousContext = contextWindow._spPageContextInfo;
    delete contextWindow._spPageContextInfo;
    mockWeb.mockImplementation(() => {
      throw new Error("SharePoint unavailable");
    });
    vi.spyOn(console, "error").mockImplementation(() => {});

    try {
      const utils = new SharepointChoiceUtilsCtor("https://example.test/sites/demo");

      await expect(utils.connectionReady).resolves.toBe(false);
      expect(contextWindow._spPageContextInfo).toBe(previousContext);
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
    }
  });

  it("applies list query options while collecting every page", async () => {
    const utils = createUtils();
    const firstPage = [{ Id: 1 }];
    const secondPage = [{ Id: 2 }];
    const query = {
      filter: vi.fn().mockReturnThis(),
      expand: vi.fn().mockReturnThis(),
      select: vi.fn().mockReturnThis(),
      orderBy: vi.fn().mockReturnThis(),
      top: vi.fn().mockReturnThis(),
      async *[Symbol.asyncIterator]() {
        yield firstPage;
        yield secondPage;
      },
    };
    const getByTitle = vi.fn(() => ({ items: query }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    const results = await utils.listItems<{ Id: number }>("Claims", {
      filter: ["Status eq 'Open'", "Archived eq false"],
      expand: ["Accountant"],
      select: ["Id", "Title", "Accountant/Title"],
      orderBy: { field: "Id", ascending: false },
      pageSize: 2500,
    });

    expect(results).toEqual([...firstPage, ...secondPage]);
    expect(getByTitle).toHaveBeenCalledWith("Claims");
    expect(query.filter).toHaveBeenCalledWith("Status eq 'Open' and Archived eq false");
    expect(query.expand).toHaveBeenCalledWith("Accountant");
    expect(query.select).toHaveBeenCalledWith("Id", "Title", "Accountant/Title");
    expect(query.orderBy).toHaveBeenCalledWith("Id", false);
    expect(query.top).toHaveBeenCalledWith(2500);
  });

  it("attaches list query details when listItems fails", async () => {
    const utils = createUtils();
    const failure = new Error("Synthetic list query failure");
    const query = {
      filter: vi.fn().mockReturnThis(),
      top: vi.fn().mockReturnThis(),
      async *[Symbol.asyncIterator]() {
        throw failure;
      },
    };
    const getByTitle = vi.fn(() => ({ items: query }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    const error = (await utils
      .listItems("Claims", { filter: "Status eq 'Open'", pageSize: 250 })
      .catch((e: unknown) => e)) as SharepointChoiceRequestError;

    expect(error).toBe(failure);
    expect(error.requestContext).toEqual({
      method: "GET",
      target: "list 'Claims' items",
      payload: { filter: "Status eq 'Open'", expand: [], pageSize: 250 },
    });
  });

  it("extracts a readable message from escaped JSON embedded in an error", () => {
    const message = MapErrors(
      String.raw`Exception getting API data with status 400 response Exception and body {\"title\":\"Can not create a new broker under company 8 with code 1635 because it already exists as broker 1635. (Parameter \\u0027Code\\u0027)\"}`,
    );

    expect(message).toContain(
      "Can not create a new broker under company 8 with code 1635 because it already exists as broker 1635. (Parameter 'Code')",
    );
    expect(message).toContain("Debug details:");
    expect(message).toContain("Exception getting API data");
  });

  it("prefers a specific nested validation error over a generic response title", () => {
    const message = MapErrors({
      title: "One or more validation errors occurred.",
      response: {
        data: {
          errors: {
            Code: ["A broker with this code already exists. Choose a different code."],
          },
        },
      },
    });

    expect(message).toContain("A broker with this code already exists. Choose a different code.");
    expect(message).toContain("Debug details:");
  });

  it("maps SharePoint file locks to actionable guidance and retains debug details", () => {
    const details =
      'Error saving file Synthetic test document.docx in folder /sites/test/Submission with error Error: Error making HttpClient request in queryable [423] ::> {"odata.error":{"code":"-2147018894, Microsoft.SharePoint.SPException","message":{"value":"The file is locked for shared use by user@example.com."}}}';

    const message = MapErrors(details);

    expect(message).toContain('File "Synthetic test document.docx" is already open for shared use');
    expect(message).toContain("Please close any open tabs or clients using this file");
    expect(message).toContain("Debug details:");
    expect(message).toContain("-2147018894, Microsoft.SharePoint.SPException");
  });

  it("maps common MSAL interaction errors while retaining the original error", () => {
    const error = Object.assign(new Error("Popup interaction_in_progress"), {
      errorCode: "interaction_in_progress",
    });
    error.stack = "Error: Popup interaction_in_progress\n    at acquireTokenPopup (auth.ts:42)";

    const message = MapErrors(error, "Error logging in:");

    expect(message).toContain("A sign-in is already in progress");
    expect(message).toContain("Error details:\nPopup interaction_in_progress");
    expect(message).toContain("Debug details:");
    expect(message).toContain("Popup interaction_in_progress");
    expect(message).not.toContain("at acquireTokenPopup");
  });

  it("does not rewrite unrecognized error messages", () => {
    expect(MapErrors("A custom failure")).toBe("A custom failure");
  });

  it("normalizes SharePoint list item values for the form", async () => {
    const context = "https://example.test/sites/test/";
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string };
    };
    const previousContext = contextWindow._spPageContextInfo;
    const watermarkWasPresent = document.getElementById("sp-environment-watermark") !== null;
    contextWindow._spPageContextInfo = { webAbsoluteUrl: context, userLoginName: "test-user" };

    try {
      const utils = new SharepointChoiceUtilsCtor();
      const item = {
        Title: "",
        Tags: ["blue", "skip\nmultiline", null, "green"],
        Owner: { LookupValue: "Ada" },
        Metadata: '{"created":"2024-01-02"}',
        ArrayMetadata: '[{"created":"2024-01-02"}]',
        VersionId: 7,
        "odata.type": "SP.Data.RequestsListItem",
      };
      const loadItem = vi.fn(async () => item);
      const getById = vi.fn(() => loadItem);
      const getByTitle = vi.fn(() => ({ items: { getById } }));
      utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

      const form = await utils.data(42, "Requests");

      expect(utils.context).toBe("https://example.test/sites/test");
      expect(getByTitle).toHaveBeenCalledWith("Requests");
      expect(getById).toHaveBeenCalledWith(42);
      expect(form["Title"]).toBeNull();
      expect(form["Tags"]).toEqual({
        results: ["blue", "green"],
        __metadata: { type: "Collection(Edm.String)" },
      });
      expect(form["Owner"]).toBe("Ada");
      expect(form["Metadata"]).toEqual(expect.objectContaining({ created: expect.any(Date) }));
      expect(form["ArrayMetadata"]).toEqual([expect.objectContaining({ created: expect.any(Date) })]);
      expect(form["VersionId"]).toBeUndefined();
      expect(form["odata.type"]).toBeUndefined();
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
      if (!watermarkWasPresent) document.getElementById("sp-environment-watermark")?.remove();
    }
  });

  it("serializes changed JSON array note fields on save", async () => {
    const utils = createUtils();
    const update = vi.fn(async (_fields: SharepointChoiceForm) => undefined);
    const getById = vi.fn(() => ({ update }));
    const getByTitle = vi.fn(() => ({ items: { getById } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    const changedArray = [{ entry: "updated" }];
    await utils.save({ Id: 42, NoteHistory: changedArray }, { NoteHistory: [{ entry: "original" }] }, "Requests");

    expect(update).toHaveBeenCalledOnce();
    expect(update.mock.calls[0]![0]["NoteHistory"]).toBe(JSON.stringify(changedArray));
  });

  it("omits empty MultiChoice values when the original is blank and sends an empty array when clearing selections", async () => {
    const utils = createUtils();
    const update = vi.fn(async (_fields: SharepointChoiceForm) => undefined);
    const getById = vi.fn(() => ({ update }));
    const getByTitle = vi.fn(() => ({ items: { getById } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    await utils.save({ Id: 42, Tags: { results: [] } }, { Tags: null }, "Requests");
    await utils.save({ Id: 43, Tags: { results: [] } }, { Tags: [] }, "Requests");
    await utils.save(
      { Id: 45, Tags: { results: null, __metadata: { type: "Collection(Edm.String)" } } },
      { Tags: { results: [], __metadata: { type: "Collection(Edm.String)" } } },
      "Requests",
    );
    await utils.save(
      { Id: 46, Tags: null },
      { Tags: { results: [], __metadata: { type: "Collection(Edm.String)" } } },
      "Requests",
    );
    expect(update).not.toHaveBeenCalled();

    await utils.save({ Id: 44, Tags: { results: [] } }, { Tags: ["blue"] }, "Requests");

    expect(update).toHaveBeenCalledOnce();
    expect(update.mock.calls[0]![0]["Tags"]).toEqual([]);
  });

  it("rejects a non-object SharePoint list item response", async () => {
    const utils = createUtils();
    const showAlert = vi.fn();
    vi.stubGlobal("alert", showAlert);
    const loadItem = vi.fn(async () => null);
    const getById = vi.fn(() => loadItem);
    const getByTitle = vi.fn(() => ({ items: { getById } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    const error = (await utils.data(42, "Requests").catch((e: unknown) => e)) as SharepointChoiceRequestError;
    expect(error.message).toContain("invalid item");
    expect(error.requestContext).toEqual({
      method: "GET",
      target: "list 'Requests' item 42",
      payload: null,
    });
    expect(showAlert).not.toHaveBeenCalled();
  });

  it("does not display load alerts and retains errors for callers", async () => {
    const utils = createUtils();
    const showAlert = vi.fn();
    vi.stubGlobal("alert", showAlert);
    const loadItem = vi.fn(async () => null);
    const getById = vi.fn(() => loadItem);
    const getByTitle = vi.fn(() => ({ items: { getById } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    await expect(utils.data(42, "Requests")).rejects.toThrow("invalid item");
    expect(showAlert).not.toHaveBeenCalled();
  });

  it("throws a mapped SharePoint message without displaying an alert", async () => {
    const utils = createUtils();
    const showAlert = vi.fn();
    vi.stubGlobal("alert", showAlert);
    const failure = new Error(
      `Error making HttpClient request in queryable [400] ::> {"odata.error":{"message":{"value":"An unexpected 'StartArray' node was found when reading from the JSON reader. A 'PrimitiveValue' node was expected."}}}`,
    );
    const add = vi.fn().mockRejectedValue(failure);
    const getByTitle = vi.fn(() => ({ items: { add } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    const error = (await utils.save({ Title: "Item" }, {}, "Requests").catch((e: unknown) => e)) as Error & {
      cause?: unknown;
    };

    expect(error.message).toContain(
      "An unexpected 'StartArray' node was found when reading from the JSON reader. A 'PrimitiveValue' node was expected.",
    );
    expect(error.message).toContain("Debug details:");
    expect(error.message).toContain("Error making HttpClient request");
    expect(error.cause).toBe(failure);
    expect(showAlert).not.toHaveBeenCalled();
  });

  it("does not display save alerts and retains errors for callers", async () => {
    const utils = createUtils();
    const showAlert = vi.fn();
    vi.stubGlobal("alert", showAlert);
    const add = vi.fn().mockRejectedValue(new Error("Synthetic save failure"));
    const getByTitle = vi.fn(() => ({ items: { add } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    await expect(utils.save({ Title: "Item" }, {}, "Requests")).rejects.toThrow("Synthetic save failure");
    expect(showAlert).not.toHaveBeenCalled();
  });

  it("attaches the cleaned payload sent to SharePoint to save errors", async () => {
    const utils = createUtils();
    const update = vi.fn().mockRejectedValue(new Error("Synthetic update failure"));
    const getById = vi.fn(() => ({ update }));
    utils.sp = { web: { lists: { getByTitle: vi.fn(() => ({ items: { getById } })) } } } as unknown as typeof utils.sp;

    const error = (await utils
      .save({ Id: 42, Title: "Changed", Unchanged: "Same" }, { Title: "Original", Unchanged: "Same" }, "Requests")
      .catch((e: unknown) => e)) as SharepointChoiceRequestError;

    expect(error.message).toContain("Synthetic update failure");
    expect(error.message).toContain("Error saving item:");
    expect(error.requestContext).toEqual({
      method: "update",
      target: "list 'Requests' item 42",
      payload: update.mock.calls[0]?.[0],
    });
    expect(error.requestContext.payload).not.toHaveProperty("Unchanged");
    expect(Object.keys(error)).not.toContain("requestContext");
  });

  it("rejects version responses that lack version metadata", async () => {
    const utils = createUtils();
    const versionQuery = vi.fn(async () => [{ Title: "Missing timestamps" }]);
    const top = vi.fn(() => versionQuery);
    const getById = vi.fn(() => ({ versions: { top } }));
    const getByTitle = vi.fn(() => ({ items: { getById } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    await expect(utils.version(42, "Requests")).rejects.toThrow("invalid version data");
  });

  it("uploads pasted rich-text images as list attachments and saves their SharePoint URLs", async () => {
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string };
    };
    const previousContext = contextWindow._spPageContextInfo;
    const watermarkWasPresent = document.getElementById("sp-environment-watermark") !== null;
    contextWindow._spPageContextInfo = {
      webAbsoluteUrl: "https://example.test/sites/test",
      userLoginName: "test-user",
    };

    try {
      const utils = new SharepointChoiceUtilsCtor();
      const dataUrl = "data:image/png;base64,aGVsbG8=";
      const attachmentUrlPrefix = "/sites/test/Lists/Requests/Attachments/42/";
      const update = vi.fn(async (_fields: SharepointChoiceForm) => undefined);
      const attachmentAdd = vi.fn(async (fileName: string, _data: ArrayBuffer) => ({
        file: async () => ({ ServerRelativeUrl: `${attachmentUrlPrefix}${fileName}` }),
      }));
      const item = { update, attachmentFiles: { add: attachmentAdd } };
      const getById = vi.fn(() => item);
      const add = vi.fn(async (_fields: SharepointChoiceForm) => ({ Id: 42 }));
      const getByTitle = vi.fn(() => ({ items: { add, getById } }));
      utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

      const id = await utils.save({ CommentHistory: `<p><img alt="pasted" src="${dataUrl}" /></p>` }, {}, "Requests");

      expect(id).toBe(42);
      expect(add).toHaveBeenCalledOnce();
      expect(add.mock.calls[0]![0]).not.toHaveProperty("CommentHistory");
      expect(attachmentAdd).toHaveBeenCalledOnce();
      expect(new Uint8Array(attachmentAdd.mock.calls[0]![1])).toEqual(new Uint8Array([104, 101, 108, 108, 111]));
      expect(update).toHaveBeenCalledOnce();
      const savedHtml = update.mock.calls[0]![0]["CommentHistory"] as string;
      expect(savedHtml).toContain(attachmentUrlPrefix);
      expect(savedHtml).not.toContain(dataUrl);
      expect(attachmentAdd.mock.invocationCallOrder[0]).toBeLessThan(update.mock.invocationCallOrder[0]!);
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
      if (!watermarkWasPresent) document.getElementById("sp-environment-watermark")?.remove();
    }
  });

  it("shows a per-file list attachment error and sets its upload date on success", async () => {
    const utils = createUtils();
    const attachment: SharepointChoiceAttachment = {
      FileName: "report.txt",
      Data: new ArrayBuffer(1),
    };
    const attachmentAdd = vi
      .fn()
      .mockRejectedValueOnce(new Error("Synthetic attachment transfer failure"))
      .mockResolvedValue(undefined);
    const file = vi.fn(async () => ({ ServerRelativeUrl: "/sites/test/Lists/Requests/Attachments/42/report.txt" }));
    const getByName = vi.fn(() => file);
    const update = vi.fn(async () => undefined);
    const item = { update, attachmentFiles: { add: attachmentAdd, getByName } };
    const getById = vi.fn(() => item);
    const getByTitle = vi.fn(() => ({ items: { getById } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;
    vi.stubGlobal("alert", vi.fn());
    const form: SharepointChoiceForm = { Id: 42, Attachments: { results: [attachment] } };

    const failure = (await utils.save(form, {}, "Requests").catch((e: unknown) => e)) as SharepointChoiceRequestError;
    expect(failure.message).toContain("Synthetic attachment transfer failure");
    expect(failure.requestContext.requests).toMatchObject([
      {
        method: "add attachment",
        target: "list 'Requests' item 42 attachment 'report.txt'",
        payload: { FileName: "report.txt" },
      },
    ]);
    expect(failure.requestContext.requests?.[0]?.payload).not.toHaveProperty("Data");
    expect(attachment.UploadError).toContain("Synthetic attachment transfer failure");

    await utils.save(form, {}, "Requests");

    expect(attachment.UploadError).toBeUndefined();
    expect(attachment.TimeCreated).toBeInstanceOf(Date);
    expect(attachment.ServerRelativeUrl).toContain("/Attachments/42/report.txt");
    expect(attachmentAdd).toHaveBeenCalledTimes(2);
    expect(getByName).toHaveBeenCalledOnce();
  });

  it("retries attachment URL retrieval without uploading the attachment twice", async () => {
    const utils = createUtils();
    const attachment: SharepointChoiceAttachment = {
      FileName: "report.txt",
      Data: new ArrayBuffer(1),
    };
    const attachmentAdd = vi.fn(async () => undefined);
    const file = vi
      .fn()
      .mockRejectedValueOnce(new Error("Synthetic attachment URL failure"))
      .mockResolvedValue({ ServerRelativeUrl: "/sites/test/Lists/Requests/Attachments/42/report.txt" });
    const getByName = vi.fn(() => file);
    const getByTitle = vi.fn(() => ({
      items: {
        getById: vi.fn(() => ({ update: vi.fn(), attachmentFiles: { add: attachmentAdd, getByName } })),
      },
    }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;
    vi.stubGlobal("alert", vi.fn());
    const form: SharepointChoiceForm = { Id: 42, Attachments: { results: [attachment] } };

    const failure = (await utils.save(form, {}, "Requests").catch((e: unknown) => e)) as SharepointChoiceRequestError;
    expect(failure.message).toContain("Synthetic attachment URL failure");
    expect(failure.requestContext.requests?.[0]?.method).toBe("resolve attachment URL");
    expect(attachment.Uploaded).toBe(true);
    expect(attachment.Data).toBeUndefined();
    expect(attachment.ServerRelativeUrl).toBeUndefined();

    await utils.save(form, {}, "Requests");

    expect(attachmentAdd).toHaveBeenCalledOnce();
    expect(getByName).toHaveBeenCalledTimes(2);
    expect(attachment.UploadError).toBeUndefined();
    expect(attachment.ServerRelativeUrl).toBe("/sites/test/Lists/Requests/Attachments/42/report.txt");
    expect(attachment.TimeCreated).toBeInstanceOf(Date);
  });

  it("skips unchanged file metadata updates but still saves changed metadata", async () => {
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string };
    };
    const previousContext = contextWindow._spPageContextInfo;
    const watermarkWasPresent = document.getElementById("sp-environment-watermark") !== null;
    contextWindow._spPageContextInfo = {
      webAbsoluteUrl: "https://example.test/sites/test",
      userLoginName: "test-user",
    };

    try {
      const utils = new SharepointChoiceUtilsCtor();
      const update = vi.fn(async () => undefined);
      const getItem = vi.fn(async () => ({ update }));
      const getFileByServerRelativePath = vi.fn(() => ({ getItem }));
      utils.sp = { web: { getFileByServerRelativePath } } as unknown as typeof utils.sp;

      await utils.saveFiles(
        "/sites/test/Shared Documents",
        undefined,
        undefined,
        {
          results: [
            {
              FileName: "unchanged.docx",
              ServerRelativeUrl: "/sites/test/Shared Documents/unchanged.docx",
              ListItemAllFields: { Title: "Existing title" },
              OldListItemAllFields: { Title: "Existing title" },
            },
            {
              FileName: "changed.docx",
              ServerRelativeUrl: "/sites/test/Shared Documents/changed.docx",
              ListItemAllFields: { Title: "Updated title" },
              OldListItemAllFields: { Title: "Existing title" },
            },
            {
              FileName: "same-metadata.docx",
              ServerRelativeUrl: "/sites/test/Shared Documents/same-metadata.docx",
              ListItemAllFields: { Settings: { first: "one", second: "two" } },
              OldListItemAllFields: { Settings: { second: "two", first: "one" } },
            },
            {
              FileName: "empty-field.docx",
              ServerRelativeUrl: "/sites/test/Shared Documents/empty-field.docx",
              ListItemAllFields: { Optional: null },
              OldListItemAllFields: { Optional: null },
            },
            {
              FileName: "blank-representations.docx",
              ServerRelativeUrl: "/sites/test/Shared Documents/blank-representations.docx",
              ListItemAllFields: { NullToEmpty: "", EmptyToNull: null, UndefinedToNull: null },
              OldListItemAllFields: { NullToEmpty: null, EmptyToNull: "", UndefinedToNull: undefined },
            },
            {
              FileName: "same-multivalue.docx",
              ServerRelativeUrl: "/sites/test/Shared Documents/same-multivalue.docx",
              ListItemAllFields: { Tags: ["Blue"] },
              OldListItemAllFields: {
                Tags: {
                  results: ["Blue"],
                  __metadata: { type: "Collection(Edm.String)" },
                },
              },
            },
          ],
        },
        undefined,
      );

      expect(getFileByServerRelativePath).toHaveBeenCalledOnce();
      expect(getFileByServerRelativePath).toHaveBeenCalledWith("/sites/test/Shared Documents/changed.docx");
      expect(update).toHaveBeenCalledOnce();
      expect(update).toHaveBeenCalledWith({ Title: "Updated title" });
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
      if (!watermarkWasPresent) document.getElementById("sp-environment-watermark")?.remove();
    }
  });

  it("strips nested Angular hash keys before saving changed file metadata", async () => {
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string };
    };
    const previousContext = contextWindow._spPageContextInfo;
    const watermarkWasPresent = document.getElementById("sp-environment-watermark") !== null;
    contextWindow._spPageContextInfo = {
      webAbsoluteUrl: "https://example.test/sites/test",
      userLoginName: "test-user",
    };

    try {
      const utils = new SharepointChoiceUtilsCtor();
      const update = vi.fn(async () => undefined);
      const getItem = vi.fn(async () => ({ update }));
      const getFileByServerRelativePath = vi.fn(() => ({ getItem }));
      utils.sp = { web: { getFileByServerRelativePath } } as unknown as typeof utils.sp;

      await utils.saveFiles(
        "/sites/test/Shared Documents",
        undefined,
        undefined,
        {
          results: [
            {
              FileName: "changed.docx",
              ServerRelativeUrl: "/sites/test/Shared Documents/changed.docx",
              ListItemAllFields: {
                Settings: {
                  Value: "updated",
                  nested: { $$hashKey: "angular:1", keep: true },
                },
              },
              OldListItemAllFields: {
                Settings: { Value: "existing", nested: { keep: true } },
              },
            },
          ],
        },
        undefined,
      );

      expect(update).toHaveBeenCalledWith({
        Settings: JSON.stringify({ Value: "updated", nested: { keep: true } }),
      });
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
      if (!watermarkWasPresent) document.getElementById("sp-environment-watermark")?.remove();
    }
  });

  it("saves null for fields missing from an incomplete file metadata snapshot", async () => {
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string };
    };
    const previousContext = contextWindow._spPageContextInfo;
    const watermarkWasPresent = document.getElementById("sp-environment-watermark") !== null;
    contextWindow._spPageContextInfo = {
      webAbsoluteUrl: "https://example.test/sites/test",
      userLoginName: "test-user",
    };

    try {
      const utils = new SharepointChoiceUtilsCtor();
      const update = vi.fn(async () => undefined);
      const getItem = vi.fn(async () => ({ update }));
      const getFileByServerRelativePath = vi.fn(() => ({ getItem }));
      utils.sp = { web: { getFileByServerRelativePath } } as unknown as typeof utils.sp;

      await utils.saveFiles(
        "/sites/test/Shared Documents",
        undefined,
        undefined,
        {
          results: [
            {
              FileName: "partial.docx",
              ServerRelativeUrl: "/sites/test/Shared Documents/partial.docx",
              ListItemAllFields: { Title: null },
              OldListItemAllFields: { Id: 42, Created: new Date("2024-01-01T00:00:00Z") },
            },
          ],
        },
        undefined,
      );

      expect(update).toHaveBeenCalledOnce();
      expect(update).toHaveBeenCalledWith({ Title: null });
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
      if (!watermarkWasPresent) document.getElementById("sp-environment-watermark")?.remove();
    }
  });

  it("preserves JSON note objects that happen to contain a results property", async () => {
    const utils = createUtils();
    const update = vi.fn(async (_fields: SharepointChoiceForm) => undefined);
    const getById = vi.fn(() => ({ update }));
    const getByTitle = vi.fn(() => ({ items: { getById } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;
    const note = { results: ["note text"], category: "history" };

    await utils.save({ Id: 42, Note: note }, { Note: null }, "Requests");

    expect(update.mock.calls[0]![0]["Note"]).toBe(JSON.stringify(note));
  });

  it("only suppresses generated clears when the original field is explicitly blank", async () => {
    const utils = createUtils();
    const update = vi.fn(async (_fields: SharepointChoiceForm) => undefined);
    const getById = vi.fn(() => ({ update }));
    const getByTitle = vi.fn(() => ({ items: { getById } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    await utils.save({ Id: 42, Link: { Url: "" } }, {}, "Requests");
    await utils.save({ Id: 42, Link: { Url: "" } }, { Link: null }, "Requests");

    expect(update).toHaveBeenCalledOnce();
    expect(update).toHaveBeenCalledWith({ Link: null });
  });

  it("does not update folders when the supplied common metadata is empty", async () => {
    const utils = createUtils();
    const update = vi.fn(async () => undefined);
    const getItem = vi.fn(async () => ({ update }));
    const getFolderByServerRelativePath = vi.fn(() => ({ getItem }));
    utils.sp = { web: { getFolderByServerRelativePath } } as unknown as typeof utils.sp;

    await utils.saveFiles(
      "/sites/test/Shared Documents",
      "Subfolder",
      undefined,
      { results: [] },
      {},
    );

    expect(getFolderByServerRelativePath).not.toHaveBeenCalled();
    expect(update).not.toHaveBeenCalled();
  });

  it("exposes the configured SharePoint context and reads the current user's permissions", async () => {
    const utils = createUtils();
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string; userId?: number };
    };
    const previousContext = contextWindow._spPageContextInfo;
    contextWindow._spPageContextInfo = {
      webAbsoluteUrl: utils.context,
      userLoginName: "test-user",
      userId: 7,
    };

    const groups = vi.fn(async () => [{ LoginName: "Contoso Owners" }]);
    const currentUser = Object.assign(
      vi.fn(async () => ({ Id: 99 })),
      { groups },
    );
    const securityList = vi.fn(async () => ({ Hidden: false, IsApplicationList: false }));
    const getByTitle = vi.fn(() => securityList);
    const web = Object.assign(
      vi.fn(async () => ({ Title: "Contoso" })),
      {
        currentUser,
        lists: { getByTitle },
      },
    );
    utils.sp = { web } as unknown as typeof utils.sp;

    try {
      const permissions = await utils.permissions();

      expect(utils.context).toBe("https://example.test/sites/test");
      expect(utils.sp).toBeDefined();
      expect(permissions).toEqual({
        userId: 7,
        perms: { "Contoso Owners": true, Owners: true },
      });
      expect(groups).toHaveBeenCalledOnce();
      expect(getByTitle).toHaveBeenCalledWith("Security");
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
    }
  });

  it("retains SharePoint group permissions when the optional Security list is missing", async () => {
    const utils = createUtils();
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string; userId?: number };
    };
    const previousContext = contextWindow._spPageContextInfo;
    contextWindow._spPageContextInfo = {
      webAbsoluteUrl: utils.context,
      userLoginName: "test-user",
      userId: 7,
    };

    const groups = vi.fn(async () => [{ LoginName: "Contoso Owners" }]);
    const currentUser = Object.assign(
      vi.fn(async () => ({ Id: 99 })),
      { groups },
    );
    const securityList = vi.fn().mockRejectedValue(Object.assign(new Error("Not Found"), { status: 404 }));
    const getByTitle = vi.fn(() => securityList);
    const web = Object.assign(
      vi.fn(async () => ({ Title: "Contoso" })),
      {
        currentUser,
        lists: { getByTitle },
      },
    );
    utils.sp = { web } as unknown as typeof utils.sp;

    try {
      await expect(utils.permissions()).resolves.toEqual({
        userId: 7,
        perms: { "Contoso Owners": true, Owners: true },
      });
      expect(groups).toHaveBeenCalledOnce();
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
    }
  });

  it("fails closed when the Security list lookup fails for a reason other than it being absent", async () => {
    const utils = createUtils();
    const contextWindow = window as typeof window & {
      _spPageContextInfo?: { webAbsoluteUrl: string; userLoginName?: string; userId?: number };
    };
    const previousContext = contextWindow._spPageContextInfo;
    contextWindow._spPageContextInfo = {
      webAbsoluteUrl: utils.context,
      userLoginName: "test-user",
      userId: 7,
    };

    const groups = vi.fn(async () => [{ LoginName: "Contoso Owners" }]);
    const currentUser = Object.assign(
      vi.fn(async () => ({ Id: 99 })),
      { groups },
    );
    const securityList = vi.fn().mockRejectedValue(Object.assign(new Error("Forbidden"), { status: 403 }));
    const getByTitle = vi.fn(() => securityList);
    const web = Object.assign(
      vi.fn(async () => ({ Title: "Contoso" })),
      {
        currentUser,
        lists: { getByTitle },
      },
    );
    utils.sp = { web } as unknown as typeof utils.sp;
    vi.spyOn(console, "error").mockImplementation(() => {});

    try {
      await expect(utils.permissions()).resolves.toEqual({ userId: 0, perms: {} });
      expect(groups).toHaveBeenCalledOnce();
      expect(console.error).toHaveBeenCalledWith(
        "SharepointChoiceUtils.permissions security list lookup error",
        expect.objectContaining({ status: 403 }),
      );
    } finally {
      if (previousContext) contextWindow._spPageContextInfo = previousContext;
      else delete contextWindow._spPageContextInfo;
    }
  });

  it("checks effective permissions and returns search results using the requested query", async () => {
    const utils = createUtils();
    const hasPermissions = vi.fn(
      (_effective: unknown, permission: PermissionKind) => permission === PermissionKind.ViewListItems,
    );
    const web = Object.assign(vi.fn(), { hasPermissions });
    utils.sp = { web } as unknown as typeof utils.sp;
    const effectivePermissions = vi.fn(async () => ({}));
    const securableObject = {
      getCurrentUserEffectivePermissions: effectivePermissions,
    } as unknown as Parameters<typeof utils.hasPermission>[0];

    expect(await utils.hasPermission(securableObject, [PermissionKind.ViewListItems])).toBe(true);
    expect(effectivePermissions).toHaveBeenCalledOnce();
    expect(hasPermissions).toHaveBeenCalledWith({}, PermissionKind.ViewListItems);

    const searchResults = {} as Awaited<ReturnType<typeof utils.search>>;
    const search = vi.fn(async () => searchResults);
    utils.sp = { search } as unknown as typeof utils.sp;

    await expect(utils.search("Title:alpha", 20, 3)).resolves.toBe(searchResults);
    expect(search).toHaveBeenCalledWith(
      expect.objectContaining({
        Querytext: "Title:alpha",
        RowLimit: 20,
        StartRow: 40,
        EnableInterleaving: true,
        TrimDuplicates: false,
        SelectProperties: ["Title", "Path", "Author", "Editor", "Created", "LastModifiedTime"],
        SortList: [{ Property: "LastModifiedTime", Direction: 1 }],
      }),
    );
  });

  it("loads list field metadata and derives missing values from schema XML", async () => {
    const utils = createUtils();
    const field = {
      Title: "Status",
      InternalName: "Status",
      TypeAsString: "Choice",
      SchemaXml: '<Field DisplayFormat="1" AppendOnly="FALSE" SelectionGroup="7" />',
    };
    const listFields = vi.fn(async () => [field]);
    const select = vi.fn(() => listFields);
    const getByTitle = vi.fn(() => ({ fields: { select } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    const fields = await utils.fields("Requests");

    expect(getByTitle).toHaveBeenCalledWith("Requests");
    expect(fields["Status"]).toMatchObject({
      InternalName: "Status",
      TypeAsString: "Choice",
      DisplayFormat: 1,
      AppendOnly: false,
      SelectionGroup: 7,
      Scope: utils.context,
      SchemaXml: "",
    });
  });

  it("compares SharePoint item versions and labels changed fields", async () => {
    const utils = createUtils();
    const version = {
      Created: "2024-01-01T00:00:00",
      Modified: "2024-01-01T00:00:00",
      Title: "Original",
      VersionLabel: "1.0",
    };
    const versionQuery = vi.fn(async () => [version]);
    const top = vi.fn(() => versionQuery);
    const getById = vi.fn(() => ({ versions: { top } }));
    const getByTitle = vi.fn(() => ({ items: { getById } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    const versions = await utils.version(42, "Requests");

    expect(top).toHaveBeenCalledWith(5000);
    expect(getById).toHaveBeenCalledWith(42);
    expect(versions[0]?.["ChangedFields"]).toEqual([{ field: "Title", from: null, to: "Original" }]);
  });

  it("routes API mapping requests through callApi and sends authenticated HTTP requests", async () => {
    const utils = createUtils();
    const callApi = vi.spyOn(utils, "callApi").mockResolvedValue({ value: "typed response" });

    const response = await utils.msalApi<{ value: string }>("unmapped/items", "Items.Read");

    expect(response?.value).toBe("typed response");
    expect(callApi).toHaveBeenCalledOnce();
    expect(callApi.mock.calls[0]?.[2]).toBe("undefined/Items.Read");
    expect(callApi.mock.calls[0]?.[4]).toBe("GET");
    callApi.mockRestore();

    const { PublicClientApplication } = await import("@azure/msal-browser");
    const initialize = vi.spyOn(PublicClientApplication.prototype, "initialize").mockResolvedValue();
    vi.spyOn(PublicClientApplication.prototype, "handleRedirectPromise").mockResolvedValue(null);
    vi.spyOn(PublicClientApplication.prototype, "getAllAccounts").mockReturnValue([]);
    vi.spyOn(PublicClientApplication.prototype, "acquireTokenSilent").mockResolvedValue({
      accessToken: "test-access-token",
    } as never);
    const request = vi.fn(
      async (_url: RequestInfo | URL, _options?: RequestInit) =>
        new Response(JSON.stringify({ value: "response" }), { status: 200 }),
    );
    vi.stubGlobal("fetch", request);

    await expect(
      utils.callApi("tenant", "client", "api://items.read", "https://api.example.test/items", "POST", { id: 7 }),
    ).resolves.toEqual({ value: "response" });

    const controller = new AbortController();
    await utils.callApi(
      "tenant",
      "client",
      "api://items.read",
      "https://api.example.test/items",
      "POST",
      { id: 7 },
      "json",
      controller.signal,
    );

    expect(initialize).toHaveBeenCalledOnce();
    expect(request).toHaveBeenCalledWith(
      "https://api.example.test/items",
      expect.objectContaining({
        method: "POST",
        headers: {
          Authorization: "Bearer test-access-token",
          "Content-Type": "application/json",
        },
        body: JSON.stringify({ id: 7 }),
      }),
    );
    expect(request).toHaveBeenLastCalledWith(
      "https://api.example.test/items",
      expect.objectContaining({ signal: controller.signal }),
    );

    const aborted = new AbortController();
    aborted.abort();
    await expect(
      utils.callApi(
        "tenant",
        "client",
        "api://items.read",
        "https://api.example.test/items",
        "GET",
        undefined,
        "json",
        aborted.signal,
      ),
    ).rejects.toThrow();
    expect(request).toHaveBeenCalledTimes(2);

    request.mockResolvedValueOnce(new Response(JSON.stringify({ title: "Invalid" }), { status: 400 }));
    const failure = (await utils
      .callApi("tenant", "client", "api://items.read", "https://api.example.test/items", "PUT", { mapped: 1 })
      .catch((e: unknown) => e)) as SharepointChoiceRequestError;
    expect(failure.message).toContain("status 400");
    expect(failure.requestContext).toEqual({
      method: "PUT",
      target: "https://api.example.test/items",
      payload: JSON.stringify({ mapped: 1 }),
      status: 400,
    });
  });

  it("saves folder list items, resolves query parameters, and ensures nested paths", async () => {
    const utils = createUtils();
    const selection = vi.fn(async () => ({ FileRef: "/sites/test/Folder/" }));
    const select = vi.fn(() => selection);
    const getById = vi.fn(() => ({ select }));
    const getByTitle = vi.fn(() => ({ items: { getById } }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;
    const save = vi.spyOn(utils, "save").mockResolvedValue(42);
    const form: SharepointChoiceForm = { Id: 42, Title: "Folder" };

    await expect(utils.saveFolderListItem(form, {}, "Requests", "/sites/test/Folder/")).resolves.toEqual({
      id: 42,
      folderPath: "/sites/test/Folder",
    });
    expect(save).toHaveBeenCalledWith(form, {}, "Requests");

    const testDocument = Object.create(document) as Document;
    Object.defineProperty(testDocument, "location", {
      configurable: true,
      value: { search: "?name=Alice+Smith" },
    });
    vi.stubGlobal("document", testDocument);
    expect(utils.param("name")).toBe("Alice Smith");
    expect(utils.param("missing")).toBeUndefined();

    const folderQuery = vi.fn(async () => ({ Exists: true }));
    const getFolderByServerRelativePath = vi.fn(() => folderQuery);
    utils.sp = { web: { getFolderByServerRelativePath } } as unknown as typeof utils.sp;

    await utils.ensurePath("/sites/test/Folder/Subfolder", 2);

    expect(getFolderByServerRelativePath).toHaveBeenNthCalledWith(1, "/sites/test");
    expect(getFolderByServerRelativePath).toHaveBeenNthCalledWith(2, "/sites/test/Folder");
    expect(getFolderByServerRelativePath).toHaveBeenNthCalledWith(3, "/sites/test/Folder/Subfolder");
  });

  it("retrieves a list root and ordered folder files", async () => {
    const utils = createUtils();
    const rootFolder = vi.fn(async () => ({ ServerRelativeUrl: "/sites/test/Requests" }));
    const getByTitle = vi.fn(() => ({ rootFolder }));
    utils.sp = { web: { lists: { getByTitle } } } as unknown as typeof utils.sp;

    await expect(utils.getRoot("Requests")).resolves.toBe("/sites/test/Requests");

    const file = {
      Name: "report.txt",
      TimeCreated: "2024-01-02T03:04:05Z",
      ServerRelativeUrl: "/sites/test/Shared/report.txt",
      ListItemAllFields: { Title: "Report" },
    };
    const expandedFiles = vi.fn(async () => [file]);
    const expand = vi.fn(() => expandedFiles);
    const orderBy = vi.fn(() => ({ expand }));
    const getFolderByServerRelativePath = vi.fn(() => ({ files: { orderBy } }));
    utils.sp = { web: { getFolderByServerRelativePath } } as unknown as typeof utils.sp;

    const files = await utils.getFiles("/sites/test/Shared", undefined);

    expect(getFolderByServerRelativePath).toHaveBeenCalledWith("/sites/test/Shared");
    expect(orderBy).toHaveBeenCalledWith("TimeCreated");
    expect(files).toHaveLength(1);
    expect(files[0]).toMatchObject({
      FileName: "report.txt",
      ServerRelativeUrl: "/sites/test/Shared/report.txt",
      ListItemAllFields: { Title: "Report" },
    });
    expect(files[0]?.OldListItemAllFields).toEqual({ Title: "Report" });
  });

  it("shows a per-file upload error and clears it after a successful retry", async () => {
    const utils = createUtils();
    const file: SharepointChoiceAttachment = {
      FileName: "report.txt",
      Data: new ArrayBuffer(1),
    };
    const addUsingPath = vi
      .fn()
      .mockRejectedValueOnce(new Error("Synthetic file transfer failure"))
      .mockResolvedValue({ ServerRelativeUrl: "/sites/test/Shared/report.txt" });
    const getFolderByServerRelativePath = vi.fn(() => ({ files: { addUsingPath } }));
    utils.sp = { web: { getFolderByServerRelativePath } } as unknown as typeof utils.sp;
    const showAlert = vi.fn();
    vi.stubGlobal("alert", showAlert);

    const failure = (await utils
      .saveFiles("/sites/test/Shared", undefined, undefined, { results: [file] }, undefined)
      .catch((e: unknown) => e)) as SharepointChoiceRequestError;
    expect(failure.message).toContain("Synthetic file transfer failure");
    expect(failure.requestContext.requests).toMatchObject([
      {
        method: "upload file",
        target: "/sites/test/Shared/report.txt",
        payload: { FileName: "report.txt" },
      },
    ]);
    expect(failure.requestContext.requests?.[0]?.payload).not.toHaveProperty("Data");
    expect(file.UploadError).toContain("Synthetic file transfer failure");
    expect(showAlert).not.toHaveBeenCalled();

    await utils.saveFiles("/sites/test/Shared", undefined, undefined, { results: [file] }, undefined);

    expect(file.UploadError).toBeUndefined();
    expect(file.ServerRelativeUrl).toBe("/sites/test/Shared/report.txt");
    expect(file.TimeCreated).toBeInstanceOf(Date);
  });

  it("moves folders after creating their destination parent and skips same-path moves", async () => {
    const utils = createUtils();
    const ensurePath = vi.spyOn(utils, "ensurePath").mockResolvedValue();
    const movedFolder = vi.fn(async () => ({ ServerRelativeUrl: "/sites/test/Archive%20Folder" }));
    const moveByPath = vi.fn(() => movedFolder);
    const getFolderByServerRelativePath = vi.fn(() => ({ moveByPath }));
    utils.sp = { web: { getFolderByServerRelativePath } } as unknown as typeof utils.sp;

    await expect(utils.relocateFolder("/sites/test/Requests", "/sites/test/Archive Folder")).resolves.toBe(
      "/sites/test/Archive Folder",
    );
    expect(ensurePath).toHaveBeenCalledWith("/sites/test", 4);
    expect(moveByPath).toHaveBeenCalledWith("/sites/test/Archive Folder", {
      KeepBoth: true,
      RetainEditorAndModifiedOnMove: true,
      ShouldBypassSharedLocks: true,
    });

    await expect(utils.relocateFolder("/sites/test/Archive Folder", "/sites/test/Archive Folder/")).resolves.toBeNull();
    expect(getFolderByServerRelativePath).toHaveBeenCalledOnce();
  });
});
