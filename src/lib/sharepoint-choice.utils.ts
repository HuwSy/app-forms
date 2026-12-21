import { spfi, SPFI, SPBrowser } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/site-users";
import "@pnp/sp/site-groups";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";
import "@pnp/sp/attachments";
import "@pnp/sp/files";
import "@pnp/sp/folders";
import "@pnp/sp/profiles";
import "@pnp/sp/search";
import {
  PublicClientApplication,
  createNestablePublicClientApplication,
  type AuthenticationResult,
  type IPublicClientApplication,
} from "@azure/msal-browser";
import { PermissionKind } from "@pnp/sp/security";
import { ISearchQuery, ISort, SearchResults } from "@pnp/sp/search";
import { App } from "./sharepoint-choice.settings";
import {
  SharepointChoicePermission,
  SharepointChoiceForm,
  SharepointChoiceList,
  SharepointChoiceField,
  SharepointChoiceAttachment,
  MAX_PASTED_IMAGE_SIZE_BYTES,
  MAX_PASTED_IMAGE_SIZE_MB,
} from "./sharepoint-choice.models";

interface InlineImageUpload {
  /** Rich-text field containing the image. */
  field: string;
  /** Generated attachment name used for the upload. */
  fileName: string;
  /** Decoded image contents. */
  data: ArrayBuffer;
  /** Temporary source URL replaced with the uploaded attachment URL. */
  placeholder: string;
}

interface InlineImageExtraction {
  /** Valid inline images extracted from the form. */
  uploads: InlineImageUpload[];
  /** Rich-text values with image placeholders, keyed by field name. */
  htmlByField: Map<string, string>;
  /** Number of pasted images omitted for exceeding the size limit. */
  oversizedCount: number;
}

interface SharePointPageContextInfo {
  /** Absolute URL of the current SharePoint web. */
  webAbsoluteUrl?: string;
  /** Current user's login name. */
  userLoginName?: string;
  /** Current user's display name. */
  userDisplayName?: string;
  /** Current user's email address. */
  userEmail?: string;
  /** Current user's SharePoint ID. */
  userId?: number;
  /** Title of the current SharePoint web. */
  webTitle?: string;
}

interface SharePointChoiceWindow extends Window {
  /** SharePoint page context when the host page exposes it. */
  _spPageContextInfo?: SharePointPageContextInfo;
  /** Office host capability information used to detect nested app authentication. */
  Office?: {
    context?: {
      requirements?: {
        isSetSupported?: (requirementSet: string, version: string) => boolean;
      };
    };
  };
}

interface SharePointSecurable {
  /** Gets the current user's effective permission bitmask for a SharePoint object. */
  getCurrentUserEffectivePermissions(): Promise<{ Low: number; High: number }>;
}

interface SharePointVersionChange {
  /** Internal name of the changed field. */
  field: string;
  /** Field value in the preceding version, or `null` for the first version. */
  from: unknown;
  /** Field value in this version. */
  to: unknown;
}

interface SharePointItemVersion extends SharepointChoiceForm {
  /** Version creation timestamp returned by SharePoint. */
  Created: string;
  /** Version modification timestamp returned by SharePoint. */
  Modified: string;
  /** Differences from the preceding version, populated by this module. */
  ChangedFields?: SharePointVersionChange[];
}

/**
 * Query options for retrieving all items from a SharePoint list.
 */
export interface SharepointChoiceListItemsOptions {
  /** OData filter expression, or expressions joined with `and`. */
  filter?: string | string[];
  /** Field names to select. */
  select?: string[];
  /** Related fields to expand. */
  expand?: string[];
  /** Sort field and direction; ascending defaults to `true`. */
  orderBy?: { field: string; ascending?: boolean };
  /** Maximum number of items fetched per page (1–5000). */
  pageSize?: number;
}

/**
 * Checks whether a value is a non-null, non-array object.
 * Shared by the SharePoint Choice components and helpers for response validation.
 */
export function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

/**
 * Details of a failed outbound request, attached by `callApi`, `msalApi`, `data`,
 * `listItems`, and the SharePoint save helpers to the errors they throw.
 * `SharepointChoiceLogging` includes these details in Grafana logs, so consumers
 * only need to pass the caught error to `handleError`.
 */
export interface SharepointChoiceRequestContext {
  /** HTTP method or SharePoint operation attempted. */
  method: string;
  /** API URL or SharePoint list/item target. */
  target: string;
  /** Request body after all mapping and cleanup, as sent (a JSON string for API calls). */
  payload: unknown;
  /** HTTP status when a response was received. */
  status?: number;
  /** Individual requests when a helper reports multiple failures together. */
  requests?: SharepointChoiceRequestContext[];
}

/** An error carrying the {@link SharepointChoiceRequestContext} of the request that failed. */
export type SharepointChoiceRequestError = Error & { requestContext: SharepointChoiceRequestContext };

/**
 * Attaches request details to an error as a non-enumerable `requestContext`
 * property, so serialization and alert text are unchanged. Non-object errors
 * are wrapped in an `Error` with the original value as its `cause`.
 */
export function attachRequestContext(error: unknown, context: SharepointChoiceRequestContext): unknown {
  const target: object =
    typeof error === "object" && error !== null ? error : new Error(String(error), { cause: error });
  if (Object.isExtensible(target)) {
    Object.defineProperty(target, "requestContext", {
      value: context,
      configurable: true,
      enumerable: false,
      writable: true,
    });
  }
  return target;
}

interface ListItemValidationResult {
  /** Field reported by SharePoint's validate-and-update response. */
  FieldName?: string;
  /** Value reported for the field. */
  FieldValue?: string;
  /** ID of the created or updated list item. */
  ItemId?: number;
}

interface ListItemValidationResponse {
  /** Validation results when SharePoint wraps them in an object. */
  value?: ListItemValidationResult[];
}

/**
 * Converts an unknown error into readable alert/debug text, preferring useful
 * nested service messages and adding guidance for recognized common failures.
 * The returned text may include the original error details for troubleshooting.
 * Embedded JSON scanning and recursive candidate discovery are bounded.
 *
 * @param error Error value, including non-`Error` objects returned by APIs.
 * @param context Optional operation label included in the diagnostic details.
 * @returns Human-readable error text; this function does not display the alert.
 */
export function MapErrors(error: unknown, context?: string): string {
  /** A candidate message and its ranking metadata. */
  interface AlertMessageCandidate {
    /** User-facing message text. */
    message: string;
    /** Relative preference used to select the most useful message. */
    score: number;
    /** Whether the text was extracted or generated as guidance. */
    kind: "extracted" | "guidance";
    /** More specific extracted detail accompanying generated guidance. */
    details?: string;
  }

  const alertMessageKeyScores: Record<string, number> = {
    usermessage: 110,
    errordescription: 105,
    errormessage: 100,
    message: 95,
    detail: 90,
    details: 85,
    title: 80,
    reason: 75,
    description: 70,
    messages: 70,
    errors: 65,
    error: 60,
    body: 35,
    responsetext: 35,
    returned: 20,
    value: 10,
  };

  /** Removes stack-trace lines from a candidate user-facing message. */
  function stripStackTrace(details: string): string {
    const lines = details.split(/\r?\n/);
    const stackStart = lines.findIndex((line) => /^\s*(?:at\s+\S+|stack trace\s*:|--- End of stack trace)/i.test(line));
    return lines
      .slice(0, stackStart < 0 ? lines.length : stackStart)
      .join("\n")
      .trim();
  }

  /** Serializes an error for diagnostics without including an Error stack. */
  function errorDetails(error: unknown): string {
    if (typeof error === "string") return stripStackTrace(error);
    if (error instanceof Error) return `${error.name}: ${error.message}`;

    try {
      return JSON.stringify(error, (key, value: unknown) => (key === "stack" ? undefined : value)) ?? String(error);
    } catch (serializationError) {
      return stripStackTrace(String(error));
    }
  }

  /** Collects common code/message fields from an error object. */
  function errorCodes(error: unknown): string {
    if (typeof error !== "object" || error === null) return "";

    const record = error as Record<string, unknown>;
    return ["errorCode", "code", "errorMessage", "message"]
      .map((key) => record[key])
      .filter((value): value is string => typeof value === "string")
      .join("\n");
  }

  /** Extracts a bounded set of JSON values embedded in response text. */
  function embeddedJsonValues(text: string): unknown[] {
    const values: unknown[] = [];

    const raw = text.slice(0, 100_000);
    const decoded = raw.replace(/\\"/g, '"').replace(/\\\\u([0-9a-f]{4})/gi, (_match, code: string) => `\\u${code}`);

    for (const searchable of raw === decoded ? [raw] : [raw, decoded]) {
      for (let start = 0; start < searchable.length && values.length < 20; start++) {
        const opening = searchable[start];
        if (opening !== "{" && opening !== "[") continue;

        const closings: string[] = [opening === "{" ? "}" : "]"];
        let inString = false;
        let escaped = false;

        for (let end = start + 1; end < searchable.length; end++) {
          const character = searchable[end]!;
          if (inString) {
            if (escaped) escaped = false;
            else if (character === "\\") escaped = true;
            else if (character === '"') inString = false;
            continue;
          }

          if (character === '"') inString = true;
          else if (character === "{") closings.push("}");
          else if (character === "[") closings.push("]");
          else if (character === "}" || character === "]") {
            if (closings.pop() !== character) break;
            if (closings.length > 0) continue;

            const segment = searchable.slice(start, end + 1);
            let parsed = false;
            let value: unknown;
            try {
              value = JSON.parse(segment);
              parsed = true;
            } catch {}

            if (!parsed) {
              try {
                const decoded = JSON.parse(`"${segment}"`);
                if (typeof decoded === "string") {
                  value = JSON.parse(decoded);
                  parsed = true;
                }
              } catch {}
            }

            if (parsed) {
              values.push(value);
              start = end;
            }
            break;
          }
        }
      }
    }

    return values;
  }

  /** Returns the relevance weight assigned to a message-like property name. */
  function alertMessageKeyScore(key: string): number {
    return alertMessageKeyScores[key.toLowerCase().replace(/[-_\s]/g, "")] ?? 0;
  }

  /** Recursively finds likely useful messages without following unsafe accessors. */
  function collectAlertMessageCandidates(error: unknown): AlertMessageCandidate[] {
    const candidates: AlertMessageCandidate[] = [];
    const visited = new WeakSet<object>();
    let visitedCount = 0;

    /** Adds a cleaned, scored message unless it is empty. */
    const addCandidate = (value: string, relevance: number): void => {
      const message = stripStackTrace(value);
      if (!message) return;

      let score = relevance + Math.min(message.length, 240) / 80;
      if (
        /^(?:bad request|internal server error|request failed(?: with status code \d+)?|validation failed|one or more validation errors occurred|the request is invalid|something went wrong|an error occurred|unknown error)[.!:]?$/i.test(
          message,
        )
      )
        score -= 50;
      if (/^(?:exception getting API data|error making HttpClient request|http failure response)/i.test(message))
        score -= 60;
      if (/\b(?:stack trace|at\s+[\w.$]+\s*\()/i.test(message)) score -= 30;

      candidates.push({ message, score, kind: "extracted" });
    };

    /** Walks nested values while limiting recursion and avoiding cycles/accessors. */
    const visit = (value: unknown, depth: number, relevance: number, allowPlainText: boolean): void => {
      if (depth > 10 || visitedCount > 300) return;

      if (typeof value === "string") {
        const embedded = embeddedJsonValues(value);
        if (embedded.length > 0) {
          embedded.forEach((item) => visit(item, depth + 1, relevance, false));
        } else if (allowPlainText || relevance > 0) {
          addCandidate(value, relevance);
        }
        return;
      }

      if (typeof value !== "object" || value === null || visited.has(value)) return;
      visited.add(value);
      visitedCount++;

      if (Array.isArray(value)) {
        value.forEach((item) => visit(item, depth + 1, relevance, relevance > 0));
        return;
      }

      if (value instanceof Error) {
        visit(value.message, depth + 1, Math.max(relevance, alertMessageKeyScore("message")), true);
        const cause = (value as Error & { cause?: unknown }).cause;
        if (cause !== undefined) visit(cause, depth + 1, Math.max(relevance, alertMessageKeyScore("error")), false);
        if (typeof value.stack === "string") visit(value.stack, depth + 1, relevance, false);
      }

      for (const key of Object.keys(value)) {
        if (value instanceof Error && (key === "message" || key === "stack" || key === "cause")) continue;
        const descriptor = Object.getOwnPropertyDescriptor(value, key);
        if (!descriptor || !("value" in descriptor)) continue;

        const keyScore = alertMessageKeyScore(key);
        visit(descriptor.value, depth + 1, Math.max(relevance, keyScore), keyScore > 0 || relevance > 0);
      }
    };

    visit(error, 0, 0, true);
    return candidates;
  }

  /** Chooses an alert heading from explicit context or a recognized error prefix. */
  function alertHeading(context: string | undefined, details: string): string | undefined {
    if (context?.trim()) return context.trim();
    const firstLine = details.trim().split(/\r?\n/, 1)[0]?.trim();
    return firstLine &&
      /^Error\s+(?:saving|loading|retrieving|retreiving|deleting|adding|extracting|importing)[^:\r\n]*:\s*$/i.test(
        firstLine,
      )
      ? firstLine
      : undefined;
  }

  const alertMessageRules: Array<{
    matches: RegExp;
    message: (details: string) => string;
  }> = [
    {
      matches: /locked for shared use/i,
      message: (details) => {
        const fileName = details.match(/Error saving file (.+?) in folder /i)?.[1];
        return `${fileName ? `File "${fileName}"` : "This file"} is already open for shared use, blocking the save. Please close any open tabs or clients using this file before trying again.`;
      },
    },
    {
      matches: /interaction_in_progress/i,
      message: () => "A sign-in is already in progress. Complete the open sign-in flow before trying again.",
    },
    {
      matches: /consent_required/i,
      message: () =>
        "This app needs additional permissions before it can continue. Ask your administrator to grant consent.",
    },
    {
      matches: /login_required|interaction_required/i,
      message: () => "Your sign-in needs to be refreshed. Sign in again, then retry.",
    },
    {
      matches: /\[(?:401|403)\]|access denied|unauthorized|forbidden/i,
      message: () =>
        "You do not have permission to complete this SharePoint action. Sign in with an account that has access, then try again.",
    },
    {
      matches: /\[404\]|file not found|does not exist/i,
      message: () =>
        "The requested SharePoint item could not be found. It may have been moved or deleted; refresh and try again.",
    },
    {
      matches: /failed to fetch|network error|network request failed/i,
      message: () => "The request could not reach the service. Check your connection and try again.",
    },
  ];

  const rawDetails = errorDetails(error);
  const details = context ? `${context}\n\n${rawDetails}` : rawDetails;
  const candidates = collectAlertMessageCandidates(error);
  const bestExtractedCandidate = candidates.reduce<AlertMessageCandidate | undefined>(
    (best, candidate) => (best === undefined || candidate.score > best.score ? candidate : best),
    undefined,
  );
  const searchable = `${details}\n${errorCodes(error)}\n${candidates.map((candidate) => candidate.message).join("\n")}`;
  const matchingRule = alertMessageRules.find((rule) => rule.matches.test(searchable));
  if (matchingRule) {
    candidates.push({
      message: matchingRule.message(details),
      score: 120,
      kind: "guidance",
      details: bestExtractedCandidate?.message,
    });
  }

  const bestCandidate = candidates.reduce<AlertMessageCandidate | undefined>(
    (best, candidate) => (best === undefined || candidate.score > best.score ? candidate : best),
    undefined,
  );
  if (bestCandidate?.kind === "guidance") {
    const heading = alertHeading(context, rawDetails);
    return [
      heading,
      bestCandidate.message,
      bestCandidate.details ? `Error details:\n${bestCandidate.details}` : undefined,
      `Debug details:\n${details}`,
    ]
      .filter((section): section is string => !!section)
      .join("\n\n");
  }
  if (bestCandidate && bestCandidate.message !== rawDetails) {
    const heading = alertHeading(context, rawDetails);
    return heading ? `${heading}\n\n${bestCandidate.message}` : bestCandidate.message;
  }
  return details;
}

/**
 * SharePoint-facing helpers for reading, transforming, and persisting list and
 * file data, as well as searching and calling authenticated APIs.
 */
export class SharepointChoiceUtils {
  /** Reuses initialized MSAL applications for matching authentication settings. */
  private static readonly msalApplications = new Map<string, Promise<IPublicClientApplication>>();

  /** Normalized absolute URL of the SharePoint web used by this instance. */
  public readonly context: string;

  /** Resolves to true only after the SharePoint web endpoint responds successfully. */
  public readonly connectionReady: Promise<boolean>;

  /** PnP SharePoint client configured for {@link context}. */
  public sp: SPFI;

  /**
   * Creates a SharePoint client for the supplied web or the current page's web.
   * Also starts best-effort classic page-context setup and adds a non-live
   * environment watermark when one is not already present.
   *
   * @param context Optional site URL or path; when omitted, page context or the
   * current page URL is used.
   */
  public constructor(context?: string) {
    const pageContextWindow = window as SharePointChoiceWindow;
    // if no mock or null or empty or incomplete context try to get this from the current page url
    this.context =
      context ||
      pageContextWindow._spPageContextInfo?.webAbsoluteUrl ||
      document.location.href.replace(/(\/SitePages\/|\/Pages\/|\/_layouts\/|\/Lists\/|#|\?).*$/i, "");

    // ensure full url
    if (!this.context.startsWith("https://"))
      this.context = document.location.origin + "/" + this.context.replace(/^\//, "");

    this.context = this.context.replace(/\/$/, "");

    this.sp = spfi().using(SPBrowser({ baseUrl: this.context }));

    this.connectionReady = this.mockClassicContext(!!context).then(
      () => true,
      (error: unknown) => {
        console.error("SharepointChoiceUtils.mockClassicContext initialization error", error);
        return false;
      },
    );

    this.watermark();
  }

  /** Adds a release watermark to the document for non-live environments. */
  private watermark() {
    if (App.Release != "LIVE" && document.getElementById("sp-environment-watermark") == null) {
      const watermarkStyle = document.createElement("style");
      watermarkStyle.id = "sp-environment-watermark";
      watermarkStyle.innerHTML = `[ng-version]::before{content: '${Array(11).fill(App.Release).join(" - ")}';}`;
      document.head.appendChild(watermarkStyle);
    }
  }

  /**
   * Populates the classic SharePoint page-context object when needed.
   * It may perform web and current-user requests; failures reject the returned
   * promise and are handled by the constructor's best-effort caller.
   *
   * @param overwrite Replaces an existing web URL when a context was explicitly supplied.
   */
  private async mockClassicContext(overwrite: boolean = false) {
    // drop out early if no SP
    const web = await this.sp.web();
    const pageContextWindow = window as SharePointChoiceWindow;
    // no classic sp context then mock one up, or if a sprecific context passed in then overwrite if different
    if (
      !pageContextWindow._spPageContextInfo ||
      (overwrite && pageContextWindow._spPageContextInfo.webAbsoluteUrl != this.context)
    )
      pageContextWindow._spPageContextInfo = {
        webAbsoluteUrl: this.context,
      };
    // no user in context
    if (!pageContextWindow._spPageContextInfo.userLoginName) {
      const currentUser = await this.sp.web.currentUser();
      pageContextWindow._spPageContextInfo = {
        userLoginName: currentUser.LoginName,
        userDisplayName: currentUser.Title,
        userEmail: currentUser.Email,
        userId: currentUser.Id,
        webAbsoluteUrl: this.context,
        webTitle: web.Title,
      };
    }
  }

  /**
   * Builds a flat permission map from the current user, SharePoint groups, and
   * (when present) the hidden application `Security` list. Group and security
   * lookup failures return an empty permission result; a missing `Security`
   * list retains permissions found from SharePoint groups. This does not
   * resolve all directory-group assignments.
   *
   * @returns The SharePoint user ID and permission names mapped to `true`.
   */
  public async permissions(): Promise<SharepointChoicePermission> {
    const pageContextWindow = window as SharePointChoiceWindow;

    const userPermissions: SharepointChoicePermission = {
      userId: 0,
      perms: {},
    };

    let webTitle: string;
    try {
      webTitle = (await this.sp.web()).Title;
      const contextUserId = pageContextWindow._spPageContextInfo?.userId;
      userPermissions.userId =
        typeof contextUserId == "number" && contextUserId > 0 ? contextUserId : (await this.sp.web.currentUser()).Id;
    } catch (e) {
      console.error("SharepointChoiceUtils.permissions web/user lookup error", e);
      return userPermissions;
    }
    if (userPermissions.userId <= 0) return userPermissions;

    try {
      // get any directly assigned groups
      // this doesnt work well with ad and aad groups assignments
      const userGroups = await this.sp.web.currentUser.groups();
      userGroups.forEach((group) => {
        userPermissions.perms[group.LoginName] = true;
        if (group.LoginName.startsWith(`${webTitle} `))
          userPermissions.perms[group.LoginName.replace(`${webTitle} `, "")] = true;
      });
    } catch (e) {
      console.error("SharepointChoiceUtils.permissions group lookup error", e);
      return { userId: 0, perms: {} };
    }

    // ad and aad groups within sp groups dont always expose groups above
    // this depends on hidden, no crawl list with specific permissions assigned to the same list item title and created by SHAREPOINT\System Account
    const securityList = this.sp.web.lists.getByTitle("Security");
    let securityListInfo: Awaited<ReturnType<typeof securityList>>;
    try {
      securityListInfo = await securityList();
    } catch (e) {
      if (typeof e === "object" && e !== null && "status" in e && e.status === 404) return userPermissions;
      console.error("SharepointChoiceUtils.permissions security list lookup error", e);
      return { userId: 0, perms: {} };
    }

    if (
      typeof securityListInfo === "object" &&
      securityListInfo !== null &&
      "Hidden" in securityListInfo &&
      securityListInfo.Hidden === true &&
      "IsApplicationList" in securityListInfo &&
      securityListInfo.IsApplicationList === true
    ) {
      try {
        const securityEntries = await securityList.items.select("Title").top(5000)();
        securityEntries.forEach((entry) => {
          userPermissions.perms[entry.Title] = true;
          if (entry.Title.startsWith(`${webTitle} `))
            userPermissions.perms[entry.Title.replace(`${webTitle} `, "")] = true;
        });
      } catch (e) {
        console.error("SharepointChoiceUtils.permissions security list lookup error", e);
        return { userId: 0, perms: {} };
      }
    }

    return userPermissions;
  }

  /**
   * Checks whether the current user has at least one requested permission on
   * a SharePoint securable object. Lookup failures are logged and return `false`.
   *
   * @param securableObject SharePoint object exposing effective permissions.
   * @param permissions Permission kinds; an empty list returns `false`.
   * @returns `true` when any requested permission is granted.
   */
  public async hasPermission(securableObject: SharePointSecurable, permissions: PermissionKind[]): Promise<boolean> {
    try {
      const effectivePermissions = await securableObject.getCurrentUserEffectivePermissions();
      for (const requiredPermission of permissions) {
        if (this.sp.web.hasPermissions(effectivePermissions, requiredPermission)) return true;
      }
    } catch (e) {
      // permission request failed so return false below
      console.error("SharepointChoiceUtils.hasPermission lookup error", e);
    }
    return false;
  }

  /**
   * Runs a SharePoint search query with paging and optional sort, selection,
   * highlighted-detail, and refinement settings.
   *
   * @param query SharePoint Search query text.
   * @param limit Maximum rows per page (defaults to 1000).
   * @param page One-based page number used to calculate the start row.
   * @param sort Optional search sort descriptors.
   * @param select Optional properties to return.
   * @param detail Optional properties to highlight and use as refiners.
   * @param filter Optional refinement filters.
   * @returns PnP search results, including the response metadata.
   */
  public async search(
    query: string,
    limit: number = 1000,
    page: number = 1,
    sort?: ISort[],
    select?: string[],
    detail?: string[],
    filter?: string[],
  ): Promise<SearchResults> {
    return await this.sp.search(<ISearchQuery>{
      Querytext: query,
      RowLimit: limit,
      StartRow: (page - 1) * limit,
      EnableInterleaving: true,
      TrimDuplicates: false,
      HitHighlightedProperties: detail ? detail : ["Title", "Path", "Content"],
      SelectProperties: select ? select : ["Title", "Path", "Author", "Editor", "Created", "LastModifiedTime"],
      EnableSorting: true,
      SortList: sort ? sort : [{ Property: "LastModifiedTime", Direction: 1 }],
      Refiners: (detail ? detail : ["Title", "Path"]).join(","),
      RefinementFilters: filter ? filter : [],
    });
  }

  /**
   * Loads a list's field definitions, merging attributes from each field's
   * schema XML and setting their scope to this instance's site context.
   * If SharePoint lookup fails, logs the error and returns a minimal `Title`
   * field definition for consuming-app test environments.
   *
   * @param listTitle SharePoint list title.
   * @returns Field definitions keyed by internal field name.
   */
  public async fields(listTitle: string): Promise<SharepointChoiceList> {
    const fieldDefinitions: SharepointChoiceList = {};

    try {
      // even though the main fields are in the selection not all are returned such as Format, so parse the SchemaXml for the rest
      const selectedFieldNames =
        "Title,InternalName,TypeAsString,Scope,Required,Choices,MaxLength,Description,DisplayFormat,AppendOnly,SelectionGroup,Format,FillInChoice,RichText,ReadOnlyField,DefaultValue,SchemaXml".split(
          ",",
        );
      const listFields = await this.sp.web.lists.getByTitle(listTitle).fields.select(...selectedFieldNames)();
      listFields.forEach((field) => {
        if (field.SchemaXml) {
          const fieldValues = field as typeof field & Record<string, unknown>;
          const schemaAttributes = new DOMParser().parseFromString(field.SchemaXml, "text/xml").documentElement
            .attributes;
          Array.from(schemaAttributes).forEach((attribute) => {
            if (!fieldValues[attribute.name]) {
              const value = attribute.value;
              fieldValues[attribute.name] =
                value == "TRUE"
                  ? true
                  : value == "FALSE"
                    ? false
                    : !isNaN(parseFloat(value)) && isFinite(Number(value))
                      ? parseFloat(value)
                      : value;
            }
          });
          // prevent reparsing anywhere else
          field.SchemaXml = "";
        }
        // override scope to current context as it will be used for cross site apps
        field.Scope = this.context;
        fieldDefinitions[field.InternalName] = field as SharepointChoiceField;
      });
    } catch (e) {
      // This mock fallback is required by consuming-app unit tests without a SharePoint list.
      console.error("SharepointChoiceUtils.fields schema lookup error", e);
      fieldDefinitions["Title"] = {
        TypeAsString: "Text",
        InternalName: "Title",
        MaxLength: 16,
        Description: "Tooltip",
        Scope: this.context,
      };
    }

    return fieldDefinitions;
  }

  /**
   * Normalizes item values in place for form use: removes SharePoint metadata,
   * converts empty strings and recognized dates, unwraps lookup values, parses
   * JSON-like strings, and loads attachments when list and item IDs are given.
   *
   * @param itemData SharePoint item data; this object is mutated.
   * @param listTitle List title required to fetch attachment files.
   * @param itemId Item ID required to fetch attachment files.
   */
  private async cleanLoadKeys(itemData: SharepointChoiceForm, listTitle?: string, itemId?: number) {
    // exclude these fields from data entirely
    const excludedFields = [
      "IsCurrentVersion",
      "VersionId",
      "File_x005f_x0020_x005f_Type",
      "owshiddenversion",
      "Order",
      "Last_x005f_x0020_x005f_Modified",
      "Created_x005f_x0020_x005f_Date",
      "ParentUniqueId",
      "ScopeId",
      "NoExecute",
      "ContentVersion",
      "SMLastModifiedDate",
      "SMTotalFileStreamSize",
      "WorkflowVersion",
      "ProgId",
      "MetaInfo",
      "Restricted",
      "OriginatorId",
      "AccessPolicy",
      "SortBehavior",
    ];

    for (const fieldName in itemData) {
      // excludedFields
      if (excludedFields.includes(fieldName)) {
        delete itemData[fieldName];
        continue;
      }

      // people fields return twice
      if (
        fieldName.endsWith("StringId") &&
        (itemData[fieldName.replace(/StringId$/, "Id")] || itemData[fieldName.replace(/StringId$/, "Id")] === null)
      ) {
        delete itemData[fieldName];
        continue;
      }

      // remove odata. prefixed
      if (fieldName.startsWith("odata.") || fieldName == "__metadata") {
        delete itemData[fieldName];
        continue;
      }

      // if there are attachments start loading
      if (fieldName == "Attachments" && listTitle && itemId) {
        if (itemData[fieldName])
          // this will be a boolean off the sp api so coerce truethiness and get results if true
          itemData[fieldName] = {
            results: await this.sp.web.lists.getByTitle(listTitle).items.getById(itemId).attachmentFiles(),
          };
        else itemData[fieldName] = { results: [] };
        continue;
      }

      // blank is null
      if (itemData[fieldName] === "") itemData[fieldName] = null;

      // dont process nulls or blanks
      if (itemData[fieldName] == null) continue;

      // return multifields to results, old behaviour for old people fields and to prevent json paring clashing
      const fieldValue = itemData[fieldName];
      if (Array.isArray(fieldValue) && fieldValue.length > 0) {
        const results = fieldValue.filter((value) => value && !String(value).includes("\n"));
        const sampleValue = results[0] ?? fieldValue[0];
        itemData[fieldName] = {
          results,
          __metadata: {
            type: typeof sampleValue == "number" ? "Collection(Edm.Int32)" : "Collection(Edm.String)",
          },
        };
        continue;
      }

      // version history objects have name fields as this
      if (isRecord(fieldValue) && fieldValue["LookupValue"]) {
        itemData[fieldName] = fieldValue["LookupValue"];
        continue;
      }

      // dates and date times
      const dateValue = String(fieldValue);
      if (
        /^[1920]{2}[0-9]{2}\-[01][0-9]\-[0-3][0-9][ T][0-2][0-9]:[0-5][0-9](:[0-6][0-9](\.[0-9]+)?)?(Z|(\+|-)[0-1]?[0-9](:?[0-5][0-9])?)?$/.test(
          dateValue,
        ) ||
        /^[1920]{2}[0-9]{2}\-[01][0-9]\-[0-3][0-9]$/.test(dateValue)
      ) {
        itemData[fieldName] = new Date(dateValue);
        continue;
      }

      // parse objects within text fields for looped data
      try {
        if (typeof fieldValue !== "string") continue;
        const firstCharacter = fieldValue.trim().substring(0, 1);
        if (
          (firstCharacter == "{" || firstCharacter == "[") &&
          fieldValue.trim().endsWith(firstCharacter == "{" ? "}" : "]")
        ) {
          itemData[fieldName] = JSON.parse(fieldValue);
          itemData[fieldName] = this.parseLoop(itemData[fieldName]);
          continue;
        }
      } catch (e) {
        // no further parsable dates
        console.error("SharepointChoiceUtils.cleanLoadKeys parse fallback", e, fieldName);
      }
    }
  }

  /**
   * Loads and normalizes one list item for form use.
   *
   * @param id SharePoint item ID.
   * @param listTitle SharePoint list title.
   * @param suppressAlert When `true`, suppresses the user-facing error alert.
   * @returns The normalized item data.
   * @throws Rethrows lookup or normalization errors with list/item request context.
   */
  public async data(id: number, listTitle: string, suppressAlert = false): Promise<SharepointChoiceForm> {
    try {
      const response: unknown = await this.sp.web.lists.getByTitle(listTitle).items.getById(id)();
      if (!isRecord(response)) throw new TypeError(`SharePoint returned an invalid item for list ${listTitle}.`);
      const itemData: SharepointChoiceForm = response;
      await this.cleanLoadKeys(itemData, listTitle, id);
      return itemData;
    } catch (e) {
      if (!suppressAlert) alert(MapErrors(e, "Error loading:"));
      throw attachRequestContext(e, {
        method: "GET",
        target: `list '${listTitle}' item ${id}`,
        payload: null,
      });
    }
  }

  /**
   * Retrieves every item in a list by following SharePoint result pages, will automatically expand nested properties if requested in the select fields.
   *
   * @param listTitle SharePoint list title.
   * @param options Optional OData filtering, field selection, expansion, ordering, and page size.
   * @returns All retrieved items, typed as `TItem` without runtime schema validation.
   * @throws RangeError if `pageSize` is not an integer from 1 through 5000; rethrows
   * request failures with the list query in `requestContext`.
   */
  public async listItems<TItem = Record<string, unknown>>(
    listTitle: string,
    options: SharepointChoiceListItemsOptions = {},
  ): Promise<TItem[]> {
    const pageSize = options.pageSize ?? 5000;
    if (!Number.isInteger(pageSize) || pageSize < 1 || pageSize > 5000)
      throw new RangeError("SharePoint list item page size must be an integer between 1 and 5000.");

    const filter = Array.isArray(options.filter)
      ? options.filter
          .map((condition) => condition.trim())
          .filter(Boolean)
          .join(" and ")
      : options.filter?.trim();

    const nestedFields = options.select?.some((field) => field.includes("/"))
      ? options.select.filter((field) => field.includes("/")).map((field) => field.split("/")[0]!)
      : [];
    const autoExpandFields = nestedFields.filter((field) => !(options.expand ?? []).includes(field));
    const requestPayload = {
      ...(filter ? { filter } : {}),
      expand: [...autoExpandFields, ...(options.expand ?? [])],
      ...(options.select?.length ? { select: options.select } : {}),
      ...(options.orderBy ? { orderBy: options.orderBy } : {}),
      pageSize,
    };

    try {
      let query = this.sp.web.lists.getByTitle(listTitle).items;
      if (filter) query = query.filter(filter);
      // if options.select has a / in any field, it indicates a nested property and may require expand but dont duplicate existing expands
      if (nestedFields.length > 0) {
        if (autoExpandFields.length) query = query.expand(...autoExpandFields);
      }
      if (options.expand?.length) query = query.expand(...options.expand);
      if (options.select?.length) query = query.select(...options.select);
      if (options.orderBy) query = query.orderBy(options.orderBy.field, options.orderBy.ascending ?? true);

      const results: TItem[] = [];
      for await (const page of query.top(pageSize)) results.push(...page);
      return results;
    } catch (e) {
      throw attachRequestContext(e, {
        method: "GET",
        target: `list '${listTitle}' items`,
        payload: requestPayload,
      });
    }
  }

  /**
   * Loads up to 5,000 item versions, normalizes their values, and annotates each
   * version with fields that differ from the preceding version.
   *
   * @param id SharePoint item ID.
   * @param listTitle SharePoint list title.
   * @param spec Optional field definitions; when supplied, only listed fields are compared
   * and their display titles are used in change records.
   * @returns Version data in SharePoint's returned order with `ChangedFields` populated.
   * @throws TypeError if SharePoint returns data that is not a valid version collection.
   */
  public async version(
    id: number,
    listTitle: string,
    spec: SharepointChoiceList | null = null,
  ): Promise<SharepointChoiceForm[]> {
    // SharePoint returns versions in reverse order; this endpoint request is capped at 5,000.
    const response: unknown = await this.sp.web.lists.getByTitle(listTitle).items.getById(id).versions.top(5000)();
    if (
      !Array.isArray(response) ||
      !response.every(
        (version: unknown): version is SharePointItemVersion =>
          isRecord(version) && typeof version["Created"] === "string" && typeof version["Modified"] === "string",
      )
    ) {
      throw new TypeError(`SharePoint returned invalid version data for list ${listTitle}, item ${id}.`);
    }
    const itemVersions: SharePointItemVersion[] = response;

    // exclude these fields
    const excludedFields = [
      "ID",
      "Created",
      "Author",
      "Editor",
      "Modified",
      "FileRef",
      "FileDirRef",
      "FileLeafRef",
      "ItemChildCount",
      "FolderChildCount",
      "Attachments",
      "FSObjType",
      "VersionLabel",
      "GUID",
      "UniqueId",
    ];

    const normalize = (value: unknown): unknown => {
      if (value instanceof Date) return value.toJSON();
      if (Array.isArray(value)) return value.map(normalize);
      if (value !== null && typeof value == "object") {
        const record = value as Record<string, unknown>;
        return Object.keys(record)
          .sort()
          .reduce<Record<string, unknown>>((normalized, key) => {
            normalized[key] = normalize(record[key]);
            return normalized;
          }, {});
      }
      return value;
    };

    const format = (value: unknown): unknown => {
      if (value === null || typeof value != "object") return value;
      if (value instanceof Date) return value.toLocaleString();
      const results = (value as Record<string, unknown>)["results"];
      if (Array.isArray(results))
        return results
          .map(format)
          .sort((a, b) => String(a).localeCompare(String(b)))
          .join(", ");
      return JSON.stringify(normalize(value));
    };

    // versions return reverse order, so process from oldest to newest
    let versionIndex = itemVersions.length - 1;
    let previousVersion: SharePointItemVersion | null = null;
    // SharePoint includes the current item as a version, so the returned collection is non-empty.
    do {
      const currentVersion = itemVersions[versionIndex]!;
      // these dates are always utc when they lack z or +
      currentVersion.Created += currentVersion.Created.includes("Z") || currentVersion.Created.includes("+") ? "" : "Z";
      currentVersion.Modified +=
        currentVersion.Modified.includes("Z") || currentVersion.Modified.includes("+") ? "" : "Z";

      await this.cleanLoadKeys(currentVersion);
      currentVersion.ChangedFields = [];

      for (const fieldName of Object.keys(currentVersion)) {
        if ((spec && !spec[fieldName]) || excludedFields.includes(fieldName)) continue;

        const currentValue = format(currentVersion[fieldName]);
        const previousValue = previousVersion ? format(previousVersion[fieldName]) : null;

        if (fieldName == "ChangedFields") continue;
        if (currentValue == previousValue) continue;

        currentVersion.ChangedFields.push({
          field: spec ? spec[fieldName]?.Title || fieldName : fieldName,
          from: previousValue,
          to: currentValue,
        });
      }

      previousVersion = currentVersion;
      versionIndex--;
    } while (versionIndex >= 0);

    // output history with exisiting version info plus the changes for each version for use in history tabs
    return itemVersions;
  }

  /** Recursively converts recognized date strings in parsed JSON values to `Date` objects. */
  private parseLoop(value: unknown): unknown {
    try {
      if (typeof value == "string") {
        if (
          /^[1920]{2}[0-9]{2}\-[01][0-9]\-[0-3][0-9][ T][0-2][0-9]:[0-5][0-9]:*[0-9]*\.*[0-9]*Z*$/.test(value) ||
          /^[1920]{2}[0-9]{2}\-[01][0-9]\-[0-3][0-9]$/.test(value)
        ) {
          return new Date(value);
        }
      } else if (value !== null && typeof value == "object") {
        try {
          const record = value as Record<string, unknown>;
          for (const propertyName of Object.keys(record)) {
            record[propertyName] = this.parseLoop(record[propertyName]);
          }
        } catch (e) {
          console.error("SharepointChoiceUtils.parseLoop nested value error", e);
        }
      }
    } catch (e) {
      // silently continue
    }
    return value;
  }

  /**
   * Resolves a configured API mapping and delegates to {@link callApi} with
   * the mapped authentication scope and environment URL. In `LOCAL`, or when
   * no environment URL is configured, it targets the configured localhost port.
   *
   * @param serverRelativeEndPoint Endpoint path used to select the API mapping.
   * @param tokenRole Role appended to the mapped API token for the scope.
   * @param httpMethod HTTP method (defaults to `GET`).
   * @param jsonPostData Optional request body, JSON-serialized by `callApi`.
   * @param dataType Response format, forwarded to `callApi`.
   * @param environment API configuration environment (defaults to the app release).
   * @param signal Optional abort signal for authentication or the fetch request.
   * @returns Parsed response, or `null` for a no-content response or login-only call.
   */
  public async msalApi<TResponse = unknown>(
    serverRelativeEndPoint: string,
    tokenRole: string,
    httpMethod: string = "GET",
    jsonPostData: unknown = null,
    dataType: string = "json",
    environment: string = App.Release,
    signal?: AbortSignal,
  ): Promise<TResponse | null> {
    // use mappings to determine the api to call
    const endpoint = serverRelativeEndPoint.replace(/^\//, "");
    const api = (App.ApiMap || {})[endpoint.split("/")[0]!.toLowerCase()];
    const apiServer = api?.server;
    const configuredClientId = api?.[environment];
    const fallbackClientId = api?.["DEV"];
    const clientId =
      typeof configuredClientId === "string" && configuredClientId
        ? configuredClientId
        : typeof fallbackClientId === "string" && fallbackClientId
          ? fallbackClientId
          : undefined;
    const apiToken = apiServer
      ? (App.ApiToken[apiServer]?.[environment] ?? App.ApiToken[apiServer]?.["DEV"] ?? "")
      : "";
    const apiBaseUrl = apiServer ? App.ApiServers[apiServer]?.[environment] : undefined;

    return (await this.callApi(
      App.Tenancy,
      clientId,
      `${apiToken}${api?.name}/${tokenRole}`,
      endpoint.split("/").length == 1
        ? undefined
        : environment == "LOCAL" || !apiBaseUrl
          ? `https://localhost:${api?.port || 44301}/${endpoint}`
          : `${apiBaseUrl}/${endpoint}`,
      httpMethod,
      jsonPostData,
      dataType,
      false,
      signal,
    )) as TResponse | null;
  }

  /**
   * Acquires a token and makes an authenticated request, or performs sign-in
   * without a fetch when `apiUrl` is omitted. JSON responses remain `unknown`
   * because endpoint schemas are not validated here. Non-success HTTP responses
   * and request failures reject with a {@link SharepointChoiceRequestError} whose
   * `requestContext` holds the method, URL, status, and exact body sent; abort
   * errors are propagated directly.
   *
   * @param tenancyOnMicrosoft Tenant name, defaulting to the app tenancy.
   * @param clientId Application ID, defaulting to the configured Graph client.
   * @param permissionScope OAuth scope; inferred from the endpoint when omitted.
   * @param apiUrl Request URL; omit to acquire a token without making a request.
   * @param httpMethod HTTP method, defaulting to `GET`.
   * @param jsonPostData Optional body, JSON-serialized when truthy.
   * @param dataType Response handling mode: `json`, `text`, `buffer`, `none`, or a MIME type.
   * @param suppressAlert Suppresses sign-in and request alerts when `true`.
   * @param signal Optional abort signal.
   * @returns Response data for the selected mode, or `null` for HTTP 204/login-only.
   */
  public callApi(
    tenancyOnMicrosoft?: string,
    clientId?: string,
    permissionScope?: string,
    apiUrl?: string,
    httpMethod?: string,
    jsonPostData?: unknown,
    dataType?: "json",
    suppressAlert?: boolean,
    signal?: AbortSignal,
  ): Promise<unknown | null>;

  /** Calls the API and reads a text response. */
  public callApi(
    tenancyOnMicrosoft: string | undefined,
    clientId: string | undefined,
    permissionScope: string | undefined,
    apiUrl: string | undefined,
    httpMethod: string | undefined,
    jsonPostData: unknown,
    dataType: "text",
    suppressAlert?: boolean,
    signal?: AbortSignal,
  ): Promise<string | null>;

  /** Calls the API and reads an `ArrayBuffer` response. */
  public callApi(
    tenancyOnMicrosoft: string | undefined,
    clientId: string | undefined,
    permissionScope: string | undefined,
    apiUrl: string | undefined,
    httpMethod: string | undefined,
    jsonPostData: unknown,
    dataType: "buffer",
    suppressAlert?: boolean,
    signal?: AbortSignal,
  ): Promise<ArrayBuffer | null>;

  /** Calls the API and returns the raw `Response` without consuming its body. */
  public callApi(
    tenancyOnMicrosoft: string | undefined,
    clientId: string | undefined,
    permissionScope: string | undefined,
    apiUrl: string | undefined,
    httpMethod: string | undefined,
    jsonPostData: unknown,
    dataType: "none",
    suppressAlert?: boolean,
    signal?: AbortSignal,
  ): Promise<Response | null>;

  /** Calls the API with a custom response format; unrecognized formats produce a `Blob`. */
  public callApi(
    tenancyOnMicrosoft: string | undefined,
    clientId: string | undefined,
    permissionScope: string | undefined,
    apiUrl: string | undefined,
    httpMethod: string | undefined,
    jsonPostData: unknown,
    dataType: string,
    suppressAlert?: boolean,
    signal?: AbortSignal,
  ): Promise<unknown>;

  /**
   * Initializes or reuses the configured MSAL client, obtains a token, and
   * optionally fetches the requested endpoint. For response modes other than
   * `json`, `text`, `buffer`, and `none`, returns a `Blob` using the mode as MIME
   * type. Failed token acquisition may show an alert and rejects.
   */
  public async callApi(
    tenancyOnMicrosoft?: string,
    clientId?: string,
    permissionScope?: string,
    apiUrl?: string,
    httpMethod?: string,
    jsonPostData?: unknown,
    dataType: string = "json",
    suppressAlert = false,
    signal?: AbortSignal,
  ): Promise<unknown> {
    signal?.throwIfAborted();
    const office = (window as SharePointChoiceWindow).Office;
    const isNestedAppAuthSupported = !!office?.context?.requirements?.isSetSupported?.("NestedAppAuth", "1.1");

    const msalOptions = {
      auth: {
        clientId: clientId || App.GraphClient,
        authority: `https://login.microsoftonline.com/${tenancyOnMicrosoft || App.Tenancy}.onmicrosoft.com`,
        redirectUri: this.context?.replace(/\/$/, ""),
      },
      cache: {
        cacheLocation: "localStorage",
        cacheRetentionDays: 1,
      },
      system: {
        allowRedirectInIframe: true,
        iframeBridgeTimeout: 45000, // this needs to load the sp page so will be slower in bridge mode
        popupBridgeTimeout: 180000, // this needs to allow for user interaction in some cases
        redirectNavigationTimeout: 240000, // this needs to allow for user interaction in some cases
      },
    };

    const applicationKey = JSON.stringify({
      clientId: msalOptions.auth.clientId,
      authority: msalOptions.auth.authority,
      redirectUri: msalOptions.auth.redirectUri,
      isNestedAppAuthSupported,
    });
    let msalApplicationPromise = SharepointChoiceUtils.msalApplications.get(applicationKey);
    if (!msalApplicationPromise) {
      msalApplicationPromise = (async () => {
        const application = isNestedAppAuthSupported
          ? await createNestablePublicClientApplication(msalOptions)
          : new PublicClientApplication(msalOptions);

        if (!isNestedAppAuthSupported) {
          await application.initialize();
          // Completing any pending redirect flow clears stale temporary auth state.
          try {
            await application.handleRedirectPromise();
          } catch (e) {
            // await may have nothing to do
            console.error("SharepointChoiceUtils.callApi handleRedirectPromise error", e);
          }
        }

        return application;
      })();
      SharepointChoiceUtils.msalApplications.set(applicationKey, msalApplicationPromise);
    }

    let msalApplication: IPublicClientApplication;
    try {
      msalApplication = await msalApplicationPromise;
    } catch (error) {
      if (SharepointChoiceUtils.msalApplications.get(applicationKey) === msalApplicationPromise)
        SharepointChoiceUtils.msalApplications.delete(applicationKey);
      throw error;
    }

    let tokenResponse: AuthenticationResult;

    // permission settings
    const tokenRequest = {
      scopes: permissionScope
        ? [permissionScope]
        : apiUrl?.includes("/messages/") || apiUrl?.includes("/attachments/") || apiUrl?.includes("/mailfolders/")
          ? ["Mail.Read", "Mail.Read.Shared"]
          : ["User.Read"],
      account: msalApplication.getAllAccounts()[0],
    };

    // attempt to get token or login and get token
    try {
      tokenResponse = await msalApplication.acquireTokenSilent(tokenRequest);
    } catch (e) {
      try {
        if (isNestedAppAuthSupported) {
          tokenResponse = await msalApplication.acquireTokenPopup({ scopes: tokenRequest.scopes });
          tokenRequest.account = tokenResponse.account || msalApplication.getAllAccounts()[0];
          if (!tokenResponse.accessToken && tokenRequest.account) {
            tokenResponse = await msalApplication.acquireTokenSilent(tokenRequest);
          }
        } else {
          const loginResult = await msalApplication.loginPopup(tokenRequest);
          tokenRequest.account = loginResult.account || msalApplication.getAllAccounts()[0];
          tokenResponse = await msalApplication.acquireTokenSilent(tokenRequest);
        }
      } catch (inner) {
        if (this.isMsalInteractionInProgress(inner)) {
          const staleKeys = this.getMsalInteractionKeys();
          // Intentionally aggressive recovery: remove stale interaction state before asking the user to retry.
          this.clearMsalInteractionState();
          if (!suppressAlert) alert(MapErrors(inner, "Error logging in:"));
          throw new Error(
            `MSAL interaction_in_progress detected. Cleared stale keys (${staleKeys.length}${staleKeys.length > 0 ? `: ${staleKeys.join(", ")}` : ""})`,
          );
        }

        if (!suppressAlert) alert(MapErrors(inner, "Error logging in:"));
        throw new Error(
          `Exception acquiring token silently or via popup for tenant ${tenancyOnMicrosoft || App.Tenancy} with error ${MapErrors(inner)}`,
        );
      }
    }

    // if no url, login only, then return
    if (!apiUrl) return null;

    // query api
    signal?.throwIfAborted();
    const method = httpMethod || "GET";
    const body = jsonPostData ? (JSON.stringify(jsonPostData) ?? null) : null;
    let response: Response | undefined;
    try {
      response = await fetch(apiUrl, {
        method,
        headers: {
          Authorization: `Bearer ${tokenResponse.accessToken}`,
          "Content-Type": dataType == "json" ? "application/json" : "",
        },
        body,
        signal,
      });

      // return formatted data for 2xx, 4xx and 5xx will not return
      if (response.status == 204) return null;
      if (response.status < 200 || response.status > 299)
        throw new Error(`Exception getting API data with status ${response.status} for ${apiUrl}.`);

      if (dataType == "json") {
        // Endpoint response schemas vary; keep JSON unknown until the consuming feature validates it.
        const responseData: unknown = await response.json();
        return responseData;
      }
      if (dataType == "text") return await response.text();
      if (dataType == "buffer") return await response.arrayBuffer();
      if (dataType && dataType != "none") return new Blob([await response.arrayBuffer()], { type: dataType });

      return response;
    } catch (e) {
      if (signal?.aborted) throw e;
      throw attachRequestContext(
        new Error(
          `Exception getting API data with status ${response?.status ?? "no response"} response ${MapErrors(e)} and body ${response && typeof response.text === "function" ? await response.text().catch(() => "<unreadable body>") : (response?.body ?? "")}`,
        ),
        { method, target: apiUrl, payload: body, ...(response ? { status: response.status } : {}) },
      );
    }
  }

  /** Identifies MSAL errors indicating another interactive authentication flow is active. */
  private isMsalInteractionInProgress(error: unknown): boolean {
    const errorRecord = typeof error === "object" && error !== null ? (error as Record<string, unknown>) : undefined;
    const code = String(errorRecord?.["errorCode"] || errorRecord?.["code"] || "").toLowerCase();
    const message = String(errorRecord?.["errorMessage"] || errorRecord?.["message"] || error || "").toLowerCase();
    return code.includes("interaction_in_progress") || message.includes("interaction_in_progress");
  }

  /** Lists matching MSAL interaction-related keys in session and local storage. */
  private getMsalInteractionKeys(): string[] {
    const keys: string[] = [];
    const collect = (storage?: Storage) => {
      if (!storage) return;
      for (let storageIndex = 0; storageIndex < storage.length; storageIndex++) {
        const key = storage.key(storageIndex);
        if (!key) continue;
        if (/^msal\./i.test(key) && /interaction|request|urlhash|state|nonce/i.test(key)) keys.push(key);
      }
    };

    try {
      collect(window.sessionStorage);
    } catch (e) {
      // no cleanup here needed
      console.error("SharepointChoiceUtils.getMsalInteractionKeys sessionStorage access error", e);
    }
    try {
      collect(window.localStorage);
    } catch (e) {
      // no cleanup here needed
      console.error("SharepointChoiceUtils.getMsalInteractionKeys localStorage access error", e);
    }

    return keys.filter((k, i, a) => a.indexOf(k) === i);
  }

  /** Removes MSAL interaction-related keys from session and local storage when accessible. */
  private clearMsalInteractionState(): void {
    const clear = (storage?: Storage) => {
      if (!storage) return;

      const remove: string[] = [];
      for (let storageIndex = 0; storageIndex < storage.length; storageIndex++) {
        const key = storage.key(storageIndex);
        if (!key) continue;
        if (/^msal\./i.test(key) && /interaction|request|urlhash|state|nonce/i.test(key)) remove.push(key);
      }

      remove.forEach((key) => storage.removeItem(key));
    };

    try {
      clear(window.sessionStorage);
    } catch (e) {
      // no cleanup here needed
      console.error("SharepointChoiceUtils.clearMsalInteractionState sessionStorage access error", e);
    }
    try {
      clear(window.localStorage);
    } catch (e) {
      // no cleanup here needed
      console.error("SharepointChoiceUtils.clearMsalInteractionState localStorage access error", e);
    }
  }

  /**
   * Converts form values to SharePoint update values in place, removing
   * unchanged/internal fields and serializing dates, arrays, and complex values.
   *
   * @param saveData Mutable data object to prepare for a SharePoint write.
   * @param unchangedData Optional original values used to omit unchanged fields.
   */
  private cleanSaveKeys(saveData: SharepointChoiceForm, unchangedData?: SharepointChoiceForm): void {
    const originalData = unchangedData ?? {};

    // mutate the save object directly
    this.removeAngularHashKeys(saveData);
    delete saveData["Id"];
    delete saveData["ID"];
    delete saveData["Attachments"];

    for (const fieldName of Object.keys(saveData)) {
      if (saveData[fieldName] === "") saveData[fieldName] = null;

      // Remove unchanged fields only when the original snapshot contains that field.
      if (
        unchangedData &&
        Object.prototype.hasOwnProperty.call(originalData, fieldName) &&
        (this.sameSharePointFieldValue(originalData[fieldName], saveData[fieldName]) ||
          (this.isSharePointCollection(originalData[fieldName]) &&
            originalData[fieldName]["results"].length === 0 &&
            (saveData[fieldName] === null || this.isSharePointCollectionWithNullResults(saveData[fieldName]))))
      ) {
        delete saveData[fieldName];
        continue;
      }

      if (saveData[fieldName] === undefined) {
        delete saveData[fieldName];
        continue;
      }

      // Keep fields becoming blank when the original value was populated.
      if (saveData[fieldName] === null) continue;

      const fieldValue = saveData[fieldName];
      if (fieldValue === null || fieldValue === undefined) continue;

      // convert dates
      if (fieldValue instanceof Date) {
        saveData[fieldName] = fieldValue.toJSON();
        if (saveData[fieldName] == "Invalid Date") saveData[fieldName] = null;

        if (saveData[fieldName] == null && this.originalFieldWasBlank(unchangedData, fieldName))
          delete saveData[fieldName];
        continue;
      }

      if (Array.isArray(fieldValue)) {
        saveData[fieldName] = JSON.stringify(fieldValue);
        continue;
      }

      if (!isRecord(fieldValue)) continue;

      // if Url
      if (
        Object.prototype.hasOwnProperty.call(fieldValue, "Url") ||
        Object.prototype.hasOwnProperty.call(fieldValue, "Description")
      ) {
        if (!fieldValue["Description"]) fieldValue["Description"] = fieldValue["Url"];
        if (!fieldValue["Url"]) saveData[fieldName] = null;

        if (saveData[fieldName] == null && this.originalFieldWasBlank(unchangedData, fieldName))
          delete saveData[fieldName];
        continue;
      }

      // if Geolocation
      if (
        Object.prototype.hasOwnProperty.call(fieldValue, "Latitude") ||
        Object.prototype.hasOwnProperty.call(fieldValue, "Longitude")
      ) {
        const parseCoordinate = (coordinate: unknown): number | null => {
          if (coordinate === "" || coordinate === undefined || coordinate === null) return null;
          const parsed = typeof coordinate === "number" ? coordinate : Number.parseFloat(String(coordinate));
          return Number.isFinite(parsed) ? parsed : null;
        };
        const latitude = parseCoordinate(fieldValue["Latitude"]);
        const longitude = parseCoordinate(fieldValue["Longitude"]);

        if (latitude === null || longitude === null) saveData[fieldName] = null;
        else saveData[fieldName] = { Latitude: latitude, Longitude: longitude };

        if (saveData[fieldName] == null && this.originalFieldWasBlank(unchangedData, fieldName))
          delete saveData[fieldName];
        continue;
      }

      // convert back to direct array and ensure no nulls selected, should never occur but does on some browsers? and deduplicate data
      if (this.isSharePointCollection(fieldValue)) {
        const results = fieldValue["results"];
        const selectedValues = results.filter(
          (selectedValue): selectedValue is string | number =>
            !!selectedValue && (typeof selectedValue === "string" || typeof selectedValue === "number"),
        );
        const uniqueValues = [...new Set(selectedValues)];
        saveData[fieldName] = uniqueValues;

        if (uniqueValues.length === 0 && this.originalFieldWasBlank(unchangedData, fieldName))
          delete saveData[fieldName];
        continue;
      }

      // convert JSON
      saveData[fieldName] = JSON.stringify(saveData[fieldName]);
      continue;
    }
  }

  /** Removes AngularJS repeat-tracking keys from nested values before serialization. */
  private removeAngularHashKeys(value: unknown): void {
    if (Array.isArray(value)) {
      value.forEach((item) => this.removeAngularHashKeys(item));
      return;
    }

    if (!isRecord(value)) return;
    delete value["$$hashKey"];
    Object.values(value).forEach((item) => this.removeAngularHashKeys(item));
  }

  /** Identifies the typed SharePoint collection wrapper used for multi-value fields, most but not all include __metadata. */
  private isSharePointCollection(value: unknown): value is Record<string, unknown> & { results: unknown[] } {
    if (!isRecord(value) || !Array.isArray(value["results"])) return false;

    const metadata = value["__metadata"];
    const metadataType = isRecord(metadata) ? metadata["type"] : undefined;
    return (
      (metadataType === undefined ||
        metadataType === "Collection(Edm.String)" ||
        metadataType === "Collection(Edm.Int32)") &&
      Object.keys(value).every((key) => key === "results" || key === "__metadata" || key === "$$hashKey")
    );
  }

  /** Identifies an empty-result collection value, which is blank only when the original was a collection. */
  private isSharePointCollectionWithNullResults(value: unknown): boolean {
    if (!isRecord(value) || value["results"] !== null) return false;

    const metadata = value["__metadata"];
    const metadataType = isRecord(metadata) ? metadata["type"] : undefined;
    return (
      (metadataType === undefined ||
        metadataType === "Collection(Edm.String)" ||
        metadataType === "Collection(Edm.Int32)") &&
      Object.keys(value).every((key) => key === "results" || key === "__metadata" || key === "$$hashKey")
    );
  }

  /** Treats null, undefined, and empty text as equivalent for a loaded SharePoint field. */
  private sameSharePointFieldValue(left: unknown, right: unknown): boolean {
    const isBlank = (value: unknown) => value === null || value === undefined || value === "";
    if (isBlank(left) || isBlank(right)) return isBlank(left) && isBlank(right);
    return this.sameValue(left, right);
  }

  /** Returns whether the original snapshot explicitly contains a blank field value. */
  private originalFieldWasBlank(originalData: SharepointChoiceForm | undefined, fieldName: string): boolean {
    return (
      !!originalData &&
      Object.prototype.hasOwnProperty.call(originalData, fieldName) &&
      this.sameSharePointFieldValue(originalData[fieldName], null)
    );
  }

  /** Compares JSON-shaped values independent of object key order and collection metadata. */
  private sameValue(left: unknown, right: unknown): boolean {
    if (left instanceof Date) left = left.toJSON();
    if (right instanceof Date) right = right.toJSON();
    if (this.isSharePointCollection(left)) left = left["results"];
    if (this.isSharePointCollection(right)) right = right["results"];
    if (left === right) return true;
    if (left === null || right === null || typeof left !== "object" || typeof right !== "object") return false;

    if (Array.isArray(left) || Array.isArray(right)) {
      return (
        Array.isArray(left) &&
        Array.isArray(right) &&
        left.length === right.length &&
        left.every((value, index) => this.sameValue(value, right[index]))
      );
    }
    if (!isRecord(left) || !isRecord(right)) return false;

    const leftKeys = Object.keys(left)
      .filter((key) => key !== "$$hashKey")
      .sort();
    const rightKeys = Object.keys(right)
      .filter((key) => key !== "$$hashKey")
      .sort();
    return (
      leftKeys.length === rightKeys.length &&
      leftKeys.every((key, index) => key === rightKeys[index] && this.sameValue(left[key], right[key]))
    );
  }

  /** Returns whether the item contains any property other than the `Id` field. */
  private hasData(itemData: SharepointChoiceForm): boolean {
    for (const fieldName in itemData) if (fieldName != "Id") return true;

    return false;
  }

  /** Converts an absolute or encoded path to a decoded path without a trailing slash. */
  private normalizePath(path: string): string {
    if (!path) return "";
    const protocolSeparatorIndex = path.indexOf("://");
    if (protocolSeparatorIndex >= 0) path = path.substring(path.indexOf("/", protocolSeparatorIndex + 4));
    return decodeURIComponent(path).replace(/\/$/, "");
  }

  /**
   * Extracts supported base64 raster images from rich-text fields, replacing
   * them with temporary placeholders and omitting images over the configured
   * size limit. Mutates `save` for fields without extracted images.
   *
   * @param save Mutable form data to scan.
   * @returns Upload payloads, placeholder HTML, and the number of oversized images.
   * @throws Error if valid-looking base64 image data cannot be decoded.
   */
  private extractInlineImages(save: SharepointChoiceForm): InlineImageExtraction {
    const uploads: InlineImageUpload[] = [];
    const htmlByField = new Map<string, string>();
    let oversizedCount = 0;

    for (const [field, value] of Object.entries(save)) {
      if (typeof value !== "string" || !/<img\b/i.test(value)) continue;

      const fieldUploadCount = uploads.length;
      const html = value.replace(/<img\b[^>]*>/gi, (imageTag) => {
        const source = /\bsrc\s*=\s*(["'])(data:image\/[^"']+)\1/i.exec(imageTag);
        if (!source) return imageTag;

        const data = /^data:(image\/[a-z0-9.+-]+);base64,([a-z0-9+/]*={0,2})$/i.exec(source[2]!);
        if (!data || data[1]!.toLowerCase() === "image/svg+xml") return imageTag;

        const mimeType = data[1]!.toLowerCase();
        const base64 = data[2]!;
        const padding = base64.endsWith("==") ? 2 : base64.endsWith("=") ? 1 : 0;
        const byteLength = Math.floor((base64.length * 3) / 4) - padding;
        if (byteLength > MAX_PASTED_IMAGE_SIZE_BYTES) {
          oversizedCount++;
          return "";
        }

        let binary: string;
        try {
          binary = atob(base64);
        } catch {
          throw new Error(`Unable to decode pasted image data in field ${field}.`);
        }
        const bytes = new Uint8Array(binary.length);
        for (let index = 0; index < binary.length; index++) bytes[index] = binary.charCodeAt(index);

        const extension =
          mimeType === "image/jpeg"
            ? "jpg"
            : mimeType
                .substring("image/".length)
                .split("+")[0]!
                .replace(/[^a-z0-9]/g, "") || "img";
        const placeholder = `sharepoint-choice-inline-image-${crypto.randomUUID()}`;
        uploads.push({
          field,
          fileName: `pasted-image-${crypto.randomUUID()}.${extension}`,
          data: bytes.buffer,
          placeholder,
        });

        return imageTag.replace(source[0], `src="${placeholder}"`);
      });

      if (uploads.length > fieldUploadCount) {
        htmlByField.set(field, html);
        delete save[field];
      } else if (html !== value) {
        save[field] = html;
      }
    }

    return { uploads, htmlByField, oversizedCount };
  }

  /** Escapes a URL for insertion into a double-quoted HTML attribute. */
  private escapeHtmlAttribute(value: string): string {
    return value.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }

  /**
   * Creates or updates a list item, then processes its attachment changes and
   * pasted rich-text images. The supplied form object receives the resulting
   * item ID and attachment status updates; image uploads are limited by the
   * configured pasted-image size. Attachment failures are accumulated and
   * thrown after processing, while item and rich-text update failures reject.
   *
   * @param formDataIncIdToUpdate Form data to save; its `Id` and attachment state may be updated.
   * @param uneditedDataToBuildPatch Original form data used to avoid unchanged-field writes.
   * @param listTitle SharePoint list title.
   * @param suppressAlert Suppresses user-facing alerts when `true`.
   * @returns The saved SharePoint item ID.
   * @throws Rethrows save/update errors (with a `requestContext` holding the cleaned
   * payload sent to SharePoint) or an aggregated attachment error with request contexts.
   */
  public async save(
    formDataIncIdToUpdate: SharepointChoiceForm,
    uneditedDataToBuildPatch: SharepointChoiceForm,
    listTitle: string,
    suppressAlert = false,
  ): Promise<number> {
    const saveData = JSON.parse(JSON.stringify(formDataIncIdToUpdate)) as SharepointChoiceForm;
    const initialItemId = saveData["Id"];
    let itemId: number | undefined = undefined;
    if (typeof initialItemId === "number") itemId = initialItemId;
    else if (typeof initialItemId === "string" && initialItemId.trim()) {
      const parsedItemId = Number(initialItemId);
      if (Number.isFinite(parsedItemId)) itemId = parsedItemId;
    }
    let inlineImages: InlineImageExtraction;

    try {
      inlineImages = this.extractInlineImages(saveData);
      if (inlineImages.oversizedCount && !suppressAlert) {
        alert(
          `${inlineImages.oversizedCount === 1 ? "A pasted image was" : `${inlineImages.oversizedCount} pasted images were`} skipped because each image must be ${MAX_PASTED_IMAGE_SIZE_MB} MB or smaller.`,
        );
      }

      this.cleanSaveKeys(saveData, uneditedDataToBuildPatch);

      // save/update the item
      if (!itemId) {
        const createdItem = await this.sp.web.lists.getByTitle(listTitle).items.add(saveData);
        itemId = createdItem.Id;
        formDataIncIdToUpdate["Id"] = itemId;
      } else if (this.hasData(saveData)) {
        await this.sp.web.lists.getByTitle(listTitle).items.getById(itemId).update(saveData);
      }
    } catch (e) {
      if (!suppressAlert) alert(MapErrors(e, "Error saving item:"));
      throw attachRequestContext(e, {
        method: itemId ? "update" : "add",
        target: `list '${listTitle}'${itemId ? ` item ${itemId}` : ""}`,
        payload: saveData,
      });
    }

    const errors: string[] = [];
    const requestContexts: SharepointChoiceRequestContext[] = [];
    // process attachments as deletes then uploads
    if (
      itemId &&
      formDataIncIdToUpdate.Attachments &&
      formDataIncIdToUpdate.Attachments.results &&
      formDataIncIdToUpdate.Attachments.results.length > 0
    ) {
      const attachmentNamesToDelete = formDataIncIdToUpdate.Attachments.results
        .filter((attachment: SharepointChoiceAttachment) => attachment.Deleted)
        .map((attachment: SharepointChoiceAttachment) => attachment.FileName);

      for (const attachmentName of attachmentNamesToDelete)
        try {
          await this.sp.web.lists
            .getByTitle(listTitle)
            .items.getById(itemId)
            .attachmentFiles.getByName(attachmentName)
            .delete();
        } catch (e) {
          requestContexts.push({
            method: "delete attachment",
            target: `list '${listTitle}' item ${itemId} attachment '${attachmentName}'`,
            payload: null,
          });
          errors.push(
            `Error deleting attachment ${attachmentName} for item ${itemId} in list ${listTitle} with error ${MapErrors(e)}`,
          );
        }

      const attachmentsToAdd = formDataIncIdToUpdate.Attachments.results.filter(
        (attachment: SharepointChoiceAttachment) => !attachment.Deleted && !attachment.ServerRelativeUrl,
      );

      for (const attachment of attachmentsToAdd) {
        let operation = "add attachment";
        try {
          const itemAttachments = this.sp.web.lists.getByTitle(listTitle).items.getById(itemId).attachmentFiles;
          if (!attachment.Uploaded) {
            if (attachment.Data == undefined) continue;
            await itemAttachments.add(attachment.FileName, attachment.Data);
            attachment.Uploaded = true;
            delete attachment.Data;
          }

          operation = "resolve attachment URL";
          const uploadedFile = await itemAttachments.getByName(attachment.FileName)();
          if (typeof uploadedFile.ServerRelativeUrl !== "string" || !uploadedFile.ServerRelativeUrl)
            throw new Error(`SharePoint did not return a URL for attachment ${attachment.FileName}.`);

          attachment.ServerRelativeUrl = uploadedFile.ServerRelativeUrl;
          attachment.TimeCreated = new Date();
          delete attachment.UploadError;
        } catch (e) {
          const reason = MapErrors(e);
          const { Data: _fileData, ...safeAttachment } = attachment;
          requestContexts.push({
            method: operation,
            target: `list '${listTitle}' item ${itemId} attachment '${attachment.FileName}'`,
            payload: safeAttachment,
          });
          attachment.UploadError = reason.length > 120 ? `${reason.substring(0, 117)}...` : reason;
          errors.push(
            `Error adding attachment ${attachment.FileName} for item ${itemId} in list ${listTitle} with error ${reason}`,
          );
        }
      }
    }

    const imageErrors: string[] = [];
    const imageRequestContexts: SharepointChoiceRequestContext[] = [];
    const imageHtmlByField = new Map(inlineImages.htmlByField);
    for (const image of inlineImages.uploads) {
      try {
        if (!itemId) throw new Error("Cannot upload pasted images without a saved list item.");

        const added = await this.sp.web.lists
          .getByTitle(listTitle)
          .items.getById(itemId)
          .attachmentFiles.add(image.fileName, image.data);
        const serverRelativeUrl = (await added.file()).ServerRelativeUrl;
        if (!serverRelativeUrl) throw new Error(`SharePoint did not return a URL for ${image.fileName}.`);

        const html = imageHtmlByField.get(image.field);
        if (html === undefined) throw new Error(`Unable to locate the rich-text content for ${image.field}.`);
        imageHtmlByField.set(image.field, html.replace(image.placeholder, this.escapeHtmlAttribute(serverRelativeUrl)));
      } catch (e) {
        imageRequestContexts.push({
          method: "add pasted image attachment",
          target: `list '${listTitle}' item ${itemId} attachment '${image.fileName}'`,
          payload: { FileName: image.fileName, Field: image.field },
        });
        imageErrors.push(
          `Error adding pasted image ${image.fileName} for item ${itemId} in list ${listTitle} with error ${MapErrors(e)}`,
        );
      }
    }

    if (inlineImages.uploads.length > 0 && imageErrors.length === 0) {
      const imageFieldValues: SharepointChoiceForm = {};
      for (const [field, html] of imageHtmlByField) imageFieldValues[field] = html;
      try {
        if (itemId === undefined) throw new Error("Cannot save pasted image links without a saved list item.");
        await this.sp.web.lists.getByTitle(listTitle).items.getById(itemId).update(imageFieldValues);
      } catch (e) {
        if (!suppressAlert) alert(MapErrors(e, "Error saving pasted image links:"));
        throw attachRequestContext(e, {
          method: "update",
          target: `list '${listTitle}' item ${itemId}`,
          payload: imageFieldValues,
        });
      }
    }
    errors.push(...imageErrors);
    requestContexts.push(...imageRequestContexts);

    if (errors.length > 0) {
      const errorMessages = errors.join("\n");
      if (!suppressAlert) alert(`Error saving attachments:\n\n${errorMessages}`);
      throw attachRequestContext(new Error(errorMessages), {
        method: "multiple attachment operations",
        target: `list '${listTitle}' item ${itemId ?? "unknown"}`,
        payload: null,
        requests: requestContexts,
      });
    }

    if (itemId === undefined) throw new Error(`Unable to determine item id for list ${listTitle}`);
    return itemId;
  }

  /**
   * Saves or updates an item associated with a folder path, then applies the
   * remaining field values through {@link save} and returns the item's current
   * server-relative path. If SharePoint reports an existing item and a leaf
   * name is supplied, it looks up that item and continues the update.
   *
   * @param formDataIncIdToUpdate Form data; the item ID is written back when created or found.
   * @param uneditedDataToBuildPatch Original values used to construct the subsequent update.
   * @param listTitle SharePoint list title.
   * @param folderPath Folder path used by SharePoint's validate-and-update operation.
   * @param additionalProps Optional leaf name and object type for that operation.
   * @param suppressAlert Suppresses alerts from delegated save operations.
   * @returns The saved item ID and normalized server-relative path.
   * @throws Rethrows SharePoint errors or an error when the item ID cannot be determined.
   */
  public async saveFolderListItem(
    formDataIncIdToUpdate: SharepointChoiceForm,
    uneditedDataToBuildPatch: SharepointChoiceForm,
    listTitle: string,
    folderPath: string,
    additionalProps?: { leafName?: string; objectType?: 0 | 1 | 2 },
    suppressAlert = false,
  ): Promise<{ id: number; folderPath: string }> {
    folderPath = this.normalizePath(folderPath);

    if (!formDataIncIdToUpdate["Id"]) {
      const folderItemData = JSON.parse(JSON.stringify(formDataIncIdToUpdate)) as SharepointChoiceForm;
      let simpleFieldUpdates: { FieldName: string; FieldValue: string }[] = [];

      try {
        this.cleanSaveKeys(folderItemData);

        // return the data in the format required for folder/child items
        simpleFieldUpdates = Object.keys(folderItemData)
          .map((fieldName) => {
            let fieldValue = folderItemData[fieldName];
            // exclude complex objects for 2nd update to catch
            if (typeof fieldValue == "object") return null;
            else if (typeof fieldValue == "string" && /^[1920]{2}[0-9]{2}\-[01][0-9]\-[0-3][0-9]/.test(fieldValue))
              return null;
            else if (fieldName.endsWith("Id")) return null;
            // define values as string required for the api
            else if (fieldValue === null) fieldValue = "";
            else if (typeof fieldValue == "boolean") fieldValue = fieldValue ? "1" : "0";
            else if (typeof fieldValue == "number") fieldValue = fieldValue.toString();
            else if (typeof fieldValue == "string") fieldValue = fieldValue.trim();
            if (typeof fieldValue !== "string") return null;
            return {
              FieldName: fieldName,
              FieldValue: fieldValue,
            };
          })
          .filter((item) => item !== undefined && item !== null);

        const validationResults = (await this.sp.web.lists
          .getByTitle(listTitle)
          .addValidateUpdateItemUsingPath(simpleFieldUpdates, folderPath, false, undefined, additionalProps)) as
          | ListItemValidationResult[]
          | ListItemValidationResponse;

        const fieldUpdateResults = Array.isArray(validationResults)
          ? validationResults
          : (validationResults as ListItemValidationResponse).value || [];
        let itemId = fieldUpdateResults.find((result) => result.ItemId)?.ItemId;

        if (!itemId) {
          const idFieldValue = fieldUpdateResults.find((result) => result.FieldName == "Id")?.FieldValue;
          if (idFieldValue !== undefined && idFieldValue !== "") itemId = parseInt(idFieldValue, 10);
        }

        formDataIncIdToUpdate["Id"] = itemId;
      } catch (e: unknown) {
        if (!(e instanceof Error ? e.message : String(e)).includes("already exists") || !additionalProps?.leafName) {
          if (!suppressAlert) alert(MapErrors(e, "Error saving folder:"));
          throw attachRequestContext(e, {
            method: "addValidateUpdateItemUsingPath",
            target: `list '${listTitle}' folder ${folderPath}`,
            payload: simpleFieldUpdates,
          });
        }

        const existingItemPath = `${folderPath}/${additionalProps.leafName}`;
        const existingItems = await this.sp.web.lists
          .getByTitle(listTitle)
          .items.filter(`FileRef eq '${existingItemPath.replace(/'/g, "''")}'`)
          .select("Id")
          .top(1)();

        formDataIncIdToUpdate["Id"] = existingItems[0]?.Id;
      }

      // purposly blank the unedited here so all fields are rewritten later
      uneditedDataToBuildPatch = {};
    }

    if (!formDataIncIdToUpdate["Id"]) {
      const error = new Error(`Unable to determine folder item id for list ${listTitle}`);
      console.error("SharepointChoiceUtils.saveFolderListItem missing item id", error);
      throw error;
    }
    const itemId = await this.save(formDataIncIdToUpdate, uneditedDataToBuildPatch, listTitle, suppressAlert);
    const savedItem = await this.sp.web.lists.getByTitle(listTitle).items.getById(itemId).select("FileRef")();

    return {
      id: itemId,
      folderPath: this.normalizePath(savedItem?.FileRef),
    };
  }

  /**
   * Reads a query-string parameter from the current page URL and decodes
   * percent escapes and `+` as spaces.
   *
   * @param parameterToReturn Parameter name to find.
   * @returns Decoded value, or `undefined` when no matching parameter exists.
   */
  public param(parameterToReturn: string): string | undefined {
    const parameterPattern = new RegExp(`[?&]${parameterToReturn}=([^&]+).*$`);
    const matchedParameter = document.location.search.match(parameterPattern);
    return !matchedParameter ? undefined : decodeURIComponent(matchedParameter[1]!).replace(/\+/g, " ");
  }

  /**
   * Ensures each folder segment from `start` onward exists, creating missing
   * segments recursively. SharePoint lookup failures also trigger an attempt
   * to create the current segment.
   *
   * @param path Absolute or server-relative folder path.
   * @param start Zero-based segment index at which folder creation begins.
   */
  public async ensurePath(path: string, start: number): Promise<void> {
    path = this.normalizePath(path);

    const currentFolderPath = path
      .split("/")
      .slice(0, start + 1)
      .join("/");
    const folderQuery = this.sp.web.getFolderByServerRelativePath(currentFolderPath);
    try {
      const folderInfo = await folderQuery();
      if (!folderInfo.Exists)
        await this.sp.web
          .getFolderByServerRelativePath(path.split("/").slice(0, start).join("/"))
          .addSubFolderUsingPath(path.split("/").slice(start)[0]!);
    } catch (e) {
      console.warn("SharepointChoiceUtils.ensurePath folder lookup failed; attempting to create it", e);
      await this.sp.web
        .getFolderByServerRelativePath(path.split("/").slice(0, start).join("/"))
        .addSubFolderUsingPath(path.split("/").slice(start)[0]!);
    }
    if (currentFolderPath != path) await this.ensurePath(path, start + 1);
  }

  /**
   * Gets the server-relative URL of a list's root folder.
   *
   * @param listTitle SharePoint list title.
   * @returns Root folder server-relative URL.
   */
  public async getRoot(listTitle: string): Promise<string> {
    const rootFolder = await this.sp.web.lists.getByTitle(listTitle).rootFolder();
    return rootFolder.ServerRelativeUrl;
  }

  /**
   * Lists files in a folder, ordered by creation time, and returns their
   * attachment-shaped metadata with cleaned list-item fields.
   *
   * @param path Base server-relative folder path.
   * @param additionalPath Optional subfolder appended to `path`.
   * @returns File information with current and cloned original field values.
   */
  public async getFiles(path: string, additionalPath: string | undefined): Promise<SharepointChoiceAttachment[]> {
    path = this.normalizePath(path);

    const folderFiles = await this.sp.web
      .getFolderByServerRelativePath(path + (additionalPath ? "/" + additionalPath : ""))
      .files.orderBy("TimeCreated")
      .expand("ListItemAllFields")();

    return await Promise.all(
      folderFiles.map(async (file) => {
        const expandedFile = file as typeof file & { ListItemAllFields: SharepointChoiceForm };
        const listItemAllFields = expandedFile.ListItemAllFields;
        await this.cleanLoadKeys(listItemAllFields);

        return {
          FileName: file.Name,
          TimeCreated: new Date(file.TimeCreated),
          ServerRelativeUrl: file.ServerRelativeUrl,
          ListItemAllFields: listItemAllFields,
          OldListItemAllFields: JSON.parse(JSON.stringify(listItemAllFields)),
        };
      }),
    );
  }

  /**
   * Moves a folder to a destination, creating its parent path first. SharePoint
   * is asked to keep both folders if the destination already exists and retain
   * editor/modified metadata.
   *
   * @param source Source folder path.
   * @param destination Destination folder path.
   * @returns The moved folder's decoded server-relative URL, or `null` when the
   * normalized source and destination are the same.
   */
  public async relocateFolder(source: string, destination: string): Promise<string | null> {
    // ensure these are server relative paths
    const destinationPath = this.normalizePath(destination);
    const sourcePath = this.normalizePath(source);

    // if the destination folder is the same as the current then return null
    if (sourcePath.toLowerCase().replace(/\/$/, "") == destinationPath.toLowerCase().replace(/\/$/, "")) return null;

    // move the files to the new folder by making the parent then moving the folder directly
    const parentPath = destinationPath.substring(0, destinationPath.lastIndexOf("/"));
    await this.ensurePath(parentPath, !this.context || this.context.length < 2 ? 2 : 4);

    // move files, keep both may result in a renamed folder if the destination already exists
    const movedFolder = await this.sp.web.getFolderByServerRelativePath(sourcePath).moveByPath(destinationPath, {
      KeepBoth: true,
      RetainEditorAndModifiedOnMove: true,
      ShouldBypassSharedLocks: true,
    });

    // return where its been moved
    return decodeURIComponent((await movedFolder()).ServerRelativeUrl || destination);
  }

  /**
   * Saves folder metadata and each supplied file's metadata, upload, or recycle
   * operation. Common metadata overrides matching per-file values. File errors
   * are collected so processing can continue, then reported together.
   *
   * @param path Base server-relative folder path.
   * @param additionalPath Optional subfolder whose metadata is also updated.
   * @param requestUrl Optional request link, stored in the `Request` metadata field.
   * @param attachments Mutable collection of file records to save or delete.
   * @param metadata Optional common metadata applied to folders and files.
   * @param suppressAlert Suppresses the aggregate error alert when `true`.
   * @throws An aggregated error with request contexts when folder or file operations fail.
   */
  public async saveFiles(
    path: string,
    additionalPath: string | undefined,
    requestUrl: { Url: string; Description: string } | undefined,
    attachments: { results: SharepointChoiceAttachment[] },
    metadata: SharepointChoiceForm | undefined,
    suppressAlert = false,
  ): Promise<void> {
    path = this.normalizePath(path);

    // Common metadata is intentionally applied after per-file values and overrides matching fields.
    const commonMetadata: SharepointChoiceForm = metadata
      ? (JSON.parse(JSON.stringify(metadata)) as SharepointChoiceForm)
      : {};
    if (requestUrl && requestUrl.Url) {
      if (!requestUrl.Description) requestUrl.Description = requestUrl.Url;
      commonMetadata["Request"] = requestUrl;
    }
    this.removeAngularHashKeys(commonMetadata);
    const hasCommonMetadata = Object.keys(commonMetadata).length > 0;

    const errors: string[] = [];
    const requestContexts: SharepointChoiceRequestContext[] = [];
    try {
      if (hasCommonMetadata && (metadata || requestUrl)) {
        const folderItem = await this.sp.web.getFolderByServerRelativePath(path).getItem();
        await folderItem.update(commonMetadata);
      }

      // subfolders for these
      if (hasCommonMetadata && additionalPath) {
        path += "/" + additionalPath;
        const additionalFolderItem = await this.sp.web.getFolderByServerRelativePath(path).getItem();
        await additionalFolderItem.update(commonMetadata);
      }
    } catch (e) {
      requestContexts.push({
        method: "update folder metadata",
        target: `folder '${path}'`,
        payload: commonMetadata,
      });
      errors.push("Error saving folder metadata " + MapErrors(e));
    }

    // process saves and deletes
    for (const file of attachments.results) {
      let operation = file.Deleted ? "recycle file" : file.Data ? "upload file" : "update file metadata";
      let target = file.ServerRelativeUrl || `${path}/${file.FileName}`;
      let payload: unknown = file.Deleted ? null : file.Data ? this.fileRequestMetadata(file) : file.ListItemAllFields;
      try {
        if (!file.ListItemAllFields) file.ListItemAllFields = {};

        // clone common metadata for files
        for (const fieldName of Object.keys(commonMetadata)) {
          file.ListItemAllFields[fieldName] = commonMetadata[fieldName];
        }

        // basic list item fields cleanup
        delete file.ListItemAllFields["$$hashKey"];
        delete file.ListItemAllFields["Id"];
        delete file.ListItemAllFields["ID"];

        this.cleanSaveKeys(file.ListItemAllFields, file.OldListItemAllFields);

        if (file.Deleted) {
          // file to delete
          operation = "recycle file";
          await this.sp.web.getFileByServerRelativePath(file.ServerRelativeUrl || path + "/" + file.FileName).recycle();
        } else if (file.Data) {
          // file to upload
          operation = "upload file";
          payload = this.fileRequestMetadata(file);
          const uploadedFile = await this.sp.web
            .getFolderByServerRelativePath(path)
            .files.addUsingPath(file.FileName, file.Data, {
              EnsureUniqueFileName: true,
            });
          // Record upload success before metadata updates so a retry never uploads the file again.
          file.TimeCreated = new Date();
          file.ServerRelativeUrl = uploadedFile.ServerRelativeUrl;
          delete file.Data;
          if (this.hasData(file.ListItemAllFields)) {
            operation = "update uploaded file metadata";
            target = uploadedFile.ServerRelativeUrl;
            payload = file.ListItemAllFields;
            const uploadedFileItem = await this.sp.web
              .getFileByServerRelativePath(uploadedFile.ServerRelativeUrl)
              .getItem();
            await uploadedFileItem.update(file.ListItemAllFields);
          }
        } else if (this.hasData(file.ListItemAllFields)) {
          // get current item and check for changes
          operation = "update file metadata";
          payload = file.ListItemAllFields;
          const existingFileItem = await this.sp.web
            .getFileByServerRelativePath(file.ServerRelativeUrl || path + "/" + file.FileName)
            .getItem();
          await existingFileItem.update(file.ListItemAllFields);
        }
        delete file.UploadError;
      } catch (e) {
        const reason = MapErrors(e);
        requestContexts.push({ method: operation, target, payload });
        file.UploadError = reason.length > 120 ? `${reason.substring(0, 117)}...` : reason;
        errors.push(`Error saving file ${file.FileName} in folder ${path} with error ${reason}`);
      }
    }

    if (errors.length > 0) {
      const errorMessages = errors.join("\n");
      if (!suppressAlert) alert(`Error saving file:\n\n${errorMessages}`);
      throw attachRequestContext(new Error(errorMessages), {
        method: "multiple file operations",
        target: path,
        payload: null,
        requests: requestContexts,
      });
    }
  }

  /** Returns file metadata safe to log; never includes the binary file body. */
  private fileRequestMetadata(file: SharepointChoiceAttachment): Record<string, unknown> {
    const { Data: _fileData, ...metadata } = file;
    return metadata;
  }
}
