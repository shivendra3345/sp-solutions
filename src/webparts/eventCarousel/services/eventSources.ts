import { WebPartContext } from "@microsoft/sp-webpart-base";
import { MSGraphClientV3 } from "@microsoft/sp-http";
import { SPFI } from "@pnp/sp";
import { Web, IWeb } from "@pnp/sp/webs";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";
import "@pnp/sp/security";
import { PermissionKind } from "@pnp/sp/security";
import { getSP } from "../../../services/pnpjsconfig";
import parseRecurrentEvent from "../../../services/parseRecurrentEvent";

// ---------------------------------------------------------------------------
// Event Carousel data sources.
//
// Every source (each SharePoint list, each Outlook group) loads on its own and
// reports its own status, so one broken or unpermitted source never hides the
// events from the others. With no configuration at all, the web part shows the
// events lists of the site it is added to.
// ---------------------------------------------------------------------------

/** SharePoint list template for events and calendar lists (classic and modern). */
const EVENTS_LIST_TEMPLATE = 106;

/** Fixed colour order for sources without a colour of their own. */
export const SOURCE_COLORS = ["#0F6CBD", "#7A3FD8", "#0E7A55", "#C2571A", "#B4009E", "#00838F", "#8A6100", "#C50F1F"];

/** Placeholder values that older versions of this web part saved by default. They point at another tenant. */
const LEGACY_PLACEHOLDER_GROUP_IDS = [
  "3f1a93ee-4a0e-4fd2-8029-72db27ef972b",
  "50330223-f5d8-4391-bb7e-65397ee5867e",
  "aa76fdef-d651-4b02-a4dc-d2ee67f17a76"
];
const LEGACY_PLACEHOLDER_HOST = "sitename.sharepoint.com";

export type EventSourceKind = "SharePoint" | "Outlook";

export interface ICarouselEvent {
  key: string;
  title: string;
  start: Date;
  end: Date;
  allDay: boolean;
  location: string;
  /** Raw HTML. Sanitise before rendering. */
  description: string;
  organizerName: string;
  organizerEmail: string;
  category: string;
  bannerUrl: string;
  /** Link that opens the event itself. */
  openUrl: string;
  sourceKind: EventSourceKind;
  sourceName: string;
  sourceUrl: string;
  color: string;
}

export interface ISourceStatus {
  kind: EventSourceKind;
  name: string;
  ok: boolean;
  count: number;
  message?: string;
}

export interface ISharePointCalendarRef {
  siteUrl: string;
  /** List ID or title. Empty means every events list on that site. */
  list?: string;
  label?: string;
}

export interface IOutlookGroupRef {
  id: string;
  label?: string;
  color?: string;
}

export interface IEventQuery {
  includeSiteEvents: boolean;
  extraCalendars: ISharePointCalendarRef[];
  showOutlookEvents: boolean;
  includeSiteGroup: boolean;
  outlookGroups: IOutlookGroupRef[];
  daysAhead: number;
  maxEvents: number;
}

export interface IEventLoadResult {
  events: ICarouselEvent[];
  statuses: ISourceStatus[];
  /** First events list on this site the user can add to; drives the "Add event" button. */
  addEventUrl: string;
  /** Default view of this site's first events list; the "See all" fallback. */
  siteEventsUrl: string;
}

// ---------------------------------------------------------------------------
// Configuration parsing (new line format, plus the JSON saved by older versions)
// ---------------------------------------------------------------------------

const GUID_RE = /^\{?[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\}?$/i;
const COLOR_RE = /^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i;

export const isGuid = (value: string): boolean => GUID_RE.test(String(value || "").trim());
const cleanGuid = (value: string): string => String(value || "").trim().replace(/[{}]/g, "").toLowerCase();

function splitLines(raw: string): string[][] {
  return String(raw || "")
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line && !line.startsWith("#") && !line.startsWith("//"))
    .map((line) => line.split("|").map((part) => part.trim()));
}

function tryParseJsonArray(raw: unknown): any[] | null {
  if (Array.isArray(raw)) return raw;
  const text = String(raw || "").trim();
  if (!text.startsWith("[")) return null;
  try {
    const parsed = JSON.parse(text);
    return Array.isArray(parsed) ? parsed : null;
  } catch {
    return null;
  }
}

/** Reads "site URL | list | label" lines, or the older JSON list format. Placeholder entries are dropped. */
export function parseSharePointCalendars(raw: unknown): ISharePointCalendarRef[] {
  const json = tryParseJsonArray(raw);
  const refs: ISharePointCalendarRef[] = json
    ? json.map((item: any) => ({ siteUrl: item?.siteUrl, list: item?.listId || item?.list, label: item?.siteName || item?.label }))
    : splitLines(String(raw || "")).map(([siteUrl, list, label]) => ({ siteUrl, list, label }));
  return refs
    .filter((ref) => !!ref.siteUrl && /^https:\/\//i.test(ref.siteUrl) && ref.siteUrl.toLowerCase().indexOf(LEGACY_PLACEHOLDER_HOST) === -1)
    .map((ref) => ({ siteUrl: ref.siteUrl.replace(/\/+$/, ""), list: (ref.list || "").trim(), label: (ref.label || "").trim() }));
}

/** Reads "group ID | label | colour" lines, or the older JSON list format. Placeholder groups are dropped. */
export function parseOutlookGroups(raw: unknown): IOutlookGroupRef[] {
  const json = tryParseJsonArray(raw);
  const refs: IOutlookGroupRef[] = json
    ? json.map((item: any) => ({ id: item?.id, label: item?.displayName || item?.label, color: item?.color }))
    : splitLines(String(raw || "")).map(([id, label, color]) => ({ id, label, color }));
  return refs
    .filter((ref) => isGuid(ref.id) && LEGACY_PLACEHOLDER_GROUP_IDS.indexOf(cleanGuid(ref.id)) === -1)
    .map((ref) => ({ id: cleanGuid(ref.id), label: (ref.label || "").trim(), color: COLOR_RE.test(ref.color || "") ? ref.color : "" }));
}

/** Lines that could not be read, for property pane validation messages. */
export function invalidCalendarLines(raw: string): string[] {
  return splitLines(raw)
    .filter(([siteUrl]) => !/^https:\/\/[^/]+/i.test(siteUrl || ""))
    .map((parts) => parts.join(" | "));
}

export function invalidGroupLines(raw: string): string[] {
  return splitLines(raw)
    .filter(([id]) => !isGuid(id || ""))
    .map((parts) => parts.join(" | "));
}

export const calendarsToLines = (refs: ISharePointCalendarRef[]): string =>
  refs.map((ref) => [ref.siteUrl, ref.list || "", ref.label || ""].join(" | ").replace(/( \| )+$/, "")).join("\n");

export const groupsToLines = (refs: IOutlookGroupRef[]): string =>
  refs.map((ref) => [ref.id, ref.label || "", ref.color || ""].join(" | ").replace(/( \| )+$/, "")).join("\n");

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function errorStatus(error: any): number {
  return Number(error?.status || error?.statusCode || error?.response?.status || 0);
}

function errorText(error: any): string {
  return String(error?.message || error?.body?.error?.message || error || "");
}

/** All-day dates are stored at midnight UTC; show them on the same calendar day wherever the reader is. */
function utcDateAsLocalDay(value: Date): Date {
  return new Date(value.getUTCFullYear(), value.getUTCMonth(), value.getUTCDate());
}

function siteTitleFromUrl(url: string): string {
  const parts = url.replace(/\/+$/, "").split("/");
  return decodeURIComponent(parts[parts.length - 1] || url);
}

interface ISettled<T> { ok: boolean; value?: T; error?: any; }

async function settle<T>(work: Promise<T>): Promise<ISettled<T>> {
  try {
    return { ok: true, value: await work };
  } catch (error) {
    return { ok: false, error };
  }
}

// ---------------------------------------------------------------------------
// SharePoint
// ---------------------------------------------------------------------------

interface IEventsListInfo {
  web: IWeb;
  webUrl: string;
  id: string;
  title: string;
  rootUrl: string;
  defaultViewUrl: string;
  label: string;
}

const WANTED_FIELDS = [
  "EventDate", "EndDate", "fAllDayEvent", "fRecurrence", "RecurrenceData", "EventType",
  "MasterSeriesItemID", "RecurrenceID", "Duration", "Location", "Description", "Category", "BannerUrl", "UID"
];

async function findEventsLists(web: IWeb, webUrl: string, siteLabel: string): Promise<IEventsListInfo[]> {
  const lists: any[] = await web.lists
    .filter(`BaseTemplate eq ${EVENTS_LIST_TEMPLATE} and Hidden eq false`)
    .select("Id", "Title", "DefaultViewUrl", "RootFolder/ServerRelativeUrl")
    .expand("RootFolder")();
  return lists.map((list) => toListInfo(web, webUrl, list, siteLabel, lists.length));
}

function toListInfo(web: IWeb, webUrl: string, list: any, siteLabel: string, listCount: number): IEventsListInfo {
  const origin = new URL(webUrl).origin;
  const label = siteLabel
    ? (listCount > 1 ? `${siteLabel}: ${list.Title}` : siteLabel)
    : list.Title;
  return {
    web,
    webUrl,
    id: list.Id,
    title: list.Title,
    rootUrl: list.RootFolder?.ServerRelativeUrl ? origin + list.RootFolder.ServerRelativeUrl : webUrl,
    defaultViewUrl: list.DefaultViewUrl ? origin + list.DefaultViewUrl : webUrl,
    label
  };
}

async function resolveCalendarRef(sp: SPFI, ref: ISharePointCalendarRef): Promise<IEventsListInfo[]> {
  const web = Web([sp.web, ref.siteUrl]);
  const siteLabel = ref.label || "";
  if (!ref.list) {
    const lists = await findEventsLists(web, ref.siteUrl, siteLabel || siteTitleFromUrl(ref.siteUrl));
    if (lists.length === 0) throw new Error("No events or calendar list was found on this site.");
    return lists;
  }
  const listApi = isGuid(ref.list) ? web.lists.getById(cleanGuid(ref.list)) : web.lists.getByTitle(ref.list);
  const list: any = await listApi.select("Id", "Title", "DefaultViewUrl", "RootFolder/ServerRelativeUrl").expand("RootFolder")();
  return [toListInfo(web, ref.siteUrl, list, siteLabel || list.Title, 1)];
}

async function loadListEvents(info: IEventsListInfo, from: Date, to: Date, color: string): Promise<ICarouselEvent[]> {
  const list = info.web.lists.getById(info.id);

  // Only ask for columns the list really has: classic calendars and modern events lists differ.
  const fieldFilter = WANTED_FIELDS.map((name) => `InternalName eq '${name}'`).join(" or ");
  const fields: any[] = await list.fields.filter(fieldFilter).select("InternalName")();
  const present = new Set(fields.map((f) => f.InternalName));
  if (!present.has("EventDate") || !present.has("EndDate")) {
    throw new Error(`"${info.title}" is not an events list (no start and end date columns).`);
  }
  const select = ["Id", "Title", "Author/Title", "Author/EMail"].concat(WANTED_FIELDS.filter((name) => present.has(name)));

  // A recurring series is stored once, with EndDate holding the series end, so the overlap test below includes it.
  const rows: any[] = await list.items
    .select(...select)
    .expand("Author")
    .filter(`EndDate ge datetime'${from.toISOString()}' and EventDate le datetime'${to.toISOString()}'`)
    .orderBy("EventDate", true)
    .top(500)();

  // EventType: 0 single, 1 recurring series, 3 deleted occurrence, 4 changed occurrence.
  // Only series are expanded; changed and deleted occurrences pass through as single items so the
  // parser can match them against their series (and deleted ones are dropped below).
  const prepared = rows.map((row) => {
    const eventType = row.EventType !== undefined && row.EventType !== null ? String(row.EventType) : "";
    const isSeries = !!row.fRecurrence && !!row.RecurrenceData && (eventType === "1" || eventType === "");
    // Series that never end are stored with a far-future end; stop expanding at the end of the window.
    let recurrence: string = isSeries ? String(row.RecurrenceData) : "";
    let seriesEnd = row.EndDate;
    if (isSeries) {
      if (new Date(row.EndDate).getTime() > to.getTime()) seriesEnd = to.toISOString();
      recurrence = recurrence.replace(/<windowEnd>([^<]*)<\/windowEnd>/, (match: string, value: string) =>
        new Date(value).getTime() > to.getTime() ? `<windowEnd>${to.toISOString()}</windowEnd>` : match
      );
    }
    return {
      ...row,
      Id: row.Id,
      EndDate: seriesEnd,
      // The parser also emits the series row itself unless this is "" (as the older list API returned it).
      MasterSeriesItemID: isSeries ? "" : row.MasterSeriesItemID,
      RecurrenceData: recurrence,
      // Length of one occurrence in seconds. A series' EndDate is the series end, so never derive it from that.
      Duration: Number(row.Duration) || (isSeries ? 3600 : Math.max(0, (new Date(row.EndDate).getTime() - new Date(row.EventDate).getTime()) / 1000)),
      fRecurrence: isSeries ? "1" : "0",
      EventType: eventType || "0"
    };
  });

  let expanded: any[] = prepared;
  if (prepared.some((row) => row.fRecurrence === "1" && row.RecurrenceData)) {
    try {
      expanded = new parseRecurrentEvent().parseEvents(prepared, null, null);
    } catch {
      expanded = prepared;
    }
  }

  return expanded
    .filter((row) => row && row.EventType !== "3") // deleted occurrences
    .map((row) => {
      const allDay = row.fAllDayEvent === true || row.fAllDayEvent === "1" || row.fAllDayEvent === 1;
      let start = new Date(row.EventDate);
      let end = new Date(row.EndDate);
      if (allDay) {
        start = utcDateAsLocalDay(start);
        end = utcDateAsLocalDay(end);
      }
      const author = row.Author || {};
      const occurrence = start.getTime();
      return {
        key: `sp:${info.id}:${row.Id}:${occurrence}`,
        title: row.Title || "(No title)",
        start,
        end: end.getTime() >= start.getTime() ? end : start,
        allDay,
        location: row.Location || "",
        description: row.Description || "",
        organizerName: author.Title || "",
        organizerEmail: author.EMail || "",
        category: row.Category || "",
        bannerUrl: typeof row.BannerUrl === "string" ? row.BannerUrl : (row.BannerUrl?.Url || ""),
        openUrl: `${info.rootUrl}/DispForm.aspx?ID=${row.Id}`,
        sourceKind: "SharePoint" as EventSourceKind,
        sourceName: info.label,
        sourceUrl: info.defaultViewUrl,
        color
      };
    })
    .filter((event) => event.end.getTime() >= from.getTime() && event.start.getTime() <= to.getTime());
}

function describeSharePointError(error: any, what: string): string {
  const status = errorStatus(error);
  const text = errorText(error);
  if (status === 401 || status === 403) return `You don't have access to ${what}.`;
  if (status === 404 || /does not exist|not found/i.test(text)) return `${what} was not found. Check the site URL and list name.`;
  return text ? `${what} could not be loaded: ${text}` : `${what} could not be loaded.`;
}

// ---------------------------------------------------------------------------
// Outlook (Microsoft 365 group calendars through Microsoft Graph)
// ---------------------------------------------------------------------------

export const GRAPH_PERMISSION = "Group.Read.All";

function describeGraphError(error: any, label: string): string {
  const status = errorStatus(error);
  const text = errorText(error);
  if (/AADSTS65001|consent|not been approved|invalid_grant|interaction_required/i.test(text) || status === 401) {
    return `Microsoft Graph permission ${GRAPH_PERMISSION} has not been approved. A SharePoint admin can approve it under SharePoint admin center → Advanced → API access.`;
  }
  if (status === 403) {
    return `No access to the calendar of ${label}. Check that ${GRAPH_PERMISSION} is approved and that you can see this group.`;
  }
  if (status === 404) return `${label} was not found. Check the group ID.`;
  return text ? `${label} could not be loaded: ${text}` : `${label} could not be loaded.`;
}

/** Graph returns times in UTC (we ask for it); all-day events are calendar dates with an exclusive end. */
function graphTime(value: any, allDay: boolean, isEnd: boolean): Date {
  const text = String(value?.dateTime || "");
  if (allDay) {
    const [y, m, d] = text.slice(0, 10).split("-").map(Number);
    const day = new Date(y, (m || 1) - 1, d || 1);
    return isEnd ? new Date(day.getTime() - 60 * 1000) : day;
  }
  return new Date(/[zZ]|[+-]\d\d:\d\d$/.test(text) ? text : `${text}Z`);
}

async function loadGroupEvents(client: MSGraphClientV3, group: IOutlookGroupRef, from: Date, to: Date, color: string): Promise<{ label: string; events: ICarouselEvent[] }> {
  let label = group.label || "";
  if (!label) {
    try {
      const info = await client.api(`/groups/${group.id}`).version("v1.0").select("displayName").get();
      label = info?.displayName || "Group calendar";
    } catch {
      label = "Group calendar";
    }
  }
  const response = await client
    .api(`/groups/${group.id}/calendarView`)
    .version("v1.0")
    .header("Prefer", 'outlook.timezone="UTC"')
    .query({ startDateTime: from.toISOString(), endDateTime: to.toISOString() })
    .select("id,subject,body,start,end,isAllDay,isCancelled,location,organizer,webLink,categories")
    .orderby("start/dateTime")
    .top(250)
    .get();

  const events = ((response && response.value) || [])
    .filter((item: any) => !item.isCancelled)
    .map((item: any) => {
      const allDay = !!item.isAllDay;
      return {
        key: `o365:${group.id}:${item.id}`,
        title: item.subject || "(No title)",
        start: graphTime(item.start, allDay, false),
        end: graphTime(item.end, allDay, true),
        allDay,
        location: item.location?.displayName || "",
        description: item.body?.content || "",
        organizerName: item.organizer?.emailAddress?.name || "",
        organizerEmail: item.organizer?.emailAddress?.address || "",
        category: (item.categories || [])[0] || "",
        bannerUrl: "",
        openUrl: item.webLink || "",
        sourceKind: "Outlook" as EventSourceKind,
        sourceName: label,
        sourceUrl: "", // Outlook group calendar links need the group alias, not the ID; each event has its own link.
        color
      };
    });
  return { label, events };
}

// ---------------------------------------------------------------------------
// Entry point
// ---------------------------------------------------------------------------

export function siteGroupId(context: WebPartContext): string {
  const legacy: any = (context.pageContext as any).legacyPageContext || {};
  const id = legacy.groupId || (context.pageContext as any).site?.group?.id?.toString?.() || "";
  return isGuid(id) ? cleanGuid(id) : "";
}

export async function loadCarouselEvents(context: WebPartContext, query: IEventQuery): Promise<IEventLoadResult> {
  const sp = getSP(context);
  const from = new Date();
  from.setHours(0, 0, 0, 0); // keep today's events, including ones already under way
  const to = new Date(from.getTime() + Math.max(1, query.daysAhead) * 24 * 60 * 60 * 1000);

  const statuses: ISourceStatus[] = [];
  const events: ICarouselEvent[] = [];
  let colorIndex = 0;
  const nextColor = (): string => SOURCE_COLORS[colorIndex++ % SOURCE_COLORS.length];
  let addEventUrl = "";
  let siteEventsUrl = "";

  // 1. SharePoint lists: this site's events lists, then any extra calendars.
  const listJobs: Promise<void>[] = [];
  const queueList = (info: IEventsListInfo): void => {
    const color = nextColor();
    listJobs.push(
      settle(loadListEvents(info, from, to, color)).then((result) => {
        if (result.ok) {
          events.push(...result.value);
          statuses.push({ kind: "SharePoint", name: info.label, ok: true, count: result.value.length });
        } else {
          statuses.push({ kind: "SharePoint", name: info.label, ok: false, count: 0, message: describeSharePointError(result.error, `"${info.label}"`) });
        }
      })
    );
  };

  const webUrl = context.pageContext.web.absoluteUrl;
  if (query.includeSiteEvents) {
    const found = await settle(findEventsLists(sp.web, webUrl, ""));
    if (found.ok) {
      if (found.value.length === 0) {
        statuses.push({ kind: "SharePoint", name: "This site", ok: true, count: 0, message: "This site has no events list yet. Add the SharePoint Events web part to a page to create one." });
      }
      found.value.forEach(queueList);
      const first = found.value[0];
      if (first) {
        siteEventsUrl = first.defaultViewUrl;
        const canAdd = await settle(sp.web.lists.getById(first.id).currentUserHasPermissions(PermissionKind.AddListItems));
        if (canAdd.ok && canAdd.value) {
          addEventUrl = `${webUrl}/_layouts/15/Event.aspx?ListGuid=${first.id}&Mode=Edit`;
        }
      }
    } else {
      statuses.push({ kind: "SharePoint", name: "This site", ok: false, count: 0, message: describeSharePointError(found.error, "This site's events") });
    }
  }

  const seenLists = new Set<string>();
  await Promise.all(
    query.extraCalendars.map(async (ref) => {
      const resolved = await settle(resolveCalendarRef(sp, ref));
      if (!resolved.ok) {
        const name = ref.label || ref.list || siteTitleFromUrl(ref.siteUrl);
        statuses.push({ kind: "SharePoint", name, ok: false, count: 0, message: describeSharePointError(resolved.error, `"${name}"`) });
        return;
      }
      resolved.value.forEach((info) => {
        const id = info.id.toLowerCase();
        if (seenLists.has(id)) return;
        seenLists.add(id);
        // Skip lists already shown as this site's events.
        if (query.includeSiteEvents && info.webUrl.replace(/\/+$/, "").toLowerCase() === webUrl.toLowerCase()) return;
        queueList(info);
      });
    })
  );

  // 2. Outlook group calendars, only when switched on.
  const groupJobs: Promise<void>[] = [];
  if (query.showOutlookEvents) {
    const groups: IOutlookGroupRef[] = [];
    const siteGroup = siteGroupId(context);
    if (query.includeSiteGroup && siteGroup) groups.push({ id: siteGroup, label: context.pageContext.web.title });
    query.outlookGroups.forEach((group) => {
      if (!groups.some((g) => g.id === group.id)) groups.push(group);
    });

    if (groups.length === 0) {
      statuses.push({ kind: "Outlook", name: "Outlook calendars", ok: true, count: 0, message: "No Microsoft 365 group is selected. Add group IDs, or use this web part on a group-connected site." });
    } else {
      const clientResult = await settle(context.msGraphClientFactory.getClient("3"));
      if (!clientResult.ok) {
        groups.forEach((group) => statuses.push({ kind: "Outlook", name: group.label || group.id, ok: false, count: 0, message: describeGraphError(clientResult.error, group.label || "the group") }));
      } else {
        groups.forEach((group) => {
          const color = group.color || nextColor();
          groupJobs.push(
            settle(loadGroupEvents(clientResult.value, group, from, to, color)).then((result) => {
              if (result.ok) {
                events.push(...result.value.events);
                statuses.push({ kind: "Outlook", name: result.value.label, ok: true, count: result.value.events.length });
              } else {
                const name = group.label || group.id;
                statuses.push({ kind: "Outlook", name, ok: false, count: 0, message: describeGraphError(result.error, `"${name}"`) });
              }
            })
          );
        });
      }
    }
  }

  await Promise.all([...listJobs, ...groupJobs]);

  const now = Date.now();
  const upcoming = events
    .filter((event) => event.end.getTime() >= now || (event.allDay && event.end.getTime() >= from.getTime()))
    .sort((a, b) => a.start.getTime() - b.start.getTime() || a.title.localeCompare(b.title))
    .slice(0, Math.max(1, query.maxEvents));

  return { events: upcoming, statuses, addEventUrl, siteEventsUrl };
}

// ---------------------------------------------------------------------------
// Add to calendar (.ics)
// ---------------------------------------------------------------------------

const pad = (n: number): string => (n < 10 ? `0${n}` : String(n));
const icsUtc = (d: Date): string =>
  `${d.getUTCFullYear()}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}T${pad(d.getUTCHours())}${pad(d.getUTCMinutes())}${pad(d.getUTCSeconds())}Z`;
const icsDate = (d: Date): string => `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}`;
const icsText = (value: string): string => String(value || "").replace(/\\/g, "\\\\").replace(/\r?\n/g, "\\n").replace(/([,;])/g, "\\$1");

export function htmlToPlainText(html: string): string {
  const div = document.createElement("div");
  div.innerHTML = String(html || "");
  return (div.textContent || "").replace(/\u200b/g, "").trim();
}

export function downloadIcs(event: ICarouselEvent): void {
  const endExclusive = new Date(event.end.getFullYear(), event.end.getMonth(), event.end.getDate() + 1);
  const lines = [
    "BEGIN:VCALENDAR",
    "VERSION:2.0",
    "PRODID:-//LOOP//Event Carousel//EN",
    "CALSCALE:GREGORIAN",
    "BEGIN:VEVENT",
    `UID:${event.key.replace(/[^a-z0-9:.-]/gi, "")}@loop`,
    `DTSTAMP:${icsUtc(new Date())}`,
    event.allDay ? `DTSTART;VALUE=DATE:${icsDate(event.start)}` : `DTSTART:${icsUtc(event.start)}`,
    event.allDay ? `DTEND;VALUE=DATE:${icsDate(endExclusive)}` : `DTEND:${icsUtc(event.end)}`,
    `SUMMARY:${icsText(event.title)}`,
    event.location ? `LOCATION:${icsText(event.location)}` : "",
    `DESCRIPTION:${icsText(htmlToPlainText(event.description))}`,
    event.openUrl ? `URL:${event.openUrl}` : "",
    "END:VEVENT",
    "END:VCALENDAR"
  ].filter(Boolean);

  const blob = new Blob([lines.join("\r\n")], { type: "text/calendar;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `${(event.title || "event").replace(/[\\/:*?"<>|]+/g, " ").trim() || "event"}.ics`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
