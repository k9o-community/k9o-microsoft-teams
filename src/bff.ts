/**
 * k9o-microsoft-teams: BFF handler for the Console iframe, `GET /sync/status`.
 *
 * It calls Microsoft Graph nowhere. It reads this extension's own tables through the project tables client, and builds
 * the response field by field from an allowlist: the columns read from `teams_sync_state` are the tenant id and three
 * times, so the granted scope, the last notification id and anything token-related other than the expiry time never
 * leave here. Query strings and bodies are never logged.
 *
 * Tables read (all created by the migrations once both have applied): teams_sync_state, teams_subscription_state,
 * teams_events, teams_channels, teams_messages, teams_workspaces, teams_meetings.
 *
 * Left unbuilt (they call Microsoft Graph, rotate the connection token, or wait on the platform's send route):
 * install and OAuth callback, backfill, token rotate, subscription create/renew/delete, send message/card, create meeting.
 */
import type { BffHandler, BffNamespace } from "@k9o/extension-runtime";
import { createExtensionClient } from "@k9o/extension-runtime";

export const SYNC_STATUS_PATH = "/sync/status";

/** Rows read per page and pages read per count. Counts are exact up to PAGE_SIZE * MAX_PAGES rows per table. */
const PAGE_SIZE = 1000;
const MAX_PAGES = 10;

/** The slice of `k9o.tables` this handler reads (structural; the real client also returns a page cursor). */
export type BffTables = {
  query(
    tableName: string,
    filter?: Record<string, unknown>,
    opts?: {
      select?: string[];
      order?: Array<{ field: string; dir: "asc" | "desc" }>;
      limit?: number;
      cursor?: string;
    },
  ): Promise<{ rows: Array<Record<string, unknown>>; cursor?: string | null }>;
};

export type PerEventTypeView = { event_type: string; events_consumed: number; last_event_at?: number };

export type SubscriptionHealthView = {
  active: number;
  expired: number;
  renewal_failed: number;
  deleted: number;
  /** Unix seconds of the soonest expiry among active subscriptions. */
  next_expiry_at?: number;
};

export type SyncStatusView = {
  tenant_id: string;
  /** Unix seconds. */
  installed_at?: number;
  last_event_received_at?: number;
  /** Unix seconds the access token expires; 0 means it does not expire. */
  token_expires_at: number;
  workspace_count: number;
  channel_count: number;
  message_count: number;
  meeting_count: number;
  subscriptions: SubscriptionHealthView;
  per_event_type: PerEventTypeView[];
};

function reply(status: number, code: string, message: string) {
  return { status, body: { code, message } };
}

function firstQuery(v: string | string[] | undefined): string {
  const s = Array.isArray(v) ? v[0] : v;
  return typeof s === "string" ? s.trim() : "";
}

/** Reads rows of one tenant page by page, keeping only the selected columns, up to the page cap. */
async function scan(
  tables: BffTables,
  table: string,
  tenantId: string,
  select: string[],
  order?: Array<{ field: string; dir: "asc" | "desc" }>,
): Promise<Array<Record<string, unknown>>> {
  const out: Array<Record<string, unknown>> = [];
  let cursor: string | undefined;
  for (let page = 0; page < MAX_PAGES; page++) {
    const res = await tables.query(table, { tenant_id: tenantId }, {
      select,
      limit: PAGE_SIZE,
      ...(order !== undefined ? { order } : {}),
      ...(cursor !== undefined ? { cursor } : {}),
    });
    // A gateway that ignores the filter must not count another tenant's rows.
    for (const r of res.rows) if (r["tenant_id"] === tenantId) out.push(r);
    if (res.cursor === undefined || res.cursor === null || res.cursor === "" || res.rows.length === 0) break;
    cursor = res.cursor;
  }
  return out;
}

function toMs(v: unknown): number | undefined {
  if (typeof v === "number" && Number.isFinite(v)) return v;
  if (typeof v === "string") {
    const t = Date.parse(v);
    if (Number.isFinite(t)) return t;
  }
  return undefined;
}

const toSecs = (ms: number | undefined): number | undefined => (ms === undefined ? undefined : Math.floor(ms / 1000));

/** BIGINT columns can come back as strings. */
function toInt(v: unknown): number {
  const n = typeof v === "number" ? v : typeof v === "string" ? Number(v) : NaN;
  return Number.isFinite(n) ? n : 0;
}

/** Builds the view the Console page reads (`SyncStatusData`), from the tenant's own rows only. */
export async function buildSyncStatus(tables: BffTables, tenantId: string): Promise<SyncStatusView | null> {
  const { rows } = await tables.query(
    "teams_sync_state",
    { tenant_id: tenantId },
    { select: ["tenant_id", "installed_at", "last_event_received", "token_expires_at"], limit: 2 },
  );
  const state = rows.find((r) => r["tenant_id"] === tenantId);
  if (state === undefined) return null;

  const [workspaces, channels, messages, meetings, subs, events] = await Promise.all([
    scan(tables, "teams_workspaces", tenantId, ["tenant_id", "team_id"]),
    scan(tables, "teams_channels", tenantId, ["tenant_id", "channel_id"]),
    scan(tables, "teams_messages", tenantId, ["tenant_id", "message_id"]),
    scan(tables, "teams_meetings", tenantId, ["tenant_id", "meeting_id"]),
    scan(tables, "teams_subscription_state", tenantId, ["tenant_id", "status", "expiration_date_time"]),
    scan(tables, "teams_events", tenantId, ["tenant_id", "resource_type", "change_type", "received_at"], [{ field: "received_at", dir: "desc" }]),
  ]);

  const health: SubscriptionHealthView = { active: 0, expired: 0, renewal_failed: 0, deleted: 0 };
  let nextExpiry: number | undefined;
  for (const s of subs) {
    switch (s["status"]) {
      case "active": {
        health.active += 1;
        const at = toMs(s["expiration_date_time"]);
        if (at !== undefined && (nextExpiry === undefined || at < nextExpiry)) nextExpiry = at;
        break;
      }
      case "expired": health.expired += 1; break;
      case "renewal_failed": health.renewal_failed += 1; break;
      case "deleted": health.deleted += 1; break;
      default: break;
    }
  }
  const next_expiry_at = toSecs(nextExpiry);
  if (next_expiry_at !== undefined) health.next_expiry_at = next_expiry_at;

  const byType = new Map<string, { n: number; last?: number }>();
  for (const e of events) {
    const rt = typeof e["resource_type"] === "string" ? e["resource_type"] : "";
    const ct = typeof e["change_type"] === "string" ? e["change_type"] : "";
    if (rt === "") continue;
    const type = ct === "" ? rt : `${rt}.${ct}`;
    const at = toMs(e["received_at"]);
    const cur = byType.get(type) ?? { n: 0 };
    cur.n += 1;
    if (at !== undefined && (cur.last === undefined || at > cur.last)) cur.last = at;
    byType.set(type, cur);
  }
  const per_event_type: PerEventTypeView[] = [...byType.entries()]
    .sort((a, b) => b[1].n - a[1].n || a[0].localeCompare(b[0]))
    .map(([event_type, v]) => ({
      event_type,
      events_consumed: v.n,
      ...(v.last !== undefined ? { last_event_at: Math.floor(v.last / 1000) } : {}),
    }));

  const installed_at = toSecs(toMs(state["installed_at"]));
  const last_event_received_at = toSecs(toMs(state["last_event_received"]));
  return {
    tenant_id: tenantId,
    ...(installed_at !== undefined ? { installed_at } : {}),
    ...(last_event_received_at !== undefined ? { last_event_received_at } : {}),
    token_expires_at: toInt(state["token_expires_at"]),
    workspace_count: workspaces.length,
    channel_count: channels.length,
    message_count: messages.length,
    meeting_count: meetings.length,
    subscriptions: health,
    per_event_type,
  };
}

export type BffDeps = {
  /** Builds the tables client for one dispatch from its `ctx.client`. */
  tablesFor: (ctx: Parameters<BffHandler>[1]) => BffTables;
};

export function makeBffHandlers(deps: BffDeps): { status: BffHandler } {
  const status: BffHandler = async (req, ctx) => {
    const tenantId = firstQuery(req.query["tenant_id"]);
    if (tenantId === "") return reply(400, "invalid_request", "tenant_id is required.");
    const view = await buildSyncStatus(deps.tablesFor(ctx), tenantId);
    if (view === null) return reply(404, "not_found", "No Microsoft Teams tenant with that id is connected.");
    return { status: 200, body: view };
  };
  return { status };
}

/** Registers the Console BFF handlers. The paths are exactly the manifest's declared external endpoints. */
export function registerBff(bff: BffNamespace, extensionSlug: string): void {
  const { status } = makeBffHandlers({
    tablesFor: (ctx) =>
      createExtensionClient({
        context: { ...ctx.client, extensionSlug: ctx.client.extensionSlug ?? extensionSlug },
      }).tables as unknown as BffTables,
  });
  bff.handle(SYNC_STATUS_PATH, status);
}
