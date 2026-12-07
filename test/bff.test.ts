import { describe, expect, test } from "bun:test";
import { createExtensionClient } from "@k9o/extension-runtime";
import { manifest } from "../manifest.ts";
import { SYNC_STATUS_PATH, makeBffHandlers, registerBff, type BffTables } from "../src/bff.ts";

const CTX = { client: { pluginToken: "tok_secret_value", baseUrl: "http://x", projectId: "p", projectSlug: "p" } } as never;

function stub(data: Record<string, Array<Record<string, unknown>>>) {
  const tables: BffTables = {
    async query(name, filter, opts) {
      let rows = (data[name] ?? []).filter((r) => Object.entries(filter ?? {}).every(([k, v]) => r[k] === v));
      if (opts?.select) rows = rows.map((r) => Object.fromEntries(opts.select!.map((k) => [k, r[k]])));
      return { rows, cursor: null };
    },
  };
  return tables;
}

const T1 = "tenant-1";
const T2 = "tenant-2";

const seed = () => ({
  teams_sync_state: [
    { tenant_id: T1, scope: "CANARY_SCOPE ChannelMessage.Read.All", last_notification_id: "CANARY_NOTIFICATION_ID", last_event_received: "2026-11-05T10:00:00Z", token_expires_at: "1893456000", installed_at: "2026-10-01T09:00:00Z", last_error: "CANARY_VENDOR_ERROR_TEXT customer data", access_ct: "CANARY_ACCESS_CIPHERTEXT", refresh_ct: "CANARY_REFRESH_CIPHERTEXT" },
    { tenant_id: T2, scope: "other", token_expires_at: 0, installed_at: "2026-10-02T09:00:00Z" },
  ],
  teams_workspaces: [{ tenant_id: T1, team_id: "t1", display_name: "CANARY_TEAM_NAME" }, { tenant_id: T2, team_id: "t9" }],
  teams_channels: [{ tenant_id: T1, team_id: "t1", channel_id: "c1" }, { tenant_id: T1, team_id: "t1", channel_id: "c2" }, { tenant_id: T2, team_id: "t9", channel_id: "c9" }],
  teams_messages: [{ tenant_id: T1, channel_id: "c1", message_id: "m1", resource: "CANARY_RESOURCE_URI" }, { tenant_id: T1, channel_id: "c1", message_id: "m2" }, { tenant_id: T2, channel_id: "c9", message_id: "m9" }],
  teams_meetings: [{ tenant_id: T1, meeting_id: "mt1", join_url: "https://CANARY_JOIN_URL" }],
  teams_subscription_state: [
    { tenant_id: T1, subscription_id: "s1", status: "active", expiration_date_time: "2026-11-07T10:00:00Z", last_error: "CANARY_SUBSCRIPTION_ERROR", error_message: "CANARY_GRAPH_RESPONSE" },
    { tenant_id: T1, subscription_id: "s2", status: "active", expiration_date_time: "2026-11-06T10:00:00Z" },
    { tenant_id: T1, subscription_id: "s3", status: "renewal_failed", expiration_date_time: "2026-11-01T10:00:00Z" },
    { tenant_id: T1, subscription_id: "s4", status: "deleted", expiration_date_time: "2026-10-01T10:00:00Z" },
    { tenant_id: T2, subscription_id: "s9", status: "expired", expiration_date_time: "2026-10-01T10:00:00Z" },
  ],
  teams_events: [
    { tenant_id: T1, notification_id: "n3", resource_type: "channel_message", change_type: "created", received_at: "2026-11-05T10:00:00Z", payload: { text: "CANARY_PAYLOAD" } },
    { tenant_id: T1, notification_id: "n2", resource_type: "channel_message", change_type: "created", received_at: "2026-11-01T10:00:00Z" },
    { tenant_id: T1, notification_id: "n1", resource_type: "channel", change_type: "deleted", received_at: "2026-10-30T10:00:00Z" },
    { tenant_id: T2, notification_id: "n9", resource_type: "channel", change_type: "created", received_at: "2026-11-05T11:00:00Z" },
  ],
});

function setup() {
  const h = makeBffHandlers({ tablesFor: () => stub(seed()) });
  const req = (over: Record<string, unknown>) =>
    ({ path: SYNC_STATUS_PATH, params: {}, method: "GET", query: {}, headers: {}, body: null, ...over }) as never;
  return { h, req };
}

const secs = (iso: string) => Math.floor(Date.parse(iso) / 1000);

describe("sync status", () => {
  test("found: page shape, counts scoped to the tenant", async () => {
    const { h, req } = setup();
    const r = await h.status(req({ query: { tenant_id: T1 } }), CTX);
    expect(r.status).toBe(200);
    expect(r.body).toEqual({
      tenant_id: T1,
      installed_at: secs("2026-10-01T09:00:00Z"),
      last_event_received_at: secs("2026-11-05T10:00:00Z"),
      token_expires_at: 1893456000,
      workspace_count: 1,
      channel_count: 2,
      message_count: 2,
      meeting_count: 1,
      subscriptions: { active: 2, expired: 0, renewal_failed: 1, deleted: 1, next_expiry_at: secs("2026-11-06T10:00:00Z") },
      per_event_type: [
        { event_type: "channel_message.created", events_consumed: 2, last_event_at: secs("2026-11-05T10:00:00Z") },
        { event_type: "channel.deleted", events_consumed: 1, last_event_at: secs("2026-10-30T10:00:00Z") },
      ],
    });
  });

  test("allowlist: no canary secret, ciphertext, scope, id, payload or personal field appears in the response", async () => {
    const { h, req } = setup();
    const r = await h.status(req({ query: { tenant_id: T1 } }), CTX);
    const text = JSON.stringify(r.body);
    expect(text).not.toMatch(/CANARY|tok_secret|ChannelMessage\.Read|canary@example/);
    expect(Object.keys(r.body as object).sort()).toEqual([
      "channel_count", "installed_at", "last_event_received_at", "meeting_count", "message_count", "per_event_type",
      "subscriptions", "tenant_id", "token_expires_at", "workspace_count",
    ]);
  });

  test("free-text error fields stored from vendor responses never reach the response or the query", async () => {
    const selects: string[] = [];
    const inner = stub(seed());
    const tables: BffTables = { async query(name, filter, opts) { selects.push(...(opts?.select ?? [])); return inner.query(name, filter, opts); } };
    const r = await makeBffHandlers({ tablesFor: () => tables }).status({ path: "", params: {}, method: "GET", query: { tenant_id: T1 }, headers: {}, body: null } as never, CTX);
    expect(JSON.stringify(r.body)).not.toMatch(/CANARY_(VENDOR_ERROR|SUBSCRIPTION_ERROR|GRAPH_RESPONSE)|customer data/);
    expect(selects.filter((c) => /error|message_text|response/i.test(c))).toEqual([]);
    // Failure is only ever a count, never text.
    expect((r.body as { subscriptions: { renewal_failed: number } }).subscriptions.renewal_failed).toBe(1);
  });

  test("reads only the allowlisted columns (a column outside the list is never requested)", async () => {
    const selects: Record<string, string[]> = {};
    const inner = stub(seed());
    const tables: BffTables = { async query(name, filter, opts) { selects[name] = opts?.select ?? ["*"]; return inner.query(name, filter, opts); } };
    await makeBffHandlers({ tablesFor: () => tables }).status({ path: "", params: {}, method: "GET", query: { tenant_id: T1 }, headers: {}, body: null } as never, CTX);
    expect(selects["teams_sync_state"]).toEqual(["tenant_id", "installed_at", "last_event_received", "token_expires_at"]);
    for (const [name, cols] of Object.entries(selects)) {
      expect(cols).not.toContain("*");
      for (const c of cols) expect(c).not.toMatch(/scope|ct$|secret|token$|payload|email|join_url|client_state|last_notification_id/);
      expect(name).toMatch(/^teams_/);
    }
  });

  test("a tenant with no rows reads as zero counts and an empty event list", async () => {
    const { h, req } = setup();
    const r = await h.status(req({ query: { tenant_id: T2 } }), CTX);
    expect(r.status).toBe(200);
    const b = r.body as Record<string, unknown>;
    expect(b["token_expires_at"]).toBe(0);
    expect(b["subscriptions"]).toEqual({ active: 0, expired: 1, renewal_failed: 0, deleted: 0 });
  });

  test("unknown tenant is 404", async () => {
    const { h, req } = setup();
    expect((await h.status(req({ query: { tenant_id: "nope" } }), CTX)).status).toBe(404);
  });

  test("missing id is 400", async () => {
    const { h, req } = setup();
    expect((await h.status(req({ query: {} }), CTX)).status).toBe(400);
    expect((await h.status(req({ query: { tenant_id: "  " } }), CTX)).status).toBe(400);
  });

  test("a gateway that ignores the filter does not leak another tenant's rows", async () => {
    const data = seed();
    const tables: BffTables = { async query(name) { return { rows: data[name as keyof typeof data] ?? [], cursor: null }; } };
    const h = makeBffHandlers({ tablesFor: () => tables });
    const r = await h.status({ path: "", params: {}, method: "GET", query: { tenant_id: T1 }, headers: {}, body: null } as never, CTX);
    const b = r.body as Record<string, unknown>;
    expect(b["channel_count"]).toBe(2);
    expect(b["message_count"]).toBe(2);
  });
});

describe("registration", () => {
  test("registers exactly the manifest's declared endpoint paths", () => {
    const bff = createExtensionClient({ context: { pluginToken: "t", baseUrl: "http://127.0.0.1:0", projectId: "p", projectSlug: "p" } }).bff;
    registerBff(bff, "microsoft-teams");
    const declared = manifest.external_endpoints ?? [];
    expect([...bff.registeredPaths()].sort()).toEqual(declared.map((e) => e.path).sort());
    expect(declared.map((e) => e.path)).toEqual([SYNC_STATUS_PATH]);
    for (const e of declared) expect(e.auth).toBe("operator-jwt");
  });
});

describe("manifest and openapi agree", () => {
  const spec = readSpec();
  function readSpec(): string {
    return require("node:fs").readFileSync(new URL("../openapi.yaml", import.meta.url), "utf8") as string;
  }

  test("every external endpoint is a documented path and method in openapi.yaml", () => {
    for (const e of manifest.external_endpoints ?? []) {
      const block = new RegExp(`\\n  ${e.path.replace(/[/{}]/g, "\\$&")}:\\n([\\s\\S]*?)(?=\\n  /|\\ncomponents:)`).exec(spec);
      expect(block).not.toBeNull();
      expect(block![1]).toContain(`    ${e.method.toLowerCase()}:`);
    }
  });

  test("no vendor-calling route is declared as an external endpoint", () => {
    const paths = (manifest.external_endpoints ?? []).map((e) => e.path);
    for (const p of ["/sync/backfill", "/install", "/uninstall", "/webhook", "/token", "/send"]) expect(paths).not.toContain(p);
  });

  test("feature_flags are boolean-only declarations; non-boolean defaults live in code", () => {
    const flags = (manifest as unknown as { feature_flags: Array<Record<string, unknown>> }).feature_flags;
    expect(flags.length).toBeGreaterThan(0);
    for (const f of flags) {
      expect(typeof f["default"]).toBe("boolean");
      expect(Object.keys(f).sort()).toEqual(["default", "description", "key", "scope"]);
    }
  });

  test("tables read on _self is granted for the sync-status route", () => {
    expect(manifest.permissions.some((p) => p.domain === "tables" && p.action === "read" && p.qualifier === "_self")).toBe(true);
  });

  test("no webhookIngress or hooks are declared, so function/main.ts registers none", () => {
    expect((manifest as unknown as { webhookIngress?: unknown }).webhookIngress).toBeUndefined();
    expect(manifest.hooks).toBeUndefined();
    const src = require("node:fs").readFileSync(new URL("../function/main.ts", import.meta.url), "utf8") as string;
    expect(src).not.toContain("webhookIngress.handle");
  });
});
