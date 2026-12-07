import { describe, expect, test } from "bun:test";
import { createElement } from "react";
// @ts-expect-error react-dom/server ships no types here (only used by this test)
import { renderToStaticMarkup } from "react-dom/server";
import { SyncStateDashboard, CONSOLE_ROUTES_MAP, resolveRoute, _fmtEpoch, _needsSelection, _connectionPill, _subscriptionPill, _stateFromError, LoadNotice } from "../src/console.tsx";
import { ApiError } from "../src/ui/host.ts";
import { manifest } from "../manifest.ts";

describe("CONSOLE_ROUTES_MAP", () => {
  test("serves only the sync state route; the install route belongs to the Console", () => {
    expect(Object.keys(CONSOLE_ROUTES_MAP)).toEqual(["/extensions-admin/microsoft-teams/tenants/:tenant_id/state"]);
    expect(CONSOLE_ROUTES_MAP["/extensions-admin/microsoft-teams/tenants/:tenant_id/state"]).toBe(SyncStateDashboard);
  });
  test("every route key is declared by manifest.surfaces.console.routes (no drift)", () => {
    const declared: readonly string[] = manifest.surfaces?.console?.routes ?? [];
    for (const key of Object.keys(CONSOLE_ROUTES_MAP)) expect(declared).toContain(key);
    expect(declared).toHaveLength(Object.keys(CONSOLE_ROUTES_MAP).length);
  });
});

describe("resolveRoute", () => {
  test("the state page carries its tenant id", () => {
    expect(resolveRoute("tenants/abc/state")).toEqual({ view: "state", params: { tenant_id: "abc" } });
    expect(resolveRoute("tenants/a%2Fb/state")).toEqual({ view: "state", params: { tenant_id: "a/b" } });
    expect(resolveRoute("/tenants/abc/state/").params).toEqual({ tenant_id: "abc" });
  });
  test("absent, empty or unknown routes show the page without a tenant", () => {
    for (const r of [undefined, "", "/", "install", "tenants/abc", "tenants//state", "tenants/a/b/state", "tenants/%E0%A4%A/state"]) {
      expect(resolveRoute(r)).toEqual({ view: "state", params: {} });
    }
  });
});

describe("selection and display helpers", () => {
  test("_needsSelection", () => {
    expect(_needsSelection(undefined)).toBe(true);
    expect(_needsSelection("  ")).toBe(true);
    expect(_needsSelection("t1")).toBe(false);
  });
  test("_fmtEpoch shows a dash for a missing time", () => {
    expect(_fmtEpoch(undefined)).toBe("—");
    expect(_fmtEpoch(0)).toBe("—");
  });
  test("_connectionPill", () => {
    expect(_connectionPill(0, 1000).label).toBe("Connected");
    expect(_connectionPill(2000, 1000).label).toBe("Connected");
    expect(_connectionPill(500, 1000)).toEqual({ variant: "warning", label: "Token expired" });
  });
  test("_subscriptionPill puts failures first", () => {
    expect(_subscriptionPill({ active: 3, expired: 1, renewal_failed: 2, deleted: 0 })).toEqual({ variant: "danger", label: "2 renewals failed" });
    expect(_subscriptionPill({ active: 3, expired: 1, renewal_failed: 0, deleted: 0 }).variant).toBe("warning");
    expect(_subscriptionPill({ active: 0, expired: 0, renewal_failed: 0, deleted: 0 }).label).toBe("No active subscriptions");
    expect(_subscriptionPill({ active: 1, expired: 0, renewal_failed: 0, deleted: 0 }).label).toBe("1 active subscription");
  });
});

describe("SyncStateDashboard render", () => {
  test("no tenant: empty state, no api call, no install wizard or action controls", () => {
    const calls: unknown[][] = [];
    const host = { api: async (...a: unknown[]) => { calls.push(a); return { data: {} }; }, toast: () => {} };
    const html = renderToStaticMarkup(createElement(SyncStateDashboard as never, { host, params: {} } as never));
    expect(html).toContain("No tenant selected");
    expect(html).not.toMatch(/Install|Rotate token|Backfill/);
    expect(calls).toHaveLength(0);
  });
  test("with a tenant the header renders and the copy never says the word product", () => {
    const host = { api: async () => ({ data: {} }), toast: () => {} };
    const html = renderToStaticMarkup(createElement(SyncStateDashboard as never, { host, params: { tenant_id: "t1" } } as never));
    expect(html).toContain("Connection and sync");
    expect(html).toContain("t1");
    expect(html.toLowerCase()).not.toContain("product");
  });
});

describe("404 from the status route", () => {
  test("is the empty state, not an error", () => {
    expect(_stateFromError(new ApiError("not_found", "No Microsoft Teams tenant with that id is connected.", 404))).toEqual({ status: "empty" });
  });
  test("other statuses and non-API errors keep the error notice", () => {
    expect(_stateFromError(new ApiError("X", "down", 503))).toEqual({ status: "error", message: "down" });
    expect(_stateFromError(new ApiError("X", "boom", 500)).status).toBe("error");
    expect(_stateFromError(new Error("offline"))).toEqual({ status: "error", message: "offline" });
  });
  test("the empty state renders 'No sync recorded yet' and no red notice", () => {
    const html = renderToStaticMarkup(createElement(LoadNotice, { dash: { status: "empty" } }));
    expect(html).toContain("No sync recorded yet");
    expect(html).not.toContain("Couldn't load");
  });
  test("an error still renders the notice", () => {
    const html = renderToStaticMarkup(createElement(LoadNotice, { dash: { status: "error", message: "down" } }));
    expect(html).toContain("load the sync state");
    expect(html).toContain("down");
  });
});
