/**
 * Microsoft Teams: Console UI, served as an iframe from the extension's static bundle (`iframe/console/index.html`).
 *
 * One view, chosen from the `route` the Console sends in its host context (the tail after /extensions/<slug>/):
 *   tenants/:tenant_id/state       -> SyncStateDashboard (Architect + Scout)
 * Connecting, reconnecting and disconnecting Microsoft Teams (the OAuth flow) belong to the Console, not to this page.
 * The page is read-only: it shows the connection and what has synced.
 *
 * The look is the Console's (src/ui: tokens, Button, Pill, Panel, Stat, EmptyState). Calls to this extension's API go
 * through the Console (`host.api`), which makes them as the operator; the iframe holds no token.
 */

import { useCallback, useEffect, useState, type FC, type ReactNode } from "react";
import { ApiError, type Host } from "./ui/host.ts";
import { Button, EmptyState, Loading, Notice, PageHeader, Panel, Pill, Stat, type PillVariant } from "./ui/kit.tsx";

export type ConsoleRouteProps = {
  host: Host;
  params: Record<string, string>;
};

type ConsoleRouteMap = Record<string, FC<ConsoleRouteProps>>;

const errorText = (e: unknown): string => (e instanceof Error ? e.message : String(e));

// ---------------------------------------------------------------------------
// Sync state
// ---------------------------------------------------------------------------

type PerEventTypeState = { event_type: string; events_consumed: number; last_event_at?: number };

type SubscriptionHealth = {
  active: number;
  expired: number;
  renewal_failed: number;
  deleted: number;
  next_expiry_at?: number;
};

/** The shape `GET /sync/status` returns (src/bff.ts). Times are unix seconds. */
type SyncStateData = {
  tenant_id: string;
  installed_at?: number;
  last_event_received_at?: number;
  /** 0 means the access token does not expire. */
  token_expires_at: number;
  workspace_count: number;
  channel_count: number;
  message_count: number;
  meeting_count: number;
  subscriptions: SubscriptionHealth;
  per_event_type: PerEventTypeState[];
};

type SyncDashboardState =
  | { status: "loading" }
  | { status: "loaded"; data: SyncStateData }
  | { status: "empty" }
  | { status: "error"; message: string };

/** A 404 from the status route means no sync has been recorded for the tenant yet; it is not a failure. */
export function _stateFromError(e: unknown): SyncDashboardState {
  if (e instanceof ApiError && e.status === 404) return { status: "empty" };
  return { status: "error", message: errorText(e) };
}

/** What the page shows in place of the data while it loads, when nothing is recorded yet, or when the load failed. */
export const LoadNotice: FC<{ dash: SyncDashboardState }> = ({ dash }) => {
  if (dash.status === "error") return <Notice variant="danger" title="Couldn't load the sync state">{dash.message}</Notice>;
  if (dash.status === "loading") return <Loading>Loading sync state…</Loading>;
  if (dash.status === "empty") {
    return <EmptyState title="No sync recorded yet" description="Sync state appears here once Microsoft Teams has been connected and has sent its first change notification." />;
  }
  return null;
};

export function _fmtEpoch(ts?: number): string {
  if (!ts) return "—";
  return new Date(ts * 1000).toLocaleString();
}

/** True when no tenant id is selected: the dashboard must make no API call and show the empty state. */
export function _needsSelection(id: string | undefined): boolean {
  return !id || id.trim() === "";
}

/** The connection pill: the access token's standing at `nowSecs`. */
export function _connectionPill(token_expires_at: number, nowSecs: number): { variant: PillVariant; label: string } {
  if (token_expires_at === 0 || token_expires_at > nowSecs) return { variant: "success", label: "Connected" };
  return { variant: "warning", label: "Token expired" };
}

/** The subscription pill: failed or expired renewals are shown before a healthy count. */
export function _subscriptionPill(s: SubscriptionHealth): { variant: PillVariant; label: string } {
  if (s.renewal_failed > 0) return { variant: "danger", label: `${s.renewal_failed} renewal${s.renewal_failed === 1 ? "" : "s"} failed` };
  if (s.expired > 0) return { variant: "warning", label: `${s.expired} subscription${s.expired === 1 ? "" : "s"} expired` };
  if (s.active === 0) return { variant: "default", label: "No active subscriptions" };
  return { variant: "success", label: `${s.active} active subscription${s.active === 1 ? "" : "s"}` };
}

const num = (n: number): string => n.toLocaleString();

const SyncStateDashboard: FC<ConsoleRouteProps> = ({ host, params }) => {
  const tenantId = params["tenant_id"] ?? "";
  const [dash, setDash] = useState<SyncDashboardState>({ status: "loading" });

  const load = useCallback(async () => {
    if (_needsSelection(tenantId)) return;
    setDash({ status: "loading" });
    try {
      const r = await host.api<SyncStateData>("GET", `/sync/status?tenant_id=${encodeURIComponent(tenantId)}`);
      setDash({ status: "loaded", data: r.data });
    } catch (e) {
      setDash(_stateFromError(e));
    }
  }, [host, tenantId]);

  useEffect(() => {
    void load();
  }, [load]);

  const d = dash.status === "loaded" ? dash.data : null;
  const tile = (label: string, v: number): ReactNode => <Stat key={label} label={label} value={num(v)} />;

  if (_needsSelection(tenantId)) {
    return (
      <main className="k9o-page">
        <PageHeader title="Connection and sync" />
        <EmptyState title="No tenant selected" description="Open one from the Console to see its connection and sync state." />
      </main>
    );
  }

  const connection = d ? _connectionPill(d.token_expires_at, Math.floor(Date.now() / 1000)) : null;
  const subs = d ? _subscriptionPill(d.subscriptions) : null;

  return (
    <main className="k9o-page">
      <PageHeader
        title="Connection and sync"
        sub={<>Tenant <code>{tenantId}</code></>}
        actions={<Button variant="secondary" loading={dash.status === "loading"} onClick={load}>Refresh</Button>}
      />

      <LoadNotice dash={dash} />

      {d && connection && subs && (
        <>
          <div className="k9o-row">
            <Pill variant={connection.variant}>{connection.label}</Pill>
            <Pill variant={subs.variant}>{subs.label}</Pill>
          </div>

          <div className="k9o-stats">
            {tile("Teams", d.workspace_count)}
            {tile("Channels", d.channel_count)}
            {tile("Messages", d.message_count)}
            {tile("Meetings", d.meeting_count)}
          </div>

          <div className="k9o-stats">
            <Stat text label="Microsoft tenant" value={<code>{d.tenant_id}</code>} />
            <Stat text label="Connected since" value={_fmtEpoch(d.installed_at)} />
            <Stat text label="Last event received" value={_fmtEpoch(d.last_event_received_at)} />
            <Stat text label="Access token valid until" value={d.token_expires_at === 0 ? "No expiry" : _fmtEpoch(d.token_expires_at)} />
            <Stat text label="Next subscription renewal" value={_fmtEpoch(d.subscriptions.next_expiry_at)} />
          </div>

          <Panel title="Events by type" description="Change notifications received from Microsoft Teams since the connection was made." flush>
            {d.per_event_type.length === 0 ? (
              <EmptyState title="No events yet" description="Events appear here after Microsoft Teams sends its first change notification." />
            ) : (
              <table className="k9o-table">
                <thead>
                  <tr>
                    <th scope="col">Event type</th>
                    <th scope="col" className="k9o-num">Events</th>
                    <th scope="col">Last event</th>
                  </tr>
                </thead>
                <tbody>
                  {d.per_event_type.map((r) => (
                    <tr key={r.event_type}>
                      <td className="k9o-primary"><code>{r.event_type}</code></td>
                      <td className="k9o-num">{num(r.events_consumed)}</td>
                      <td className="k9o-meta">{_fmtEpoch(r.last_event_at)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </Panel>
        </>
      )}
    </main>
  );
};

// ---------------------------------------------------------------------------
// Routes
// ---------------------------------------------------------------------------

export const CONSOLE_ROUTES_MAP: ConsoleRouteMap = {
  "/extensions-admin/microsoft-teams/tenants/:tenant_id/state": SyncStateDashboard,
};

export type ResolvedRoute = { view: "state"; params: Record<string, string> };

const STATE_ROUTE = /^tenants\/([^/]+)\/state$/;

/**
 * Picks the view from the host's route string (leading and trailing slashes ignored). The only page this iframe serves
 * is the sync state; an empty or unknown route shows it too (with no tenant id), because the Console owns the install flow.
 */
export function resolveRoute(route: string | undefined): ResolvedRoute {
  const clean = (route ?? "").replace(/^\/+|\/+$/g, "");
  const m = STATE_ROUTE.exec(clean);
  if (m) {
    try {
      return { view: "state", params: { tenant_id: decodeURIComponent(m[1] ?? "") } };
    } catch {
      /* malformed escape: fall through to the default */
    }
  }
  return { view: "state", params: {} };
}

export { SyncStateDashboard };
export type { SyncStateData, PerEventTypeState, SubscriptionHealth };
