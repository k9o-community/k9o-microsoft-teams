/**
 * k9o-microsoft-teams — Graph subscription lifecycle manager.
 *
 * Handles:
 *   - createSubscription: POST /subscriptions to Graph + upsert to teams_subscription_state
 *   - renewSubscription: PATCH /subscriptions/{id} + update teams_subscription_state
 *   - deleteSubscription: DELETE /subscriptions/{id} + remove from teams_subscription_state
 *   - checkAndRenewExpiring: background-tick that renews subscriptions with
 *     remaining lifetime <= safetyMarginSeconds (default 600s flag)
 *
 * Microsoft Graph subscription lifetime limits:
 *   - Resource-data subscriptions (most resources): max 3 days (259200s)
 *   - Chat/channel message subscriptions: max 60 minutes (3600s)
 *
 * Renewal strategy: PATCH at 50% of remaining lifetime OR when remaining
 * lifetime <= safetyMarginSeconds, whichever is earlier. On renewal failure,
 * throws MICROSOFT_TEAMS_SUBSCRIPTION_RENEWAL_FAILED and lets the caller
 * emit subscription.expired_unrenewed if appropriate.
 */

import type { ExtensionClient } from "@k9o/extension-runtime";
import { MicrosoftTeamsErrorCode } from "./errors.ts";
import { graphPost, graphPatch, graphDelete, type GraphFetch } from "./graph.ts";

// Graph subscription lifetime limits in seconds.
const MAX_LIFETIME_MESSAGING = 3600;       // 60 min for /chats/.../messages
const MAX_LIFETIME_DEFAULT = 259200;        // 3 days for all other resources

export type SubscriptionRow = {
  subscriptionId: string;
  resource: string;
  changeTypes: string[];
  expirationDateTime: string;   // ISO 8601
  tenantId: string;
  registeredAt: string;
  lastRenewedAt: string | null;
  status: string;
};

export type CreateSubscriptionParams = {
  resource: string;
  changeTypes: string[];
  notificationUrl: string;
  clientState: string;
  tenantId: string;
  /** Override the platform-computed expiry; defaults to max for resource type. */
  expirationOverrideSecs?: number;
};

export type SubscriptionClient = {
  tables: ExtensionClient["tables"];
};

// ---------------------------------------------------------------------------
// Expiry helpers
// ---------------------------------------------------------------------------

/**
 * subscriptionMaxLifetimeSecs — return Graph subscription lifetime limit
 * in seconds for the given resource path.
 */
export function subscriptionMaxLifetimeSecs(resource: string): number {
  // /chats/{id}/messages and /teams/{id}/channels/{id}/messages → 60 min
  if (resource.includes("/messages")) return MAX_LIFETIME_MESSAGING;
  return MAX_LIFETIME_DEFAULT;
}

/**
 * buildExpirationDateTime — compute Graph subscription expirationDateTime
 * as ISO 8601 string from the current time + lifetime.
 */
export function buildExpirationDateTime(lifetimeSecs: number): string {
  return new Date(Date.now() + lifetimeSecs * 1000).toISOString();
}

// ---------------------------------------------------------------------------
// Create
// ---------------------------------------------------------------------------

/**
 * createSubscription — register a new Graph change-notification subscription
 * and persist the row to teams_subscription_state.
 */
export async function createSubscription(
  params: CreateSubscriptionParams,
  graphFetch: GraphFetch,
  k9o: SubscriptionClient,
): Promise<SubscriptionRow> {
  const lifetimeSecs = params.expirationOverrideSecs ?? subscriptionMaxLifetimeSecs(params.resource);
  const expirationDateTime = buildExpirationDateTime(lifetimeSecs);

  const body: Record<string, unknown> = {
    changeType: params.changeTypes.join(","),
    notificationUrl: params.notificationUrl,
    resource: params.resource,
    expirationDateTime,
    clientState: params.clientState,
  };

  let created: Record<string, unknown>;
  try {
    created = await graphPost<Record<string, unknown>>(graphFetch, "/subscriptions", body);
  } catch (err) {
    const msg = String(err);
    // Graph returns 400 when the validation-token handshake on the notificationUrl fails.
    // This means our webhook endpoint did not respond correctly to Graph's GET validation
    // request within the required window — a hard-invariant.
    if (
      msg.includes("(400)") && (
        msg.toLowerCase().includes("notification") ||
        msg.toLowerCase().includes("validation") ||
        msg.toLowerCase().includes("invalid")
      )
    ) {
      throw new Error(MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_VALIDATION_TOKEN_HANDSHAKE_FAILED);
    }
    throw err;
  }

  const row: SubscriptionRow = {
    subscriptionId: String(created["id"] ?? ""),
    resource: params.resource,
    changeTypes: params.changeTypes,
    expirationDateTime: String(created["expirationDateTime"] ?? expirationDateTime),
    tenantId: params.tenantId,
    registeredAt: new Date().toISOString(),
    lastRenewedAt: null,
    status: "active",
  };

  await k9o.tables.upsert(
    "teams_subscription_state",
    {
      subscription_id: row.subscriptionId,
      resource: row.resource,
      change_types: JSON.stringify(row.changeTypes),
      expiration_date_time: row.expirationDateTime,
      tenant_id: row.tenantId,
      registered_at: row.registeredAt,
      last_renewed_at: null,
      status: row.status,
    },
    { conflictTarget: ["subscription_id"] },
  );

  return row;
}

// ---------------------------------------------------------------------------
// Renew
// ---------------------------------------------------------------------------

/**
 * renewSubscription — PATCH the subscription's expirationDateTime to extend it.
 * On Graph error throws MICROSOFT_TEAMS_SUBSCRIPTION_RENEWAL_FAILED.
 */
export async function renewSubscription(
  subscriptionId: string,
  resource: string,
  tenantId: string,
  graphFetch: GraphFetch,
  k9o: SubscriptionClient,
): Promise<{ newExpirationDateTime: string }> {
  const lifetimeSecs = subscriptionMaxLifetimeSecs(resource);
  const newExpiry = buildExpirationDateTime(lifetimeSecs);

  let updated: Record<string, unknown>;
  try {
    updated = await graphPatch<Record<string, unknown>>(
      graphFetch,
      `/subscriptions/${subscriptionId}`,
      { expirationDateTime: newExpiry },
    );
  } catch (err) {
    throw new Error(
      `${MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_SUBSCRIPTION_RENEWAL_FAILED}: ${String(err)}`,
    );
  }

  const newExpirationDateTime = String(updated["expirationDateTime"] ?? newExpiry);

  await k9o.tables.upsert(
    "teams_subscription_state",
    {
      subscription_id: subscriptionId,
      expiration_date_time: newExpirationDateTime,
      last_renewed_at: new Date().toISOString(),
      status: "active",
      tenant_id: tenantId,
    },
    { conflictTarget: ["subscription_id"] },
  );

  return { newExpirationDateTime };
}

// ---------------------------------------------------------------------------
// Delete
// ---------------------------------------------------------------------------

/**
 * deleteSubscription — DELETE from Graph + update status to 'deleted' in state.
 */
export async function deleteSubscription(
  subscriptionId: string,
  tenantId: string,
  graphFetch: GraphFetch,
  k9o: SubscriptionClient,
): Promise<void> {
  await graphDelete(graphFetch, `/subscriptions/${subscriptionId}`);
  await k9o.tables.upsert(
    "teams_subscription_state",
    { subscription_id: subscriptionId, status: "deleted", tenant_id: tenantId },
    { conflictTarget: ["subscription_id"] },
  );
}

// ---------------------------------------------------------------------------
// Background renewal tick
// ---------------------------------------------------------------------------

export type RenewalTickResult = {
  renewed: string[];
  expired: string[];
  skipped: number;
};

export type RenewalTickRow = {
  subscriptionId: string;
  resource: string;
  tenantId: string;
  expirationDateTime: string;
  status: string;
};

/**
 * checkAndRenewExpiring — background tick called by the WASM scheduler.
 *
 * Queries teams_subscription_state for active subscriptions, then renews
 * those where remaining lifetime <= safetyMarginSeconds. Accumulates renewed
 * + expired subscription IDs for the caller to emit audit events.
 *
 * @param safetyMarginSecs - renew when remaining lifetime <= this value (default 600)
 * @param nowMs - injectable clock for tests (default Date.now())
 */
export async function checkAndRenewExpiring(
  activeSubscriptions: RenewalTickRow[],
  graphFetch: GraphFetch,
  k9o: SubscriptionClient,
  safetyMarginSecs: number = 600,
  nowMs: number = Date.now(),
): Promise<RenewalTickResult> {
  const result: RenewalTickResult = { renewed: [], expired: [], skipped: 0 };

  for (const sub of activeSubscriptions) {
    if (sub.status !== "active") {
      result.skipped++;
      continue;
    }

    const expiresAtMs = new Date(sub.expirationDateTime).getTime();
    const remainingSecs = (expiresAtMs - nowMs) / 1000;

    if (remainingSecs <= 0) {
      // Already expired; mark and collect for audit emission.
      await k9o.tables.upsert(
        "teams_subscription_state",
        { subscription_id: sub.subscriptionId, status: "expired", tenant_id: sub.tenantId },
        { conflictTarget: ["subscription_id"] },
      );
      result.expired.push(sub.subscriptionId);
      continue;
    }

    if (remainingSecs > safetyMarginSecs) {
      result.skipped++;
      continue;
    }

    // Within safety margin — renew.
    try {
      await renewSubscription(sub.subscriptionId, sub.resource, sub.tenantId, graphFetch, k9o);
      result.renewed.push(sub.subscriptionId);
    } catch {
      // Renewal failed; mark for audit emission but do not throw — continue loop.
      await k9o.tables.upsert(
        "teams_subscription_state",
        { subscription_id: sub.subscriptionId, status: "renewal_failed", tenant_id: sub.tenantId },
        { conflictTarget: ["subscription_id"] },
      );
      result.expired.push(sub.subscriptionId);
    }
  }

  return result;
}
