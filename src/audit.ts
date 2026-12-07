/**
 * k9o-microsoft-teams — audit-event emission.
 *
 * Typed emitters for all audit events. Extension code calls these
 * functions; they delegate to k9o.audit.emit with the canonical
 * `extension.microsoft-teams.*` event-type namespace.
 *
 * Audit-vs-telemetry discipline:
 *   EXCLUDED from audit ledger (high volume / aggregated):
 *     - Per-message-notification materialisation
 *     - Per-subscription-renewal tick (surfaces as subscription.renewed summary)
 *   ALWAYS-emitted (forensic telemetry):
 *     - token.rotated / token.expired
 */

import type { ExtensionClient } from "@k9o/extension-runtime";

const NS = "extension.microsoft-teams";

export type AuditClient = ExtensionClient["audit"];

// ---------------------------------------------------------------------------
// Install lifecycle
// ---------------------------------------------------------------------------

export function emitInstallCompleted(audit: AuditClient, tenantId: string): Promise<void> {
  return audit.emit(`${NS}.install.completed`, { tenant_id: tenantId });
}

export function emitInstallRefreshed(audit: AuditClient, tenantId: string): Promise<void> {
  return audit.emit(`${NS}.install.refreshed`, { tenant_id: tenantId });
}

export function emitInstallRemoved(audit: AuditClient, tenantId: string): Promise<void> {
  return audit.emit(`${NS}.install.removed`, { tenant_id: tenantId });
}

// ---------------------------------------------------------------------------
// Webhook signature verification
// ---------------------------------------------------------------------------

export function emitWebhookSignatureValid(
  audit: AuditClient,
  subscriptionId: string,
  tenantId: string,
): Promise<void> {
  return audit.emit(`${NS}.webhook.signature_valid`, { subscription_id: subscriptionId, tenant_id: tenantId });
}

export function emitWebhookSignatureInvalid(
  audit: AuditClient,
  subscriptionId: string,
  tenantId: string,
): Promise<void> {
  return audit.emit(`${NS}.webhook.signature_invalid`, { subscription_id: subscriptionId, tenant_id: tenantId });
}

// ---------------------------------------------------------------------------
// Subscription lifecycle
// ---------------------------------------------------------------------------

export function emitSubscriptionCreated(
  audit: AuditClient,
  subscriptionId: string,
  resource: string,
  tenantId: string,
): Promise<void> {
  return audit.emit(`${NS}.subscription.created`, { subscription_id: subscriptionId, resource, tenant_id: tenantId });
}

export function emitSubscriptionRenewed(
  audit: AuditClient,
  subscriptionId: string,
  newExpirationDateTime: string,
  tenantId: string,
): Promise<void> {
  return audit.emit(`${NS}.subscription.renewed`, {
    subscription_id: subscriptionId,
    new_expiration_date_time: newExpirationDateTime,
    tenant_id: tenantId,
  });
}

export function emitSubscriptionExpiredUnrenewed(
  audit: AuditClient,
  subscriptionId: string,
  tenantId: string,
): Promise<void> {
  return audit.emit(`${NS}.subscription.expired_unrenewed`, { subscription_id: subscriptionId, tenant_id: tenantId });
}

export function emitSubscriptionDeleted(
  audit: AuditClient,
  subscriptionId: string,
  tenantId: string,
): Promise<void> {
  return audit.emit(`${NS}.subscription.deleted`, { subscription_id: subscriptionId, tenant_id: tenantId });
}

// ---------------------------------------------------------------------------
// Outbound API Maker-Checker lifecycle
// ---------------------------------------------------------------------------

export function emitOutboundApiProposed(
  audit: AuditClient,
  operation: string,
  tenantId: string,
): Promise<void> {
  return audit.emit(`${NS}.outbound_api.proposed`, { operation, tenant_id: tenantId });
}

export function emitOutboundApiApplied(
  audit: AuditClient,
  operation: string,
  tenantId: string,
): Promise<void> {
  return audit.emit(`${NS}.outbound_api.applied`, { operation, tenant_id: tenantId });
}

export function emitOutboundApiRejected(
  audit: AuditClient,
  operation: string,
  tenantId: string,
  reason: string,
): Promise<void> {
  return audit.emit(`${NS}.outbound_api.rejected`, { operation, tenant_id: tenantId, reason });
}

export function emitOutboundApiFailed(
  audit: AuditClient,
  operation: string,
  tenantId: string,
  errorCode: string,
): Promise<void> {
  return audit.emit(`${NS}.outbound_api.failed`, { operation, tenant_id: tenantId, error_code: errorCode });
}

// ---------------------------------------------------------------------------
// Token lifecycle (ALWAYS-emitted — forensic telemetry)
// ---------------------------------------------------------------------------

export function emitTokenRotated(audit: AuditClient, tenantId: string): Promise<void> {
  return audit.emit(`${NS}.token.rotated`, { tenant_id: tenantId });
}

export function emitTokenExpired(audit: AuditClient, tenantId: string): Promise<void> {
  return audit.emit(`${NS}.token.expired`, { tenant_id: tenantId });
}

// ---------------------------------------------------------------------------
// Sync backfill
// ---------------------------------------------------------------------------

export function emitBackfillStarted(
  audit: AuditClient,
  resourceType: string,
  tenantId: string,
): Promise<void> {
  return audit.emit(`${NS}.sync.backfill_started`, { resource_type: resourceType, tenant_id: tenantId });
}

export function emitBackfillCompleted(
  audit: AuditClient,
  resourceType: string,
  tenantId: string,
  eventsProcessed: number,
): Promise<void> {
  return audit.emit(`${NS}.sync.backfill_completed`, {
    resource_type: resourceType,
    tenant_id: tenantId,
    events_processed: eventsProcessed,
  });
}

export function emitBackfillFailed(
  audit: AuditClient,
  resourceType: string,
  tenantId: string,
  reason: string,
): Promise<void> {
  return audit.emit(`${NS}.sync.backfill_failed`, { resource_type: resourceType, tenant_id: tenantId, reason });
}
