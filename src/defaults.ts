/**
 * Code defaults for the non-boolean feature flags. The gateway's manifest schema only
 * accepts boolean `feature_flags` declarations, so these live here, not in the manifest.
 */
export const FEATURE_FLAG_DEFAULTS = {
  /** Max OAuth-connected tenants per project; -1 = unlimited. */
  max_tenants_per_project: 1,
  /** OAuth tenantId value: common | organizations | specific. */
  tenant_id_mode: "specific" as "common" | "organizations" | "specific",
  /** Allowlist subset of the standard event resources. */
  enabled_event_types: ["channel-messages", "chat-messages", "channel-lifecycle"] as readonly string[],
  /** Per-tenant outbound rate-limit ceiling; -1 = Graph-side limit applies. */
  outbound_api_rate_limit_per_minute: 60,
  /** Renew subscriptions when remaining lifetime <= this margin (seconds). */
  subscription_renewal_safety_margin_seconds: 600,
  /** Max concurrent Graph subscriptions per tenant. */
  max_subscriptions_per_tenant: 5,
  /** Per-tenant outbound messages/hour that triggers MC-gating; 0 = always; -1 = never. */
  mc_outbound_threshold_messages_per_hour: 0,
};

export type FeatureFlagDefaults = typeof FEATURE_FLAG_DEFAULTS;

/** Read a non-boolean flag from the runtime flags object, falling back to the code default. */
export function featureFlagDefault<K extends keyof FeatureFlagDefaults>(
  key: K,
  flags: Partial<FeatureFlagDefaults> | undefined,
): FeatureFlagDefaults[K] {
  const v = flags?.[key];
  return (v === undefined ? FEATURE_FLAG_DEFAULTS[key] : v) as FeatureFlagDefaults[K];
}
