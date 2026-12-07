/**
 * k9o-microsoft-teams — Microsoft Teams OAuth + Graph change notifications connector.
 *
 * Pattern B (Anchor-class): Microsoft Identity Platform v2.0 OAuth install flow +
 * Graph change notification receiver with clientState verification + bidirectional
 * sync of channel messages / chat messages / channels / meetings to project tables.
 * WASM runtime. Schema-owning (event ledger + subscription state registry +
 * 5 materialised entity tables + sync state = 8 tables total).
 *
 * Slug: "microsoft-teams" (the customer-facing name; the repository is k9o-microsoft-teams).
 *
 * Microsoft Graph change notifications deliver resource-level events for Teams
 * channel messages, chat messages, channels, team membership, and online meetings.
 * clientState is used for per-subscription integrity verification (constant-time
 * comparison; ciphertext stored in Kibo).
 *
 * Webhook ingress scheme: microsoft-graph-change-notification
 * (validation-token handshake on subscription create + per-notification
 * clientState opaque verifier).
 *
 * Surfaces:
 *   - Runtime API `/extensions/microsoft-teams` — install / OAuth callback /
 *     notification receiver / outbound API / subscription management.
 *     (OpenAPI spec at ./openapi.yaml)
 *   - Background logic (WASM) — subscription renewal + token refresh + backfill.
 *   - Console UI — connection and sync page, a Console-framed iframe (read-only; the Console owns connect/install).
 *   - Function `host` — serves the Console BFF route `GET /sync/status`.
 *
 * Schema (k9o_<proj_id>_ext_microsoft_teams):
 *   - teams_events: raw event ledger
 *   - teams_subscription_state: Graph subscription registry + expiry tracking
 *   - teams_workspaces: materialised Team (workspace) entity
 *   - teams_channels: materialised Channel entity
 *   - teams_messages: channel/chat message events
 *   - teams_meetings: materialised OnlineMeeting entity
 *   - teams_sync_state: per-tenant sync cursor + token state
 *
 * Feature flags: boolean flags are declared in feature_flags[]; non-boolean defaults
 * live in src/defaults.ts (FEATURE_FLAG_DEFAULTS). Never tier names.
 */

import type { Manifest } from "@k9o/extension-manifest";
import { MANIFEST_VERSION_V2_LAUNCH } from "@k9o/extension-manifest";

type WebhookIngressEntry = { signatureScheme: string };

/**
 * FeatureFlagDeclaration.
 * Defined inline until @k9o/extension-manifest exports the type.
 * scope: "project" = customer-overridable per install |
 *        "extension" = extension-author-controlled default |
 *        "runtime" = platform-tier-injected (behaves as "extension" at v2 launch).
 * default: boolean only at v2 launch; non-boolean types are v2.x forward-binding.
 */
type FeatureFlagDeclaration = {
  key: string;
  default: boolean;
  description: string;
  scope: "project" | "extension" | "runtime";
};

type ManifestWithExtensions = Omit<Manifest, "requires"> & {
  readonly requires: ReadonlyArray<{
    readonly role: string;
    readonly shape: "oauth2_authorization_code";
    readonly credential_source: "install";
    readonly issuer: "microsoft";
    readonly destination_hosts: readonly string[];
    readonly oauth: { readonly provider: "microsoft"; readonly scopes: readonly string[] };
  }>;
  readonly messaging_provider: { readonly channels: readonly ["chat"]; readonly send_function: string };
  readonly webhookIngress?: readonly WebhookIngressEntry[];
  readonly feature_flags?: readonly FeatureFlagDeclaration[];
};

export const manifest: ManifestWithExtensions = {
  manifest_version: MANIFEST_VERSION_V2_LAUNCH,
  slug: "microsoft-teams",
  name: "Microsoft Teams",
  version: "1.4.8",
  publisher: {
    name: "Kilimanjaro",
    url: "https://kilimanjaro.dev"
  },
  description:
    "Shows the sync state of one connected Microsoft tenant on a read-only Console page: counts of teams, channels, messages and meetings, subscription health, and events by type. Also sends plain-text chat messages to a Teams chat or channel, sent as the connected account.",
  // The chat send: one `authenticated_send` to graph.microsoft.com per recipient. Core holds the delegated token.
  messaging_provider: { channels: ["chat"], send_function: "host" },
  requires: [
    {
      role: "teams-user",
      shape: "oauth2_authorization_code",
      credential_source: "install",
      issuer: "microsoft",
      destination_hosts: ["graph.microsoft.com"],
      oauth: { provider: "microsoft", scopes: ["offline_access", "ChatMessage.Send", "ChannelMessage.Send"] },
    },
  ],
  permissions: [
    { domain: "egress", action: "authenticated_send", qualifier: ["teams-user"] },
    // No documents, collections, attributes or webhooks grants. The function this release ships serves only the Console's read-only sync-status route and calls none of them; a webhook subscription needs a declared verification scheme and a handler first.
    // tables read on _self: the sync-status route reads this extension's own tables.
    { domain: "tables", action: "read", qualifier: "_self" },
    { domain: "tables", action: "schema", qualifier: "_self" },
  ],
  external_endpoints: [
    {
      method: "GET",
      path: "/sync/status",
      auth: "operator-jwt",
      min_role: "PROJECT_VIEWER",
      description: "Connection and sync state of one connected Microsoft tenant for the Console page: counts, subscription health, events by type. Makes no Microsoft Graph call.",
    },
  ],
  surfaces: {
    // The Console frames one page (`bun run build:iframe` -> static/iframe/console/) for the sync state route.
    // The Console owns connect/install, so the page has no install wizard. `bundle` is required by the SDK's manifest
    // type and is not built or served.
    console: {
      routes: ["/extensions-admin/microsoft-teams/tenants/:tenant_id/state"],
      bundle: "./dist/console.js",
      iframe_path: "iframe/console/index.html",
    },
    // `function` names the sandbox function that hosts the Console BFF route.
    runtime_api: { spec: "./openapi.yaml", function: "host" },
    background_logic: {
      runtime_tier: "wasm",
      functions: [
        {
          name: "host",
          runtime: "bun",
          tier: "sandbox",
          entry_point: "function/main.ts",
          description: "Serves the Console's read-only sync-status route; reads microsoft-teams tables, calls no vendor API.",
        },
      ],
    },
  },
  schema: {
    tables: [
      "teams_events",
      "teams_subscription_state",
      "teams_workspaces",
      "teams_channels",
      "teams_messages",
      "teams_meetings",
      "teams_sync_state",
    ],
    migrations: "./migrations/",
  },
  // Personal data, one entry per table. No table keeps a person's Microsoft id or name: the packaged
  // function writes no table. A membership notification names the membership record, not the person, so no member
  // table is kept.
  // teams_events keeps parsed fields only (no notification body).
  personal_data: [
    { table: "teams_events", no_personal_data: true },
    { table: "teams_subscription_state", no_personal_data: true },
    { table: "teams_workspaces", no_personal_data: true },
    { table: "teams_channels", no_personal_data: true },
    { table: "teams_messages", no_personal_data: true },
    { table: "teams_meetings", no_personal_data: true },
    { table: "teams_sync_state", no_personal_data: true },
  ],
  attribution: {
    built_by: "kilimanjaro",
    featured: true,
  },
  // Boolean flags only (gateway's closed schema). Non-boolean defaults live in src/defaults.ts
  // (FEATURE_FLAG_DEFAULTS).
  feature_flags: [
    {
      key: "transparency_anchor_emit_enabled",
      default: false,
      description: "Include this project's Teams events in the Transparency Anchor chain-hash. Nothing in the extension reads this flag.",
      scope: "project",
    },
    {
      key: "custody_mode_mandatory",
      default: false,
      description: "Require BYOK/HYOK custody mode for Microsoft Identity Platform token storage. Nothing in the extension reads this flag.",
      scope: "runtime",
    },
    {
      key: "adaptive_card_outbound_enabled",
      default: true,
      description: "Enable outbound Adaptive Card composition (vs plain-text-only outbound messages). Nothing in the extension reads this flag.",
      scope: "project",
    },
    {
      key: "online_meeting_orchestration_enabled",
      default: false,
      description: "Enable outbound online-meeting creation and management via Graph. Nothing in the extension reads this flag.",
      scope: "project",
    },
    {
      key: "audit_per_message_event_enabled",
      default: false,
      description: "Opt-in per-message-event audit-ledger entries (high-volume; disabled by default). Nothing in the extension reads this flag.",
      scope: "project",
    },
  ] as const satisfies readonly FeatureFlagDeclaration[],

  listing: {
    tagline: "Teams sync state, and chat sends.",
    description: `**Send chat messages to Microsoft Teams, and see the connection and sync state.** A message goes to one chat, written as its chat id, or one channel, written \`<team id>/<channel id>\`, as plain text. Messages are sent as the account that connected the extension, so they appear in Teams under that person's name. The extension does not store the recipient or the text.

**Connection and sync state.** The extension serves one read-only route, \`GET /sync/status\`, and the Console page **Connection and sync** that shows it. For one connected Microsoft (Entra) tenant it returns counts of teams, channels, messages and meetings, the health and expiry of its Microsoft Graph change-notification subscriptions, the access-token expiry time, and event totals by type. It reads only this extension's own tables in your project, makes no Microsoft Graph call, and returns no tokens, secrets, message text or raw rows.

The extension creates seven tables in your project (\`teams_events\`, \`teams_subscription_state\`, \`teams_workspaces\`, \`teams_channels\`, \`teams_messages\`, \`teams_meetings\`, \`teams_sync_state\`) and the route reads them. The route answers \`404 not_found\` for a tenant that has no \`teams_sync_state\` row. The served function writes no row.`,
    categories_secondary: ["collaboration", "productivity", "communication"],
    keywords: ["microsoft-teams", "teams", "sync-status", "subscriptions", "console"],
    documentation_url: "https://github.com/k9o-community/k9o-microsoft-teams/docs/",
  } as Manifest["listing"] & {
    readonly appIconUrl?: string;
    readonly bannerUrl?: string;
    readonly previewUrls?: readonly string[];
  },
};
