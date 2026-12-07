import { readdirSync, readFileSync } from "node:fs";
import { describe, expect, test, beforeEach } from "bun:test";
import { manifest } from "../manifest.ts";
import { FEATURE_FLAG_DEFAULTS, featureFlagDefault } from "../src/defaults.ts";
import {
  installStart,
  installComplete,
  uninstall,
  handleNotifications,
  processNotification,
  verifyClientState,
  normaliseNotification,
  isValidationRequest,
  type InstallStartPayload,
} from "../src/main.ts";
import {
  authorizationUrl,
  tenantIdFromIdToken,
  type OAuthConfig,
} from "../src/oauth.ts";
import {
  classifyResourceType,
  extractChannelMessageRow,
  extractChatMessageRow,
  type NormalisedNotification,
} from "../src/webhook.ts";
import { createExtensionClient as _createExtensionClient } from "@k9o/extension-runtime";
// Module imports
import { makeGraphFetch, graphPost } from "../src/graph.ts";
import {
  emitInstallCompleted,
  emitWebhookSignatureInvalid,
  emitSubscriptionCreated,
  emitSubscriptionRenewed,
  emitTokenRotated,
  emitOutboundApiApplied,
} from "../src/audit.ts";
import {
  appendEventLedger,
  materialiseMessage,
  materialiseChannel,
  materialiseUser,
  materialiseMeeting,
  materialiseNotification,
} from "../src/materialise.ts";
import {
  subscriptionMaxLifetimeSecs,
  buildExpirationDateTime,
  createSubscription,
  renewSubscription,
  checkAndRenewExpiring,
  type RenewalTickRow,
} from "../src/subscriptions.ts";
import { shouldRotate, rotateAccessToken } from "../src/token.ts";
import {
  postChannelMessage,
  sendAdaptiveCard,
  createMeeting,
  addMember,
  getSyncState,
} from "../src/outbound.ts";

// The egress proxy marks every pass-through of an UPSTREAM response (`x-k9o-egress: proxied`); the SDK
// throws an unmarked non-2xx as a proxy-originated KError instead. These mocks stand in for the proxy
// AND the upstream, so mark each response the way the real proxy would.
const createExtensionClient: typeof _createExtensionClient = (opts) => {
  const fetchFn = opts?.fetchFn;
  if (fetchFn === undefined) return _createExtensionClient(opts);
  const marked = (async (...a: Parameters<typeof fetch>) => {
    const res = await fetchFn(...a);
    if (res.headers.has("x-k9o-egress")) return res;
    const headers = new Headers(res.headers);
    headers.set("x-k9o-egress", "proxied");
    return new Response(res.body, { status: res.status, statusText: res.statusText, headers });
  }) as typeof fetch;
  return _createExtensionClient({ ...opts, fetchFn: marked });
};

const TEST_CTX = {
  pluginToken: "tok_test_ms_teams",
  baseUrl: "https://api.k9o.test/v2",
  projectId: "proj_test_ms_teams",
  projectSlug: "test-microsoft-teams",
  extensionSlug: "microsoft-teams",
} as const;

const TEST_OAUTH_CONFIG: OAuthConfig = {
  clientId: "aaaabbbb-cccc-dddd-eeee-ffffaaaabbbb",
  clientSecret: "ms-test-client-secret-cafebabe",
  redirectUri: "https://api.k9o.io/v2/projects/proj_test/extensions/k9o-microsoft-teams/oauth/callback",
  scopes: [
    "https://graph.microsoft.com/ChannelMessage.Send",
    "https://graph.microsoft.com/Chat.ReadWrite",
    "offline_access",
  ],
  tenantId: "common",
};

const TEST_CLIENT_STATE = "cs-microsoft-teams-cafebabe-0123456789";

function makeMsFetch(opts: {
  tokenStatus?: number;
  tokenBody?: object;
} = {}): {
  fetchFn: typeof globalThis.fetch;
  calls: { url: string; body: unknown; headers: Record<string, string> }[];
} {
  const calls: { url: string; body: unknown; headers: Record<string, string> }[] = [];
  let kiboEncrypts = 0;

  const fetchFn = async (input: string | URL | Request, init?: RequestInit) => {
    const url = typeof input === "string" ? input : String(input);
    let body: unknown;
    if (init?.body) {
      const raw = String(init.body);
      try { body = JSON.parse(raw); } catch { body = raw; }
    }
    const headers = (init?.headers ?? {}) as Record<string, string>;
    calls.push({ url, body, headers });

    if (url.includes("/kibo/encrypt")) {
      kiboEncrypts++;
      return new Response(
        JSON.stringify({
          data: { ciphertext: `ct_${kiboEncrypts}`, keyId: "key_mst" },
          meta: { cursor: null, subscription: null, idempotency: null, warnings: null },
        }),
        { status: 200 },
      );
    }
    if (url.includes("/kibo/decrypt")) {
      return new Response(
        JSON.stringify({
          data: { plaintext: btoa(TEST_CLIENT_STATE) },
          meta: { cursor: null, subscription: null, idempotency: null, warnings: null },
        }),
        { status: 200 },
      );
    }
    if (url.includes("/egress")) {
      return new Response(
        JSON.stringify(
          opts.tokenBody ?? {
            access_token: "ms-test-access-token-eyJ",
            refresh_token: "ms-test-refresh-token-0.A",
            expires_in: 3600,
            token_type: "Bearer",
            scope: "https://graph.microsoft.com/ChannelMessage.Send offline_access",
          },
        ),
        { status: opts.tokenStatus ?? 200 },
      );
    }
    if (url.includes("/tables/")) {
      return new Response(JSON.stringify({ data: { rows: [], rowCount: 1 }, meta: { cursor: null } }), { status: 200 });
    }
    return new Response(JSON.stringify({}), { status: 200 });
  };

  return { fetchFn: fetchFn as typeof globalThis.fetch, calls };
}

beforeEach(() => { uninstall(); });

// ---------------------------------------------------------------------------
// Manifest
// ---------------------------------------------------------------------------

describe("k9o-microsoft-teams manifest", () => {
  test("slug is 'microsoft-teams'", () => {
    expect(manifest.slug).toBe("microsoft-teams");
  });

  test("attribution.built_by is 'kilimanjaro'", () => {
    expect(manifest.attribution?.built_by).toBe("kilimanjaro");
  });

  test("declares schema with 7 owned tables", () => {
    expect(manifest.schema?.tables).toHaveLength(7);
    expect(manifest.schema?.tables).not.toContain("teams_users");
    expect(manifest.schema?.tables).toContain("teams_events");
    expect(manifest.schema?.tables).toContain("teams_subscription_state");
    expect(manifest.schema?.tables).toContain("teams_workspaces");
    expect(manifest.schema?.tables).toContain("teams_channels");
    expect(manifest.schema?.tables).toContain("teams_messages");
    expect(manifest.schema?.tables).toContain("teams_meetings");
    expect(manifest.schema?.tables).toContain("teams_sync_state");
  });

  test("🔴 declares no webhooks grant (no function ships and no verification scheme is declared)", () => {
    expect(manifest.permissions.some((p) => p.domain === "webhooks")).toBe(false);
  });

  test("pricing is flat_rate $0/mo per project (Anchor-class baseline)", () => {
    expect(manifest.pricing).toBeUndefined(); // a $0 flat rate is refused by the catalogue signer (amount_usd must be positive): free until priced
  });

  test("attribution.featured is true (Anchor-class)", () => {
    const attr = manifest.attribution as unknown as { featured?: boolean };
    expect(attr?.featured).toBe(true);
  });

  test("surfaces.console declares only the tenants/:tenant_id/state route, served by the iframe (the Console owns install)", () => {
    const console = manifest.surfaces?.console as unknown as { routes?: string[]; iframe_path?: string } | null;
    expect(console).not.toBeNull();
    expect(console?.routes).toEqual(["/extensions-admin/microsoft-teams/tenants/:tenant_id/state"]);
    expect(console?.iframe_path).toBe("iframe/console/index.html");
  });

  test("surfaces.background_logic runtime_tier is wasm", () => {
    expect(manifest.surfaces?.background_logic?.runtime_tier).toBe("wasm");
  });

  test("feature_flags[] declares 5 boolean flags", () => {
    const flags = (manifest as unknown as { feature_flags?: { key: string; default: boolean; scope: string }[] }).feature_flags;
    expect(flags).toBeDefined();
    expect(Array.isArray(flags)).toBe(true);
    const keys = flags!.map((f) => f.key);
    expect(keys).toContain("transparency_anchor_emit_enabled");
    expect(keys).toContain("custody_mode_mandatory");
    expect(keys).toContain("adaptive_card_outbound_enabled");
    expect(keys).toContain("online_meeting_orchestration_enabled");
    expect(keys).toContain("audit_per_message_event_enabled");
    // All declared flags must be boolean defaults
    for (const f of flags!) {
      expect(typeof f.default).toBe("boolean");
    }
    // Scope must be one of the three canonical values
    const validScopes = new Set(["project", "extension", "runtime"]);
    for (const f of flags!) {
      expect(validScopes.has(f.scope)).toBe(true);
    }
  });

  test("runtime_api carries no prefix (the platform fixes the mount)", () => {
    expect(JSON.stringify(manifest.surfaces?.runtime_api)).not.toContain('"prefix"');
    expect(JSON.stringify(manifest)).not.toContain('"prefix"');
  });

  test("no webhookIngress and no hooks: the handler code is present but unwired", () => {
    // Wiring it needs a gateway verifier for the "microsoft-graph-change-notification" scheme
    // (validationToken echo handshake + clientState equality), plus path/signingSecretRef/enabled.
    const m = manifest as unknown as { webhookIngress?: unknown; hooks?: unknown };
    expect(m.webhookIngress).toBeUndefined();
    expect(m.hooks).toBeUndefined();
  });

  test("manifest has no featureFlags key; code defaults equal the old non-boolean values", () => {
    expect(manifest as object).not.toHaveProperty("featureFlags");
    expect(FEATURE_FLAG_DEFAULTS).toEqual({
      max_tenants_per_project: 1,
      tenant_id_mode: "specific",
      enabled_event_types: ["channel-messages", "chat-messages", "channel-lifecycle"],
      outbound_api_rate_limit_per_minute: 60,
      subscription_renewal_safety_margin_seconds: 600,
      max_subscriptions_per_tenant: 5,
      mc_outbound_threshold_messages_per_hour: 0,
    });
    expect(featureFlagDefault("max_tenants_per_project", {})).toBe(1);
    expect(featureFlagDefault("max_tenants_per_project", { max_tenants_per_project: 3 })).toBe(3);
  });
});

// ---------------------------------------------------------------------------
// OAuth helpers
// ---------------------------------------------------------------------------

describe("k9o-microsoft-teams authorizationUrl", () => {
  test("builds authorize URL against login.microsoftonline.com with tenantId", () => {
    const url = authorizationUrl(TEST_OAUTH_CONFIG, "state-xyz");
    expect(url.startsWith("https://login.microsoftonline.com/common/oauth2/v2.0/authorize?")).toBe(true);
    expect(url).toContain(`client_id=${TEST_OAUTH_CONFIG.clientId}`);
    expect(url).toContain("state=state-xyz");
    expect(url).toContain("response_type=code");
  });

  test("encodes scopes space-separated in URL", () => {
    const url = authorizationUrl(TEST_OAUTH_CONFIG, "s");
    // URLSearchParams encodes spaces as + or %20
    expect(url).toContain("scope=");
    expect(url).toContain("offline_access");
  });

  test("uses specific tenantId when provided", () => {
    const url = authorizationUrl(
      { ...TEST_OAUTH_CONFIG, tenantId: "12345678-abcd-ef01-2345-67890abcdef0" },
      "s",
    );
    expect(url).toContain("login.microsoftonline.com/12345678-abcd-ef01-2345-67890abcdef0/oauth2");
  });

  test("defaults to 'common' tenant when tenantId omitted", () => {
    const { tenantId: _, ...configWithoutTenant } = TEST_OAUTH_CONFIG;
    const url = authorizationUrl(configWithoutTenant, "s");
    expect(url).toContain("login.microsoftonline.com/common/oauth2");
  });
});

// ---------------------------------------------------------------------------
// installStart
// ---------------------------------------------------------------------------

describe("k9o-microsoft-teams installStart", () => {
  function makePayload(): InstallStartPayload {
    return {
      config: {
        MS_TEAMS_CLIENT_ID: TEST_OAUTH_CONFIG.clientId,
        MS_TEAMS_CLIENT_SECRET: TEST_OAUTH_CONFIG.clientSecret,
        MS_TEAMS_REDIRECT_URI: TEST_OAUTH_CONFIG.redirectUri,
        MS_TEAMS_GRAPH_CLIENT_STATE: TEST_CLIENT_STATE,
        MS_TEAMS_SCOPES: TEST_OAUTH_CONFIG.scopes,
        MS_TEAMS_TENANT_ID: "common",
      },
      state: "state-test-001",
    };
  }

  test("encrypts the graphClientState and returns Microsoft authorize URL", async () => {
    const { fetchFn, calls } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });

    const result = await installStart(makePayload(), client);

    expect(result.authorizationUrl).toContain("login.microsoftonline.com");
    expect(result.authorizationUrl).toContain("oauth2/v2.0/authorize");
    expect(result.authorizationUrl).toContain("state=state-test-001");

    const encryptCall = calls.find((c) => String(c.url).includes("/kibo/encrypt"));
    expect(encryptCall).toBeDefined();
    expect(atob((encryptCall?.body as { plaintext: string }).plaintext)).toBe(TEST_CLIENT_STATE);
  });

  test("throws when MS_TEAMS_CLIENT_ID is missing", async () => {
    const { fetchFn } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });
    const payload = makePayload();
    payload.config.MS_TEAMS_CLIENT_ID = "";
    await expect(installStart(payload, client)).rejects.toThrow("MS_TEAMS_CLIENT_ID is required");
  });

  test("throws when MS_TEAMS_GRAPH_CLIENT_STATE is missing", async () => {
    const { fetchFn } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });
    const payload = makePayload();
    payload.config.MS_TEAMS_GRAPH_CLIENT_STATE = "";
    await expect(installStart(payload, client)).rejects.toThrow("MS_TEAMS_GRAPH_CLIENT_STATE is required");
  });

  test("throws when MS_TEAMS_SCOPES is empty", async () => {
    const { fetchFn } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });
    const payload = makePayload();
    payload.config.MS_TEAMS_SCOPES = [];
    await expect(installStart(payload, client)).rejects.toThrow("at least one scope");
  });
});

// ---------------------------------------------------------------------------
// installComplete
// ---------------------------------------------------------------------------

describe("k9o-microsoft-teams installComplete", () => {
  async function setupInstalled(client: ReturnType<typeof createExtensionClient>) {
    await installStart(
      {
        config: {
          MS_TEAMS_CLIENT_ID: TEST_OAUTH_CONFIG.clientId,
          MS_TEAMS_CLIENT_SECRET: TEST_OAUTH_CONFIG.clientSecret,
          MS_TEAMS_REDIRECT_URI: TEST_OAUTH_CONFIG.redirectUri,
          MS_TEAMS_GRAPH_CLIENT_STATE: TEST_CLIENT_STATE,
          MS_TEAMS_SCOPES: TEST_OAUTH_CONFIG.scopes,
        },
        state: "s",
      },
      client,
    );
  }

  test("exchanges code, encrypts tokens, returns scope", async () => {
    const { fetchFn, calls } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });

    await setupInstalled(client);
    const result = await installComplete({ code: "auth-code-ms-test", state: "s" }, client);

    expect(result.installed).toBe(true);
    expect(result.scope).toContain("offline_access");

    // installStart: 1 encrypt (clientState); installComplete: 2 encrypts (access + refresh) = 3 total
    const encryptCalls = calls.filter((c) => String(c.url).includes("/kibo/encrypt"));
    expect(encryptCalls).toHaveLength(3);
  });

  const TID = "11111111-2222-3333-4444-555555555555";
  const idToken = (claims: Record<string, unknown>) => `h.${Buffer.from(JSON.stringify(claims)).toString("base64url")}.s`;
  const withIdToken = (tok: string) => ({
    access_token: "a", refresh_token: "r", expires_in: 3600, token_type: "Bearer",
    scope: "openid offline_access https://graph.microsoft.com/ChannelMessage.Send", id_token: tok,
  });
  const syncStateWrites = (calls: { url: string; body: unknown }[]) => calls.filter((c) => String(c.url).includes("/tables/teams_sync_state"));

  test("writes the teams_sync_state row keyed on the id_token's tid, keeping installed_at on reinstall", async () => {
    const { fetchFn, calls } = makeMsFetch({ tokenBody: withIdToken(idToken({ tid: TID.toUpperCase() })) });
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });
    await setupInstalled(client);
    await installComplete({ code: "c", state: "s" }, client);
    const writes = syncStateWrites(calls);
    expect(writes).toHaveLength(1);
    const body = writes[0]!.body as { values: Record<string, unknown>; conflictTarget: string[]; update?: string[] };
    expect(body.values["tenant_id"]).toBe(TID);
    expect(body.values["scope"]).toContain("openid");
    expect(typeof body.values["token_expires_at"]).toBe("number");
    expect(body.values).not.toHaveProperty("installed_at");
    expect(body.conflictTarget).toEqual(["tenant_id"]);
    expect(body.update).toEqual(["scope", "token_expires_at"]);
  });

  test("writes no sync-state row when no tenant is known (no id_token, tenant 'common')", async () => {
    const { fetchFn, calls } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });
    await setupInstalled(client);
    await installComplete({ code: "c", state: "s" }, client);
    expect(syncStateWrites(calls)).toHaveLength(0);
  });

  test("an id_token whose tid is not a GUID is ignored", async () => {
    const { fetchFn, calls } = makeMsFetch({ tokenBody: withIdToken(idToken({ tid: "common" })) });
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });
    await setupInstalled(client);
    await installComplete({ code: "c", state: "s" }, client);
    expect(syncStateWrites(calls)).toHaveLength(0);
  });

  test("tenantIdFromIdToken: valid, lower-cased, and every malformed shape gives undefined", () => {
    expect(tenantIdFromIdToken(idToken({ tid: TID.toUpperCase() }))).toBe(TID);
    for (const bad of [undefined, null, 5, "", "nodots", "a.%%%.c", "a.bm90LWpzb24.c", idToken({}), idToken({ tid: 7 })]) {
      expect(tenantIdFromIdToken(bad)).toBeUndefined();
    }
  });

  test("throws if called before installStart", async () => {
    const { fetchFn } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });
    await expect(installComplete({ code: "x", state: "s" }, client)).rejects.toThrow(
      "installStart must be called first",
    );
  });

  test("propagates Microsoft HTTP 4xx token error", async () => {
    const { fetchFn } = makeMsFetch({
      tokenStatus: 400,
      tokenBody: { error: "invalid_grant", error_description: "AADSTS70011: The provided request must include a 'response_type' input parameter." },
    });
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });

    await setupInstalled(client);
    await expect(installComplete({ code: "bad-code", state: "s" }, client)).rejects.toThrow(
      "invalid_grant",
    );
  });
});

// ---------------------------------------------------------------------------
// verifyClientState
// ---------------------------------------------------------------------------

describe("k9o-microsoft-teams verifyClientState", () => {
  test("returns true for matching clientState strings", () => {
    expect(verifyClientState("my-secret-state-abc", "my-secret-state-abc")).toBe(true);
  });

  test("returns false for mismatched clientState", () => {
    expect(verifyClientState("my-secret-state-abc", "my-secret-state-xyz")).toBe(false);
  });

  test("returns false for different-length strings", () => {
    expect(verifyClientState("abc", "abcd")).toBe(false);
  });

  test("returns false when either string is empty", () => {
    expect(verifyClientState("", "some-state")).toBe(false);
    expect(verifyClientState("some-state", "")).toBe(false);
  });
});

// ---------------------------------------------------------------------------
// Validation request detection
// ---------------------------------------------------------------------------

describe("k9o-microsoft-teams validation request", () => {
  test("isValidationRequest returns true when validationToken present", () => {
    expect(isValidationRequest({ validationToken: "some-encoded-token" })).toBe(true);
  });

  test("isValidationRequest returns false when validationToken absent", () => {
    expect(isValidationRequest({ someOtherParam: "value" })).toBe(false);
    expect(isValidationRequest({})).toBe(false);
  });

  test("handleNotifications returns validationToken for subscription validation POST", async () => {
    const { fetchFn } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });

    const result = await handleNotifications(
      { query: { validationToken: "abc123encoded" }, headers: {}, notifications: [] },
      client,
    );
    expect("validationToken" in result).toBe(true);
    if ("validationToken" in result) {
      expect(result.validationToken).toBe("abc123encoded");
    }
  });
});

// ---------------------------------------------------------------------------
// Resource type classification + normalisation
// ---------------------------------------------------------------------------

describe("k9o-microsoft-teams classifyResourceType", () => {
  test("classifies channel message URI correctly", () => {
    expect(classifyResourceType("/teams/team-id/channels/channel-id/messages/msg-id")).toBe("channel_message");
  });

  test("classifies chat message URI correctly", () => {
    expect(classifyResourceType("/chats/chat-id/messages/msg-id")).toBe("chat_message");
  });

  test("classifies channel (no messages) URI correctly", () => {
    expect(classifyResourceType("/teams/team-id/channels/channel-id")).toBe("channel");
  });

  test("classifies team member URI correctly", () => {
    expect(classifyResourceType("/teams/team-id/members/member-id")).toBe("team_member");
  });

  test("classifies onlineMeetings URI correctly", () => {
    expect(classifyResourceType("/users/user-id/onlineMeetings/meeting-id")).toBe("online_meeting");
  });

  test("returns unknown for unrecognised resource URI", () => {
    expect(classifyResourceType("/drives/drive-id/items/item-id")).toBe("unknown");
  });
});

describe("k9o-microsoft-teams normaliseNotification", () => {
  test("extracts notificationId, subscriptionId, changeType, tenantId, clientState", () => {
    const n = normaliseNotification({
      id: "notif-uuid-001",
      subscriptionId: "sub-uuid-001",
      changeType: "created",
      resource: "/teams/team-aaa/channels/channel-bbb/messages/msg-ccc",
      tenantId: "tenant-uuid-001",
      clientState: TEST_CLIENT_STATE,
      resourceData: { "@odata.type": "#microsoft.graph.chatMessage", id: "msg-ccc" },
    });
    expect(n.notificationId).toBe("notif-uuid-001");
    expect(n.subscriptionId).toBe("sub-uuid-001");
    expect(n.changeType).toBe("created");
    expect(n.resourceType).toBe("channel_message");
    expect(n.tenantId).toBe("tenant-uuid-001");
    expect(n.clientState).toBe(TEST_CLIENT_STATE);
    expect(n.resourceDataId).toBe("msg-ccc");
  });

  test("unknown changeType falls back to 'unknown'", () => {
    const n = normaliseNotification({ id: "x", changeType: "subscriptionRemoved", resource: "" });
    expect(n.changeType).toBe("unknown");
  });

  test("resourceId is last path segment", () => {
    const n = normaliseNotification({
      id: "x",
      changeType: "created",
      resource: "/chats/chat-id/messages/the-message-id",
    });
    expect(n.resourceId).toBe("the-message-id");
  });
});

// ---------------------------------------------------------------------------
// Entity extractors
// ---------------------------------------------------------------------------

describe("k9o-microsoft-teams entity extractors", () => {
  const channelMsgNotification: NormalisedNotification = {
    notificationId: "notif-ch-001",
    subscriptionId: "sub-001",
    changeType: "created",
    resource: "/teams/team-aaa-111/channels/channel-bbb-222/messages/msg-ccc-333",
    resourceType: "channel_message",
    resourceId: "msg-ccc-333",
    tenantId: "tenant-001",
    clientState: TEST_CLIENT_STATE,
    resourceDataId: "msg-ccc-333",
    payload: {},
    receivedAtMs: 1700000010000,
  };

  const chatMsgNotification: NormalisedNotification = {
    notificationId: "notif-chat-001",
    subscriptionId: "sub-002",
    changeType: "updated",
    resource: "/chats/chat-ddd-444/messages/msg-eee-555",
    resourceType: "chat_message",
    resourceId: "msg-eee-555",
    tenantId: "tenant-001",
    clientState: TEST_CLIENT_STATE,
    resourceDataId: "msg-eee-555",
    payload: {},
    receivedAtMs: 1700000020000,
  };

  test("extractChannelMessageRow extracts teamId + channelId + messageId", () => {
    const row = extractChannelMessageRow(channelMsgNotification);
    expect(row).not.toBeNull();
    expect(row?.teamId).toBe("team-aaa-111");
    expect(row?.channelId).toBe("channel-bbb-222");
    expect(row?.messageId).toBe("msg-ccc-333");
    expect(row?.changeType).toBe("created");
    expect(row?.tenantId).toBe("tenant-001");
  });

  test("extractChannelMessageRow returns null for chat_message type", () => {
    expect(extractChannelMessageRow(chatMsgNotification)).toBeNull();
  });

  test("extractChatMessageRow extracts chatId + messageId", () => {
    const row = extractChatMessageRow(chatMsgNotification);
    expect(row).not.toBeNull();
    expect(row?.chatId).toBe("chat-ddd-444");
    expect(row?.messageId).toBe("msg-eee-555");
    expect(row?.changeType).toBe("updated");
  });

  test("extractChatMessageRow returns null for channel_message type", () => {
    expect(extractChatMessageRow(channelMsgNotification)).toBeNull();
  });
});

// ---------------------------------------------------------------------------
// processNotification — sparse dispatch
// ---------------------------------------------------------------------------

describe("k9o-microsoft-teams processNotification", () => {
  test("populates channelMessageRow + null chatMessageRow for channel_message event", () => {
    const n: NormalisedNotification = {
      notificationId: "n1",
      subscriptionId: "s1",
      changeType: "created",
      resource: "/teams/t1/channels/c1/messages/m1",
      resourceType: "channel_message",
      resourceId: "m1",
      tenantId: "tenant-001",
      clientState: TEST_CLIENT_STATE,
      resourceDataId: "m1",
      payload: {},
      receivedAtMs: 1700000001000,
    };
    const out = processNotification(n);
    expect(out.rawRow).toBe(n);
    expect(out.channelMessageRow).not.toBeNull();
    expect(out.chatMessageRow).toBeNull();
  });

  test("populates chatMessageRow + null channelMessageRow for chat_message event", () => {
    const n: NormalisedNotification = {
      notificationId: "n2",
      subscriptionId: "s2",
      changeType: "created",
      resource: "/chats/ch1/messages/m2",
      resourceType: "chat_message",
      resourceId: "m2",
      tenantId: "tenant-001",
      clientState: TEST_CLIENT_STATE,
      resourceDataId: "m2",
      payload: {},
      receivedAtMs: 1700000002000,
    };
    const out = processNotification(n);
    expect(out.chatMessageRow).not.toBeNull();
    expect(out.channelMessageRow).toBeNull();
  });
});

// ---------------------------------------------------------------------------
// handleNotifications — end-to-end
// ---------------------------------------------------------------------------

describe("k9o-microsoft-teams handleNotifications", () => {
  async function setupInstalled(client: ReturnType<typeof createExtensionClient>) {
    await installStart(
      {
        config: {
          MS_TEAMS_CLIENT_ID: TEST_OAUTH_CONFIG.clientId,
          MS_TEAMS_CLIENT_SECRET: TEST_OAUTH_CONFIG.clientSecret,
          MS_TEAMS_REDIRECT_URI: TEST_OAUTH_CONFIG.redirectUri,
          MS_TEAMS_GRAPH_CLIENT_STATE: TEST_CLIENT_STATE,
          MS_TEAMS_SCOPES: TEST_OAUTH_CONFIG.scopes,
        },
        state: "s",
      },
      client,
    );
  }

  test("rejects when not installed", async () => {
    const { fetchFn } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });
    const result = await handleNotifications({ query: {}, headers: {}, notifications: [] }, client);
    expect("accepted" in result && result.accepted === false).toBe(true);
    if ("accepted" in result && !result.accepted) {
      expect(result.reason).toContain("not installed");
    }
  });

  test("accepts valid notifications with matching clientState", async () => {
    const { fetchFn } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });
    await setupInstalled(client);

    const result = await handleNotifications(
      {
        query: {},
        headers: { "content-type": "application/json" },
        notifications: [
          {
            id: "notif-valid-001",
            subscriptionId: "sub-aaa",
            changeType: "created",
            resource: "/teams/t1/channels/c1/messages/m1",
            tenantId: "tenant-001",
            clientState: TEST_CLIENT_STATE,
            resourceData: { id: "m1" },
          },
        ],
      },
      client,
    );

    expect("accepted" in result && result.accepted === true).toBe(true);
    if ("accepted" in result && result.accepted) {
      expect(result.events).toHaveLength(1);
      expect(result.events[0]?.notificationId).toBe("notif-valid-001");
    }
  });

  test("rejects when clientState does not match", async () => {
    const { fetchFn } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });
    await setupInstalled(client);

    const result = await handleNotifications(
      {
        query: {},
        headers: {},
        notifications: [
          {
            id: "notif-bad-001",
            subscriptionId: "sub-aaa",
            changeType: "created",
            resource: "/teams/t1/channels/c1/messages/m1",
            tenantId: "tenant-001",
            clientState: "wrong-client-state-xyz",
          },
        ],
      },
      client,
    );

    expect("accepted" in result && result.accepted === false).toBe(true);
    if ("accepted" in result && !result.accepted) {
      expect(result.reason).toContain("clientState mismatch");
    }
  });

  test("returns validationToken for subscription validation request", async () => {
    const { fetchFn } = makeMsFetch();
    const client = createExtensionClient({ context: TEST_CTX, fetchFn });

    const result = await handleNotifications(
      { query: { validationToken: "validation-token-xyz-encoded" }, headers: {}, notifications: [] },
      client,
    );
    expect("validationToken" in result).toBe(true);
    if ("validationToken" in result) {
      expect(result.validationToken).toBe("validation-token-xyz-encoded");
    }
  });
});

// ===========================================================================
// Src/graph.ts
// ===========================================================================

describe("k9o-microsoft-teams makeGraphFetch", () => {
  test("injects Bearer Authorization header", async () => {
    const calls: { url: string; headers: Record<string, string> }[] = [];
    const fakeFetch = async (url: string, init?: RequestInit) => {
      calls.push({ url, headers: (init?.headers ?? {}) as Record<string, string> });
      return new Response(JSON.stringify({ id: "msg-1" }), { status: 200 });
    };
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "test-access-token");
    await graphFetch("/teams/t1/channels/c1/messages", { method: "GET" });
    expect(calls[0]?.headers?.["Authorization"]).toBe("Bearer test-access-token");
  });

  test("prepends graph.microsoft.com/v1.0 to path", async () => {
    const calls: { url: string }[] = [];
    const fakeFetch = async (url: string) => {
      calls.push({ url });
      return new Response(JSON.stringify({}), { status: 200 });
    };
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");
    await graphFetch("/subscriptions");
    expect(calls[0]?.url).toBe("https://graph.microsoft.com/v1.0/subscriptions");
  });

  test("throws MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED on HTTP 429", async () => {
    const fakeFetch = async () => new Response("{}", { status: 429 });
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");
    await expect(graphFetch("/subscriptions")).rejects.toThrow("MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED");
  });

  test("graphPost parses JSON response on 200", async () => {
    const fakeFetch = async () => new Response(JSON.stringify({ id: "sub-001" }), { status: 201 });
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");
    const result = await graphPost<{ id: string }>(graphFetch, "/subscriptions", { resource: "/me/messages" });
    expect(result.id).toBe("sub-001");
  });

  test("graphPost throws with message on Graph error response", async () => {
    const fakeFetch = async () =>
      new Response(JSON.stringify({ error: { message: "Resource not found" } }), { status: 404 });
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");
    await expect(graphPost(graphFetch, "/teams/bad/members", {})).rejects.toThrow("Resource not found");
  });
});

// ===========================================================================
// Src/audit.ts
// ===========================================================================

describe("k9o-microsoft-teams audit emitters", () => {
  function makeAuditClient(): { calls: { eventType: string; payload: Record<string, unknown> }[]; client: never } {
    const calls: { eventType: string; payload: Record<string, unknown> }[] = [];
    return {
      calls,
      // A stub with only `emit`: the emitters under test call nothing else on the audit namespace.
      client: {
        emit: async (eventType: string, payload: Record<string, unknown>) => {
          calls.push({ eventType, payload });
        },
      } as never,
    };
  }

  test("emitInstallCompleted emits extension.microsoft-teams.install.completed", async () => {
    const { calls, client } = makeAuditClient();
    await emitInstallCompleted(client, "tenant-001");
    expect(calls[0]?.eventType).toBe("extension.microsoft-teams.install.completed");
    expect(calls[0]?.payload?.["tenant_id"]).toBe("tenant-001");
  });

  test("emitWebhookSignatureInvalid emits webhook.signature_invalid", async () => {
    const { calls, client } = makeAuditClient();
    await emitWebhookSignatureInvalid(client, "sub-001", "tenant-001");
    expect(calls[0]?.eventType).toBe("extension.microsoft-teams.webhook.signature_invalid");
  });

  test("emitSubscriptionCreated emits subscription.created with resource", async () => {
    const { calls, client } = makeAuditClient();
    await emitSubscriptionCreated(client, "sub-001", "/teams/t1/channels/c1/messages", "tenant-001");
    expect(calls[0]?.eventType).toBe("extension.microsoft-teams.subscription.created");
    expect(calls[0]?.payload?.["resource"]).toBe("/teams/t1/channels/c1/messages");
  });

  test("emitSubscriptionRenewed emits subscription.renewed with new_expiration_date_time", async () => {
    const { calls, client } = makeAuditClient();
    await emitSubscriptionRenewed(client, "sub-001", "2026-06-01T00:00:00Z", "tenant-001");
    expect(calls[0]?.eventType).toBe("extension.microsoft-teams.subscription.renewed");
    expect(calls[0]?.payload?.["new_expiration_date_time"]).toBe("2026-06-01T00:00:00Z");
  });

  test("emitTokenRotated emits token.rotated", async () => {
    const { calls, client } = makeAuditClient();
    await emitTokenRotated(client, "tenant-001");
    expect(calls[0]?.eventType).toBe("extension.microsoft-teams.token.rotated");
  });

  test("emitOutboundApiApplied emits outbound_api.applied with operation", async () => {
    const { calls, client } = makeAuditClient();
    await emitOutboundApiApplied(client, "chat.postChannelMessage", "tenant-001");
    expect(calls[0]?.eventType).toBe("extension.microsoft-teams.outbound_api.applied");
    expect(calls[0]?.payload?.["operation"]).toBe("chat.postChannelMessage");
  });
});

// ===========================================================================
// Src/materialise.ts
// ===========================================================================

describe("k9o-microsoft-teams materialise", () => {
  type UpsertCall = { tableName: string; row: Record<string, unknown>; opts?: { conflictTarget?: string[] } | undefined };

  function makeTablesClient(): { calls: UpsertCall[]; updates: { tableName: string; set: Record<string, unknown>; filter: Record<string, unknown> }[]; tables: never } {
    const calls: UpsertCall[] = [];
    const updates: { tableName: string; set: Record<string, unknown>; filter: Record<string, unknown> }[] = [];
    return {
      calls,
      updates,
      // A stub with upsert, query and delete only: the code under test uses nothing else on the tables namespace.
      tables: {
        upsert: async (tableName: string, row: Record<string, unknown>, opts?: { conflictTarget?: string[] }) => { calls.push({ tableName, row, opts }); return { rowCount: 1 }; },
        query: async () => ({ rows: [] }),
        update: async (tableName: string, set: Record<string, unknown>, filter: Record<string, unknown>) => { updates.push({ tableName, set, filter }); return { rows: [], rowCount: 1 }; },
        delete: async () => ({ rowCount: 0 }),
      } as never,
    };
  }

  const baseNotification: NormalisedNotification = {
    notificationId: "notif-001",
    subscriptionId: "sub-001",
    changeType: "created",
    resource: "/teams/team-aaa/channels/channel-bbb/messages/msg-ccc",
    resourceType: "channel_message",
    resourceId: "msg-ccc",
    tenantId: "tenant-001",
    clientState: "cs-test",
    resourceDataId: "msg-ccc",
    payload: {},
    receivedAtMs: 1700000001000,
  };

  test("appendEventLedger writes to teams_events with notification_id PK", async () => {
    const { calls, tables } = makeTablesClient();
    await appendEventLedger(baseNotification, { tables });
    expect(calls[0]?.tableName).toBe("teams_events");
    expect(calls[0]?.row?.["notification_id"]).toBe("notif-001");
    expect(calls[0]?.opts?.conflictTarget).toContain("notification_id");
  });

  test("appendEventLedger stores no notification body and no raw resource URI", async () => {
    const { calls, tables } = makeTablesClient();
    await appendEventLedger({ ...baseNotification, payload: { secretBody: "x" } }, { tables });
    expect(Object.keys(calls[0]?.row ?? {}).sort()).toEqual(["change_type", "notification_id", "received_at", "resource_data_id", "resource_type", "subscription_id", "tenant_id"]);
  });

  test("materialiseMessage stores no raw resource URI", async () => {
    const { calls, tables } = makeTablesClient();
    await materialiseMessage(baseNotification, { tables });
    expect(Object.keys(calls[0]?.row ?? {})).not.toContain("resource");
  });

  test("the migrations hold one init with no rename and no client_state_hint column", () => {
    const dir = new URL("../migrations/", import.meta.url);
    const files = readdirSync(dir).sort();
    expect(files).toEqual(["20260516000001_init.down.sql", "20260516000001_init.up.sql"]);
    for (const f of files) {
      const sql = readFileSync(new URL(f, dir), "utf8");
      expect(sql).not.toMatch(/\brename\b/i);
      expect(sql).not.toMatch(/client_state/i);
    }
  });

  test("materialiseMessage routes channel_message to teams_messages", async () => {
    const { calls, tables } = makeTablesClient();
    await materialiseMessage(baseNotification, { tables });
    expect(calls[0]?.tableName).toBe("teams_messages");
    expect(calls[0]?.row?.["resource_type"]).toBe("channel_message");
    expect(calls[0]?.row?.["message_id"]).toBe("msg-ccc");
    expect(calls[0]?.row?.["change_type"]).toBe("created");
  });

  test("materialiseMessage routes chat_message to teams_messages with chat resource_type", async () => {
    const { calls, tables } = makeTablesClient();
    const chatNotif: NormalisedNotification = {
      ...baseNotification,
      resource: "/chats/chat-ddd/messages/msg-eee",
      resourceType: "chat_message",
      resourceId: "msg-eee",
    };
    await materialiseMessage(chatNotif, { tables });
    expect(calls[0]?.tableName).toBe("teams_messages");
    expect(calls[0]?.row?.["resource_type"]).toBe("chat_message");
    expect(calls[0]?.row?.["channel_id"]).toBe("chat-ddd");
  });

  test("materialiseMessage returns without write for non-message resource type", async () => {
    const { calls, tables } = makeTablesClient();
    const channelNotif: NormalisedNotification = {
      ...baseNotification,
      resourceType: "channel",
    };
    await materialiseMessage(channelNotif, { tables });
    expect(calls).toHaveLength(0);
  });

  test("materialiseChannel writes to teams_channels with team_id + channel_id", async () => {
    const { calls, tables } = makeTablesClient();
    const channelNotif: NormalisedNotification = {
      ...baseNotification,
      resource: "/teams/team-aaa/channels/channel-bbb",
      resourceType: "channel",
      resourceId: "channel-bbb",
    };
    await materialiseChannel(channelNotif, { tables });
    expect(calls[0]?.tableName).toBe("teams_channels");
    expect(calls[0]?.row?.["team_id"]).toBe("team-aaa");
    expect(calls[0]?.row?.["channel_id"]).toBe("channel-bbb");
  });

  test("materialiseUser writes only the teams_workspaces anchor and no member row", async () => {
    const { calls, tables } = makeTablesClient();
    const memberNotif: NormalisedNotification = {
      ...baseNotification,
      resource: "/teams/team-aaa/members/user-fff",
      resourceType: "team_member",
      resourceId: "user-fff",
    };
    await materialiseUser(memberNotif, { tables });
    expect(calls.map((c) => c.tableName)).toEqual(["teams_workspaces"]);
    expect(calls[0]?.row?.["team_id"]).toBe("team-aaa");
    expect(JSON.stringify(calls[0]?.row)).not.toContain("user-fff");
  });

  test("materialiseMeeting writes to teams_meetings", async () => {
    const { calls, tables } = makeTablesClient();
    const meetingNotif: NormalisedNotification = {
      ...baseNotification,
      resource: "/users/user-abc/onlineMeetings/meeting-ggg",
      resourceType: "online_meeting",
      resourceId: "meeting-ggg",
    };
    await materialiseMeeting(meetingNotif, { tables });
    expect(calls[0]?.tableName).toBe("teams_meetings");
    expect(calls[0]?.row?.["meeting_id"]).toBe("meeting-ggg");
  });

  test("materialiseNotification dispatches channel_message: event ledger + teams_messages", async () => {
    const { calls, tables } = makeTablesClient();
    await materialiseNotification(baseNotification, { tables });
    const tableNames = calls.map((c) => c.tableName);
    expect(tableNames).toContain("teams_events");
    expect(tableNames).toContain("teams_messages");
  });

  test("materialiseNotification dispatches channel: event ledger + teams_channels + teams_workspaces", async () => {
    const { calls, tables } = makeTablesClient();
    const channelNotif: NormalisedNotification = {
      ...baseNotification,
      resource: "/teams/team-aaa/channels/channel-bbb",
      resourceType: "channel",
      resourceId: "channel-bbb",
    };
    await materialiseNotification(channelNotif, { tables });
    const tableNames = calls.map((c) => c.tableName);
    expect(tableNames).toContain("teams_events");
    expect(tableNames).toContain("teams_channels");
    expect(tableNames).toContain("teams_workspaces");
  });

  test("materialiseNotification advances the tenant's teams_sync_state cursor with an update, never an upsert", async () => {
    const { calls, updates, tables } = makeTablesClient();
    await materialiseNotification(baseNotification, { tables });
    expect(updates).toEqual([
      {
        tableName: "teams_sync_state",
        set: { last_notification_id: baseNotification.notificationId, last_event_received: new Date(baseNotification.receivedAtMs).toISOString() },
        filter: { tenant_id: baseNotification.tenantId },
      },
    ]);
    expect(calls.some((c) => c.tableName === "teams_sync_state")).toBe(false);
  });

  test("materialiseNotification dispatches unknown type: only event ledger", async () => {
    const { calls, tables } = makeTablesClient();
    const unknownNotif: NormalisedNotification = {
      ...baseNotification,
      resourceType: "unknown",
    };
    await materialiseNotification(unknownNotif, { tables });
    expect(calls).toHaveLength(1);
    expect(calls[0]?.tableName).toBe("teams_events");
  });
});

// ===========================================================================
// Src/subscriptions.ts
// ===========================================================================

describe("k9o-microsoft-teams subscriptions helpers", () => {
  test("subscriptionMaxLifetimeSecs returns 3600 for /messages resource", () => {
    expect(subscriptionMaxLifetimeSecs("/chats/c1/messages")).toBe(3600);
    expect(subscriptionMaxLifetimeSecs("/teams/t1/channels/c1/messages")).toBe(3600);
  });

  test("subscriptionMaxLifetimeSecs returns 259200 for non-message resource", () => {
    expect(subscriptionMaxLifetimeSecs("/teams/t1/channels")).toBe(259200);
    expect(subscriptionMaxLifetimeSecs("/teams/t1/members")).toBe(259200);
  });

  test("buildExpirationDateTime returns ISO 8601 string in the future", () => {
    const expiry = buildExpirationDateTime(3600);
    const expiryMs = new Date(expiry).getTime();
    expect(expiryMs).toBeGreaterThan(Date.now());
  });
});

describe("k9o-microsoft-teams createSubscription", () => {
  function makeSubClient() {
    const upsertCalls: { tableName: string; row: Record<string, unknown> }[] = [];
    const tables = {
      upsert: async (tableName: string, row: Record<string, unknown>) => {
        upsertCalls.push({ tableName, row });
        return { rowCount: 1 };
      },
      query: async () => ({ rows: [] }),
      delete: async () => ({ rowCount: 0 }),
    } as never;
    return { upsertCalls, tables };
  }

  test("creates subscription via Graph POST and persists to teams_subscription_state", async () => {
    const { upsertCalls, tables } = makeSubClient();
    const graphCalls: { url: string; body: unknown }[] = [];
    const fakeFetch = async (url: string, init?: RequestInit) => {
      graphCalls.push({ url, body: init?.body ? JSON.parse(String(init.body)) : null });
      return new Response(
        JSON.stringify({
          id: "sub-graph-001",
          expirationDateTime: "2026-05-22T00:00:00Z",
        }),
        { status: 201 },
      );
    };
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");

    const row = await createSubscription(
      {
        resource: "/teams/t1/channels/c1/messages",
        changeTypes: ["created", "updated"],
        notificationUrl: "https://api.k9o.io/.../notifications",
        clientState: "cs-secret-123",
        tenantId: "tenant-001",
      },
      graphFetch,
      { tables },
    );

    expect(row.subscriptionId).toBe("sub-graph-001");
    // No part of the clientState secret is persisted.
    expect("clientStateHint" in row).toBe(false);
    expect(Object.keys(upsertCalls[0]?.row ?? {})).not.toContain("client_state_hint");
    expect(JSON.stringify(upsertCalls[0]?.row ?? {})).not.toContain("cs-secre");
    expect(upsertCalls[0]?.tableName).toBe("teams_subscription_state");
    expect(upsertCalls[0]?.row?.["subscription_id"]).toBe("sub-graph-001");
    expect(graphCalls[0]?.url).toContain("/subscriptions");
  });

  test("throws MICROSOFT_TEAMS_VALIDATION_TOKEN_HANDSHAKE_FAILED when Graph returns 400 validation error (hard-invariant)", async () => {
    const { tables } = makeSubClient();
    const fakeFetch = async () =>
      new Response(
        JSON.stringify({ error: { code: "InvalidOperationException", message: "The notificationUrl is invalid — validation failed." } }),
        { status: 400 },
      );
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");
    await expect(
      createSubscription(
        { resource: "/teams/t1/channels/c1/messages", changeTypes: ["created"], notificationUrl: "https://bad.example.com/notify", clientState: "cs-test", tenantId: "tenant-001" },
        graphFetch,
        { tables },
      ),
    ).rejects.toThrow("MICROSOFT_TEAMS_VALIDATION_TOKEN_HANDSHAKE_FAILED");
  });
});

describe("k9o-microsoft-teams renewSubscription", () => {
  test("PATCHes Graph and updates teams_subscription_state", async () => {
    const upsertCalls: { tableName: string; row: Record<string, unknown> }[] = [];
    const tables = {
      upsert: async (tableName: string, row: Record<string, unknown>) => {
        upsertCalls.push({ tableName, row });
        return { rowCount: 1 };
      },
      query: async () => ({ rows: [] }),
      delete: async () => ({ rowCount: 0 }),
    } as never;
    const graphCalls: { url: string; method: string }[] = [];
    const fakeFetch = async (url: string, init?: RequestInit) => {
      graphCalls.push({ url, method: String(init?.method) });
      return new Response(JSON.stringify({ id: "sub-001", expirationDateTime: "2026-05-25T00:00:00Z" }), { status: 200 });
    };
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");

    const result = await renewSubscription("sub-001", "/teams/t1/channels/c1/messages", "tenant-001", graphFetch, { tables });
    expect(result.newExpirationDateTime).toBe("2026-05-25T00:00:00Z");
    expect(graphCalls[0]?.method).toBe("PATCH");
    expect(graphCalls[0]?.url).toContain("/subscriptions/sub-001");
    expect(upsertCalls[0]?.row?.["status"]).toBe("active");
  });

  test("throws MICROSOFT_TEAMS_SUBSCRIPTION_RENEWAL_FAILED on Graph error", async () => {
    const tables = { upsert: async () => ({ rowCount: 0 }), query: async () => ({ rows: [] }), delete: async () => ({ rowCount: 0 }) } as never;
    const fakeFetch = async () => new Response(JSON.stringify({ error: { message: "Subscription not found" } }), { status: 404 });
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");
    await expect(renewSubscription("sub-bad", "/me/messages", "tenant-001", graphFetch, { tables }))
      .rejects.toThrow("MICROSOFT_TEAMS_SUBSCRIPTION_RENEWAL_FAILED");
  });
});

describe("k9o-microsoft-teams checkAndRenewExpiring", () => {
  function makeTables(upsertCalls: { tableName: string; row: Record<string, unknown> }[]) {
    return {
      upsert: async (tableName: string, row: Record<string, unknown>) => {
        upsertCalls.push({ tableName, row });
        return { rowCount: 1 };
      },
      query: async () => ({ rows: [] }),
      delete: async () => ({ rowCount: 0 }),
    } as never;
  }

  const nowMs = 1700000000000;
  const safetyMarginSecs = 600;

  test("skips subscription with plenty of remaining lifetime", async () => {
    const upsertCalls: { tableName: string; row: Record<string, unknown> }[] = [];
    const tables = makeTables(upsertCalls);
    const fakeFetch = async () => new Response("{}", { status: 200 });
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");

    const activeSubs: RenewalTickRow[] = [{
      subscriptionId: "sub-fresh",
      resource: "/teams/t1/channels",
      tenantId: "tenant-001",
      expirationDateTime: new Date(nowMs + 3600 * 1000).toISOString(), // 1 hour away
      status: "active",
    }];

    const result = await checkAndRenewExpiring(activeSubs, graphFetch, { tables }, safetyMarginSecs, nowMs);
    expect(result.renewed).toHaveLength(0);
    expect(result.skipped).toBe(1);
  });

  test("renews subscription within safety margin", async () => {
    const upsertCalls: { tableName: string; row: Record<string, unknown> }[] = [];
    const tables = makeTables(upsertCalls);
    const graphCalls: string[] = [];
    const fakeFetch = async (url: string, init?: RequestInit) => {
      graphCalls.push(String(init?.method ?? "GET") + " " + url);
      return new Response(JSON.stringify({ id: "sub-expiring", expirationDateTime: "2026-06-01T00:00:00Z" }), { status: 200 });
    };
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");

    const activeSubs: RenewalTickRow[] = [{
      subscriptionId: "sub-expiring",
      resource: "/teams/t1/channels",
      tenantId: "tenant-001",
      expirationDateTime: new Date(nowMs + 300 * 1000).toISOString(), // 5 min away (< 600s margin)
      status: "active",
    }];

    const result = await checkAndRenewExpiring(activeSubs, graphFetch, { tables }, safetyMarginSecs, nowMs);
    expect(result.renewed).toContain("sub-expiring");
    expect(graphCalls.some((c) => c.includes("PATCH"))).toBe(true);
  });

  test("marks already-expired subscription as expired without Graph call", async () => {
    const upsertCalls: { tableName: string; row: Record<string, unknown> }[] = [];
    const tables = makeTables(upsertCalls);
    const fakeFetch = async () => new Response("{}", { status: 200 });
    const graphFetch = makeGraphFetch(fakeFetch as unknown as typeof globalThis.fetch, "tok");

    const activeSubs: RenewalTickRow[] = [{
      subscriptionId: "sub-dead",
      resource: "/teams/t1/channels",
      tenantId: "tenant-001",
      expirationDateTime: new Date(nowMs - 1000).toISOString(), // already expired
      status: "active",
    }];

    const result = await checkAndRenewExpiring(activeSubs, graphFetch, { tables }, safetyMarginSecs, nowMs);
    expect(result.expired).toContain("sub-dead");
    const expiredUpsert = upsertCalls.find((c) => c.row["status"] === "expired");
    expect(expiredUpsert).toBeDefined();
  });
});

// ===========================================================================
// Src/token.ts
// ===========================================================================

describe("k9o-microsoft-teams shouldRotate", () => {
  test("returns false when token_expires_at is 0 (non-expiring)", () => {
    expect(shouldRotate(0)).toBe(false);
  });

  test("returns true when token expires within rotation window", () => {
    const nowSecs = 1700000000;
    expect(shouldRotate(nowSecs + 100, 300, nowSecs)).toBe(true);
  });

  test("returns false when token expires well outside rotation window", () => {
    const nowSecs = 1700000000;
    expect(shouldRotate(nowSecs + 3600, 300, nowSecs)).toBe(false);
  });

  test("returns true when token has already expired", () => {
    const nowSecs = 1700000000;
    expect(shouldRotate(nowSecs - 100, 300, nowSecs)).toBe(true);
  });
});

describe("k9o-microsoft-teams rotateAccessToken", () => {
  test("decrypts refresh token, exchanges with Microsoft, re-encrypts + persists", async () => {
    const calls: string[] = [];
    let encryptCount = 0;
    const fakeFetch = async (url: string, init?: RequestInit) => {
      calls.push(String(init?.method ?? "GET") + " " + url);
      if (url.includes("/kibo/decrypt")) {
        return new Response(JSON.stringify({ data: { plaintext: btoa("refresh-tok-abc") }, meta: {} }), { status: 200 });
      }
      if (url.includes("/kibo/encrypt")) {
        encryptCount++;
        return new Response(JSON.stringify({ data: { ciphertext: `ct_${encryptCount}`, keyId: "key_rot" }, meta: {} }), { status: 200 });
      }
      if (url.includes("/egress")) {
        return new Response(JSON.stringify({
          access_token: "new-access-tok",
          refresh_token: "new-refresh-tok",
          expires_in: 3600,
          token_type: "Bearer",
          scope: "https://graph.microsoft.com/ChannelMessage.Send offline_access",
        }), { status: 200 });
      }
      if (url.includes("/tables")) {
        return new Response(JSON.stringify({ data: { rowCount: 1 }, meta: {} }), { status: 200 });
      }
      return new Response("{}", { status: 200 });
    };
    const client = createExtensionClient({ context: TEST_CTX, fetchFn: fakeFetch as unknown as typeof globalThis.fetch });

    const result = await rotateAccessToken(
      { accessCt: "old-ct-access", refreshCt: "old-ct-refresh", keyId: "key-old" },
      { clientId: "app-id", clientSecret: "app-secret", tenantId: "common" },
      "tenant-001",
      { kibo: client.kibo, tables: client.tables, fetch: client.fetch },
    );

    expect(result.newTokens.accessToken).toBe("new-access-tok");
    expect(result.newCipher.accessCt).toBe("ct_1");
    expect(result.newCipher.refreshCt).toBe("ct_2");
  });

  test("throws MICROSOFT_TEAMS_TOKEN_REFRESH_FAILED when Microsoft returns 400", async () => {
    const fakeFetch = async (url: string) => {
      if (url.includes("/kibo/decrypt")) {
        return new Response(JSON.stringify({ data: { plaintext: btoa("refresh-tok") }, meta: {} }), { status: 200 });
      }
      if (url.includes("/egress")) {
        return new Response(JSON.stringify({ error: "invalid_grant", error_description: "AADSTS70011" }), { status: 400 });
      }
      return new Response("{}", { status: 200 });
    };
    const client = createExtensionClient({ context: TEST_CTX, fetchFn: fakeFetch as unknown as typeof globalThis.fetch });
    await expect(
      rotateAccessToken(
        { accessCt: "ct-a", refreshCt: "ct-r", keyId: "key-1" },
        { clientId: "id", clientSecret: "sec", tenantId: "common" },
        "tenant-001",
        { kibo: client.kibo, tables: client.tables, fetch: client.fetch },
      ),
    ).rejects.toThrow("MICROSOFT_TEAMS_TOKEN_REFRESH_FAILED");
  });
});

// ===========================================================================
// Src/outbound.ts
// ===========================================================================

describe("k9o-microsoft-teams outbound postChannelMessage", () => {
  function makeOutboundClient(graphResponseBody: Record<string, unknown>, status = 200): {
    client: Parameters<typeof postChannelMessage>[2];
    auditCalls: string[];
    graphCalls: { url: string; body: unknown }[];
  } {
    const auditCalls: string[] = [];
    const graphCalls: { url: string; body: unknown }[] = [];
    const tableUpserts: unknown[] = [];
    return {
      client: {
        tables: {
          upsert: async (_t: string, row: Record<string, unknown>) => { tableUpserts.push(row); return { rowCount: 1 }; },
          query: async () => ({ rows: [] }),
          delete: async () => ({ rowCount: 0 }),
        } as never,
        audit: { emit: async (e: string) => { auditCalls.push(e); } } as never,
        fetch: async (url: string, init?: RequestInit) => {
          graphCalls.push({ url, body: init?.body ? JSON.parse(String(init.body)) : null });
          return new Response(JSON.stringify(graphResponseBody), { status });
        },
      },
      auditCalls,
      graphCalls,
    };
  }

  test("posts to /teams/{teamId}/channels/{channelId}/messages and emits outbound_api.applied", async () => {
    const { client, auditCalls, graphCalls } = makeOutboundClient({ id: "msg-new-1", createdDateTime: "2026-05-24T10:00:00Z" });
    const graphFetch = makeGraphFetch(client.fetch, "tok");
    const result = await postChannelMessage(
      { teamId: "team-001", channelId: "ch-001", content: "Hello Teams!", contentType: "text" },
      graphFetch, client, "tenant-001",
    );
    expect(result.id).toBe("msg-new-1");
    expect(graphCalls[0]?.url).toContain("/teams/team-001/channels/ch-001/messages");
    expect(auditCalls).toContain("extension.microsoft-teams.outbound_api.applied");
  });

  test("emits outbound_api.failed and rethrows on Graph error", async () => {
    const { client, auditCalls } = makeOutboundClient({ error: { message: "Channel not found" } }, 404);
    const graphFetch = makeGraphFetch(client.fetch, "tok");
    await expect(
      postChannelMessage({ teamId: "bad-team", channelId: "bad-ch", content: "hi" }, graphFetch, client, "tenant-001"),
    ).rejects.toThrow();
    expect(auditCalls).toContain("extension.microsoft-teams.outbound_api.failed");
  });

  test("throws MICROSOFT_TEAMS_TENANT_NOT_ENTITLED on Graph 403 Authorization_RequestDenied (hard-invariant)", async () => {
    const auditCalls: string[] = [];
    const client = {
      tables: { upsert: async () => ({ rowCount: 1 }), query: async () => ({ rows: [] }), delete: async () => ({ rowCount: 0 })  } as never,
      audit: { emit: async (e: string) => { auditCalls.push(e); }  } as never,
      fetch: async () =>
        new Response(
          JSON.stringify({ error: { code: "Authorization_RequestDenied", message: "Insufficient privileges to complete the operation." } }),
          { status: 403 },
        ),
    };
    const graphFetch = makeGraphFetch(client.fetch, "tok");
    await expect(
      postChannelMessage({ teamId: "t1", channelId: "c1", content: "hi" }, graphFetch, client, "tenant-001"),
    ).rejects.toThrow("MICROSOFT_TEAMS_TENANT_NOT_ENTITLED");
    expect(auditCalls).toContain("extension.microsoft-teams.outbound_api.failed");
  });
});

describe("k9o-microsoft-teams outbound sendAdaptiveCard", () => {
  test("posts adaptive card to /chats/{chatId}/messages with attachment", async () => {
    const graphCalls: { url: string; body: unknown }[] = [];
    const auditCalls: string[] = [];
    const client = {
      tables: { upsert: async () => ({ rowCount: 1 }), query: async () => ({ rows: [] }), delete: async () => ({ rowCount: 0 })  } as never,
      audit: { emit: async (e: string) => { auditCalls.push(e); }  } as never,
      fetch: async (url: string, init?: RequestInit) => {
        graphCalls.push({ url, body: init?.body ? JSON.parse(String(init.body)) : null });
        return new Response(JSON.stringify({ id: "msg-ac-1", createdDateTime: "2026-05-24T10:01:00Z" }), { status: 200 });
      },
    };
    const graphFetch = makeGraphFetch(client.fetch, "tok");
    const result = await sendAdaptiveCard(
      { chatId: "chat-xyz", card: { type: "AdaptiveCard", version: "1.5", body: [] } },
      graphFetch, client, "tenant-001",
    );
    expect(result.id).toBe("msg-ac-1");
    expect(graphCalls[0]?.url).toContain("/chats/chat-xyz/messages");
    expect(auditCalls).toContain("extension.microsoft-teams.outbound_api.applied");
  });
});

describe("k9o-microsoft-teams outbound createMeeting", () => {
  test("posts to /me/onlineMeetings when no organizerUserId", async () => {
    const graphCalls: { url: string }[] = [];
    const auditCalls: string[] = [];
    const client = {
      tables: { upsert: async () => ({ rowCount: 1 }), query: async () => ({ rows: [] }), delete: async () => ({ rowCount: 0 })  } as never,
      audit: { emit: async (e: string) => { auditCalls.push(e); }  } as never,
      fetch: async (url: string) => {
        graphCalls.push({ url });
        return new Response(JSON.stringify({ id: "meet-1", subject: "Q3 Sync", startDateTime: "2026-06-01T10:00:00Z", endDateTime: "2026-06-01T11:00:00Z", joinWebUrl: "https://teams.microsoft.com/l/meetup-join/..." }), { status: 200 });
      },
    };
    const graphFetch = makeGraphFetch(client.fetch, "tok");
    const result = await createMeeting(
      { subject: "Q3 Sync", startDateTime: "2026-06-01T10:00:00Z", endDateTime: "2026-06-01T11:00:00Z" },
      graphFetch, client, "tenant-001",
    );
    expect(result.id).toBe("meet-1");
    expect(graphCalls[0]?.url).toContain("/me/onlineMeetings");
    expect(auditCalls).toContain("extension.microsoft-teams.outbound_api.applied");
  });

  test("posts to /users/{userId}/onlineMeetings when organizerUserId provided", async () => {
    const graphCalls: { url: string }[] = [];
    const client = {
      tables: { upsert: async () => ({ rowCount: 1 }), query: async () => ({ rows: [] }), delete: async () => ({ rowCount: 0 })  } as never,
      audit: { emit: async () => {}  } as never,
      fetch: async (url: string) => { graphCalls.push({ url }); return new Response(JSON.stringify({ id: "m2", subject: "s", startDateTime: "s", endDateTime: "e", joinWebUrl: "u" }), { status: 200 }); },
    };
    const graphFetch = makeGraphFetch(client.fetch, "tok");
    await createMeeting(
      { subject: "s", startDateTime: "s", endDateTime: "e", organizerUserId: "user-abc" },
      graphFetch, client, "tenant-001",
    );
    expect(graphCalls[0]?.url).toContain("/users/user-abc/onlineMeetings");
  });
});

describe("k9o-microsoft-teams outbound addMember", () => {
  test("posts to /teams/{teamId}/members with odata type + user@odata.bind", async () => {
    const graphCalls: { url: string; body: Record<string, unknown> }[] = [];
    const auditCalls: string[] = [];
    const client = {
      tables: { upsert: async () => ({ rowCount: 1 }), query: async () => ({ rows: [] }), delete: async () => ({ rowCount: 0 })  } as never,
      audit: { emit: async (e: string) => { auditCalls.push(e); }  } as never,
      fetch: async (url: string, init?: RequestInit) => {
        graphCalls.push({ url, body: JSON.parse(String(init?.body ?? "{}")) as Record<string, unknown> });
        return new Response(JSON.stringify({ id: "member-001" }), { status: 201 });
      },
    };
    const graphFetch = makeGraphFetch(client.fetch, "tok");
    const result = await addMember(
      { teamId: "team-001", userId: "user-uvw", roles: ["owner"] },
      graphFetch, client, "tenant-001",
    );
    expect(result.id).toBe("member-001");
    expect(graphCalls[0]?.url).toContain("/teams/team-001/members");
    expect(graphCalls[0]?.body?.["@odata.type"]).toBe("#microsoft.graph.aadUserConversationMember");
    expect(auditCalls).toContain("extension.microsoft-teams.outbound_api.applied");
  });
});

describe("k9o-microsoft-teams outbound getSyncState", () => {
  test("returns null when no row found in teams_sync_state", async () => {
    const client = {
      tables: { upsert: async () => ({ rowCount: 0 }), query: async () => ({ rows: [] }), delete: async () => ({ rowCount: 0 })  } as never,
      audit: { emit: async () => {}  } as never,
      fetch: async () => new Response("{}", { status: 200 }),
    };
    const result = await getSyncState("tenant-001", client);
    expect(result).toBeNull();
  });

  test("returns sync state row when found", async () => {
    const client = {
      tables: {
        upsert: async () => ({ rowCount: 1 }),
        query: async () => ({
          rows: [{
            tenant_id: "tenant-001",
            scope: "https://graph.microsoft.com/ChannelMessage.Send offline_access",
            last_notification_id: "notif-abc",
            last_event_received: "2026-05-24T09:00:00Z",
            token_expires_at: 1700099999,
            installed_at: "2026-05-20T00:00:00Z",
          }],
        }),
        delete: async () => ({ rowCount: 0 }),
      } as never,
      audit: { emit: async () => {}  } as never,
      fetch: async () => new Response("{}", { status: 200 }),
    };
    const result = await getSyncState("tenant-001", client);
    expect(result).not.toBeNull();
    expect(result?.tenantId).toBe("tenant-001");
    expect(result?.lastNotificationId).toBe("notif-abc");
    expect(result?.tokenExpiresAt).toBe(1700099999);
  });
});

// ===========================================================================
// Console.tsx — manifest surface tests
// (console.tsx type-checks verified by tsc --noEmit; runtime import excluded
//  because `react` is not a dev dep — only @types/react is required for tsc)
// ===========================================================================

describe("k9o-microsoft-teams manifest console surface", () => {
  test("surfaces.console bundle is ./dist/console.js (required by the SDK type; not built or served)", () => {
    const consoleSurface = manifest.surfaces?.console as unknown as { bundle?: string } | null;
    expect(consoleSurface?.bundle).toBe("./dist/console.js");
  });

  test("version is 1.4.8", () => {
    const m = manifest as unknown as { version?: string };
    expect(m.version).toBe("1.4.8");
  });
});
