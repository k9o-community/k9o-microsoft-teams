/**
 * k9o-microsoft-teams — extension entrypoint.
 *
 * Composes oauth.ts + webhook.ts into the install / runtime API / Graph
 * change notification receiver surface the K9O runtime invokes.
 *
 * Install flow:
 *   1. Operator visits /api/k9o-microsoft-teams/install/start with config body.
 *   2. Extension stores clientSecret + graphClientState in Kibo, returns the
 *      Microsoft Identity Platform authorize URL with state.
 *   3. Microsoft redirects user-agent back with code → exchangeCode → tokens
 *      stored Kibo-encrypted.
 *
 * Notification flow:
 *   1. Graph POSTs to /api/k9o-microsoft-teams/notifications.
 *   2. If validationToken query param → echo back as text/plain (subscription handshake).
 *   3. For ongoing notifications: decrypt clientState cipher → verify each
 *      notification's clientState → normalise → return accepted events.
 */

import { createExtensionClient, type ExtensionClient } from "@k9o/extension-runtime";
import {
  authorizationUrl,
  exchangeCode,
  refreshTokens,
  type OAuthConfig,
  type OAuthTokens,
} from "./oauth.ts";
import {
  isValidationRequest,
  extractValidationToken,
  verifyClientState,
  normaliseNotification,
  extractChannelMessageRow,
  extractChatMessageRow,
  type NormalisedNotification,
} from "./webhook.ts";

export type InstallStartPayload = {
  config: {
    MS_TEAMS_CLIENT_ID: string;
    MS_TEAMS_CLIENT_SECRET: string;
    MS_TEAMS_REDIRECT_URI: string;
    MS_TEAMS_GRAPH_CLIENT_STATE: string;
    MS_TEAMS_SCOPES: string[];
    MS_TEAMS_TENANT_ID?: string;
  };
  state: string;
};

export type InstallStartResult = {
  authorizationUrl: string;
};

export type InstallCompletePayload = {
  code: string;
  state: string;
};

export type NotificationHandlePayload = {
  query: Record<string, string | undefined>;
  headers: Record<string, string | undefined>;
  /** Parsed notification objects from the `value` array in the Graph POST body */
  notifications: Record<string, unknown>[];
};

export type NotificationHandleResult =
  | { validationToken: string }
  | { accepted: true; events: NormalisedNotification[] }
  | { accepted: false; reason: string };

// ---------------------------------------------------------------------------
// Module state
// ---------------------------------------------------------------------------

type InstallState = {
  oauthConfig: OAuthConfig;
  clientStateCipher: { ciphertext: string; keyId: string };
  tokens: OAuthTokens | null;
  tokenCipher: { accessCt: string; refreshCt: string; keyId: string } | null;
};

let _state: InstallState | null = null;

// Re-exported for tests
export { verifyClientState, normaliseNotification, refreshTokens, isValidationRequest };

// ---------------------------------------------------------------------------
// Install: start
// ---------------------------------------------------------------------------

export async function installStart(
  payload: InstallStartPayload,
  k9o: ExtensionClient = createExtensionClient(),
): Promise<InstallStartResult> {
  const {
    MS_TEAMS_CLIENT_ID: clientId,
    MS_TEAMS_CLIENT_SECRET: clientSecret,
    MS_TEAMS_REDIRECT_URI: redirectUri,
    MS_TEAMS_GRAPH_CLIENT_STATE: graphClientState,
    MS_TEAMS_SCOPES: scopes,
    MS_TEAMS_TENANT_ID: tenantId,
  } = payload.config;

  if (!clientId) throw new Error("MS_TEAMS_CLIENT_ID is required.");
  if (!clientSecret) throw new Error("MS_TEAMS_CLIENT_SECRET is required.");
  if (!redirectUri) throw new Error("MS_TEAMS_REDIRECT_URI is required.");
  if (!graphClientState) throw new Error("MS_TEAMS_GRAPH_CLIENT_STATE is required.");
  if (!scopes || scopes.length === 0) throw new Error("MS_TEAMS_SCOPES is required (at least one scope).");
  if (!payload.state) throw new Error("OAuth state parameter is required.");

  try { new URL(redirectUri); } catch {
    throw new Error(`MS_TEAMS_REDIRECT_URI is not a valid URL: ${redirectUri}`);
  }

  const { data: stateEnc } = await k9o.kibo.encrypt(graphClientState, "ms-teams-client-state");

  const oauthConfig: OAuthConfig = {
    clientId,
    clientSecret,
    redirectUri,
    scopes,
    tenantId: tenantId ?? "common",
  };

  _state = {
    oauthConfig,
    clientStateCipher: { ciphertext: stateEnc.ciphertext, keyId: stateEnc.keyId },
    tokens: null,
    tokenCipher: null,
  };

  return {
    authorizationUrl: authorizationUrl(oauthConfig, payload.state),
  };
}

// ---------------------------------------------------------------------------
// Install: complete (OAuth callback handler)
// ---------------------------------------------------------------------------

export async function installComplete(
  payload: InstallCompletePayload,
  k9o: ExtensionClient = createExtensionClient(),
): Promise<{ installed: true; scope: string }> {
  if (!_state) throw new Error("k9o-microsoft-teams: installStart must be called first.");
  const tokens = await exchangeCode(_state.oauthConfig, payload.code, k9o);

  const [{ data: accessEnc }, { data: refreshEnc }] = await Promise.all([
    k9o.kibo.encrypt(tokens.accessToken, "ms-teams-access-token"),
    k9o.kibo.encrypt(tokens.refreshToken || "", "ms-teams-refresh-token"),
  ]);

  _state.tokens = tokens;
  _state.tokenCipher = {
    accessCt: accessEnc.ciphertext,
    refreshCt: refreshEnc.ciphertext,
    keyId: accessEnc.keyId,
  };

  // Record the install in teams_sync_state, the row the Console's status page reads. The tenant is the id_token's `tid`
  // (needs the `openid` scope) or, failing that, the configured tenant when it is a specific one rather than "common".
  // With neither there is no tenant to key the row on, so none is written and the page shows "No sync recorded yet".
  const configuredTenant = _state.oauthConfig.tenantId ?? "";
  const tenantId = tokens.tenantId ?? (GUID_TENANT.test(configuredTenant) ? configuredTenant.toLowerCase() : undefined);
  if (tenantId !== undefined) {
    await k9o.tables.upsert(
      "teams_sync_state",
      { tenant_id: tenantId, scope: tokens.scope, token_expires_at: tokens.expiresAt },
      // A reinstall refreshes the scope and expiry but keeps installed_at.
      { conflictTarget: ["tenant_id"], update: ["scope", "token_expires_at"] },
    );
  }

  return { installed: true, scope: tokens.scope };
}

const GUID_TENANT = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

export function uninstall(): void {
  _state = null;
}

// ---------------------------------------------------------------------------
// Graph change notification receiver
// ---------------------------------------------------------------------------

/**
 * handleNotifications — process inbound Microsoft Graph change notifications.
 *
 * Handles two cases:
 *   1. Subscription validation: query contains `validationToken` → echo it back.
 *   2. Ongoing notifications: verify each notification's clientState against the
 *      stored cipher, return normalised events for accepted notifications.
 */
export async function handleNotifications(
  payload: NotificationHandlePayload,
  k9o: ExtensionClient = createExtensionClient(),
): Promise<NotificationHandleResult> {
  // Case 1: subscription validation handshake
  if (isValidationRequest(payload.query)) {
    return { validationToken: extractValidationToken(payload.query) };
  }

  if (!_state) return { accepted: false, reason: "extension not installed" };

  if (!payload.notifications || payload.notifications.length === 0) {
    return { accepted: false, reason: "no notifications in payload" };
  }

  const { data: clientStateSecret } = await k9o.kibo.decrypt(
    _state.clientStateCipher.ciphertext,
    _state.clientStateCipher.keyId,
  );

  const events: NormalisedNotification[] = [];
  for (const raw of payload.notifications) {
    const n = normaliseNotification(raw);
    if (!verifyClientState(clientStateSecret.plaintext, n.clientState)) {
      return { accepted: false, reason: "clientState mismatch on notification" };
    }
    events.push(n);
  }

  return { accepted: true, events };
}

/**
 * processNotification — extract materialised entity rows for a normalised notification.
 *
 * Returns a sparse map; only the entity matching the notification's resourceType
 * is populated.
 */
export function processNotification(n: NormalisedNotification): {
  rawRow: NormalisedNotification;
  channelMessageRow: ReturnType<typeof extractChannelMessageRow>;
  chatMessageRow: ReturnType<typeof extractChatMessageRow>;
} {
  return {
    rawRow: n,
    channelMessageRow: extractChannelMessageRow(n),
    chatMessageRow: extractChatMessageRow(n),
  };
}
