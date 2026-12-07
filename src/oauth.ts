/**
 * k9o-microsoft-teams — Microsoft Identity Platform v2.0 OAuth helpers.
 *
 * Microsoft Identity Platform uses the standard authorization-code grant against
 * per-tenant or common endpoints. Tokens are user-flow (act-on-behalf-of-user);
 * the extension uses these to authenticate Microsoft Graph API outbound calls.
 *
 * MSAL-compatible flow with no MSAL SDK dependency — raw fetch only.
 * Tokens contain expiry via `expires_in` (seconds from issue time).
 *
 * Endpoints:
 *   GET  https://login.microsoftonline.com/{tenantId}/oauth2/v2.0/authorize  (browser redirect)
 *   POST https://login.microsoftonline.com/{tenantId}/oauth2/v2.0/token      (code exchange + refresh)
 *
 * Error shape: Microsoft returns HTTP 4xx with { error, error_description }
 * (unlike GitHub which returns 200 + { error, error_description }).
 */

import type { ExtensionClient } from "@k9o/extension-runtime";

const AUTHORIZE_BASE = "https://login.microsoftonline.com";
const TOKEN_PATH = "/oauth2/v2.0/token";
const AUTHORIZE_PATH = "/oauth2/v2.0/authorize";

export type OAuthConfig = {
  /** Azure AD / Entra ID app client_id (GUID) */
  clientId: string;
  /** Azure AD / Entra ID app client_secret */
  clientSecret: string;
  /** K9O-side callback URL registered as Redirect URI in app registration */
  redirectUri: string;
  /**
   * Graph permission scopes, e.g.
   * ["https://graph.microsoft.com/ChannelMessage.Send", "offline_access"]
   * Space-separated on the wire.
   */
  scopes: string[];
  /**
   * Tenant ID (UUID) or "common" for multi-tenant apps.
   * Defaults to "common" when omitted.
   */
  tenantId?: string;
};

export type OAuthTokens = {
  /** OAuth access token for Microsoft Graph calls */
  accessToken: string;
  /** Refresh token (present when offline_access scope was requested) */
  refreshToken: string;
  /** Granted scopes (space-separated string) */
  scope: string;
  /** Token type — always "Bearer" for Microsoft Identity Platform */
  tokenType: string;
  /** Unix seconds when access_token expires (computed from expires_in) */
  expiresAt: number;
  /**
   * The Entra tenant the token was issued for: the `tid` claim of the id_token, present only when the `openid` scope was
   * requested. Read from a token the token endpoint just returned over TLS; it is not used to authenticate anyone.
   */
  tenantId?: string;
};

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/** The `tid` claim of an id_token, or undefined when there is no id_token, it is malformed, or `tid` is not a GUID. */
export function tenantIdFromIdToken(idToken: unknown): string | undefined {
  if (typeof idToken !== "string") return undefined;
  const part = idToken.split(".")[1];
  if (!part) return undefined;
  try {
    const claims = JSON.parse(Buffer.from(part, "base64url").toString("utf8")) as Record<string, unknown>;
    const tid = claims["tid"];
    return typeof tid === "string" && GUID.test(tid) ? tid.toLowerCase() : undefined;
  } catch {
    return undefined;
  }
}

/**
 * authorizationUrl — build the Microsoft Identity Platform authorize redirect URL.
 *
 * Uses `tenantId` (or "common") in the path for multi-tenant support.
 * `state` is caller-supplied for CSRF protection.
 */
export function authorizationUrl(config: OAuthConfig, state: string): string {
  const tenantId = config.tenantId ?? "common";
  const params = new URLSearchParams({
    client_id: config.clientId,
    response_type: "code",
    redirect_uri: config.redirectUri,
    scope: config.scopes.join(" "),
    state,
    response_mode: "query",
  });
  return `${AUTHORIZE_BASE}/${tenantId}${AUTHORIZE_PATH}?${params.toString()}`;
}

/**
 * exchangeCode — exchange authorization code for an access token.
 *
 * Microsoft returns:
 *   - 200 + { access_token, refresh_token, expires_in, token_type, scope } on success
 *   - 4xx + { error, error_description } on failure (not 200+error like GitHub)
 */
export async function exchangeCode(
  config: Pick<OAuthConfig, "clientId" | "clientSecret" | "redirectUri" | "scopes" | "tenantId">,
  code: string,
  k9o: ExtensionClient,
): Promise<OAuthTokens> {
  const tenantId = config.tenantId ?? "common";
  const tokenUrl = `${AUTHORIZE_BASE}/${tenantId}${TOKEN_PATH}`;

  const params = new URLSearchParams({
    client_id: config.clientId,
    client_secret: config.clientSecret,
    grant_type: "authorization_code",
    code,
    redirect_uri: config.redirectUri,
    scope: config.scopes.join(" "),
  });

  const response = await k9o.fetch(tokenUrl, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded",
      Accept: "application/json",
    },
    body: params.toString(),
  });

  if (!response.ok) {
    const raw = await response.json().catch(() => ({})) as Record<string, unknown>;
    const err = String(raw["error"] ?? "unknown_error");
    const desc = String(raw["error_description"] ?? "");
    throw new Error(`Microsoft OAuth token exchange failed (${response.status}): ${err}${desc ? ` — ${desc}` : ""}`);
  }

  const raw = (await response.json()) as Record<string, unknown>;
  return parseTokenResponse(raw);
}

/**
 * refreshTokens — exchange a refresh_token for a new access_token + refresh_token.
 *
 * Requires offline_access scope to have been requested during authorization.
 */
export async function refreshTokens(
  config: Pick<OAuthConfig, "clientId" | "clientSecret" | "tenantId">,
  refreshToken: string,
  k9o: ExtensionClient,
): Promise<OAuthTokens> {
  const tenantId = config.tenantId ?? "common";
  const tokenUrl = `${AUTHORIZE_BASE}/${tenantId}${TOKEN_PATH}`;

  const params = new URLSearchParams({
    client_id: config.clientId,
    client_secret: config.clientSecret,
    grant_type: "refresh_token",
    refresh_token: refreshToken,
  });

  const response = await k9o.fetch(tokenUrl, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded",
      Accept: "application/json",
    },
    body: params.toString(),
  });

  if (!response.ok) {
    const raw = await response.json().catch(() => ({})) as Record<string, unknown>;
    const err = String(raw["error"] ?? "unknown_error");
    const desc = String(raw["error_description"] ?? "");
    throw new Error(`Microsoft OAuth refresh failed (${response.status}): ${err}${desc ? ` — ${desc}` : ""}`);
  }

  const raw = (await response.json()) as Record<string, unknown>;
  return parseTokenResponse(raw);
}

function parseTokenResponse(raw: Record<string, unknown>): OAuthTokens {
  const accessToken = String(raw["access_token"] ?? "");
  if (!accessToken) {
    throw new Error("Microsoft OAuth response missing access_token.");
  }
  const expiresIn = Number(raw["expires_in"] ?? 0);
  const tenantId = tenantIdFromIdToken(raw["id_token"]);
  return {
    accessToken,
    refreshToken: String(raw["refresh_token"] ?? ""),
    scope: String(raw["scope"] ?? ""),
    tokenType: String(raw["token_type"] ?? "Bearer"),
    expiresAt: expiresIn > 0 ? Math.floor(Date.now() / 1000) + expiresIn : 0,
    ...(tenantId !== undefined ? { tenantId } : {}),
  };
}
