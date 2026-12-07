/**
 * k9o-microsoft-teams — Microsoft Identity Platform token rotation.
 *
 * Background tick calls rotateAccessToken when the current access token
 * is within rotation_window_secs of expiry. If the Microsoft Identity
 * Platform refresh fails (HTTP 4xx / network error), throws
 * MICROSOFT_TEAMS_TOKEN_REFRESH_FAILED; caller emits token.expired audit
 * event and surfaces to operator.
 *
 * Token cipher is persisted per-tenant via the Kibo namespace under
 * labelled keys: "ms-teams-access-token" + "ms-teams-refresh-token".
 * After successful rotation the caller is responsible for updating the
 * in-memory _state.tokenCipher for the active session.
 */

import type { ExtensionClient } from "@k9o/extension-runtime";
import { MicrosoftTeamsErrorCode } from "./errors.ts";
import { refreshTokens, type OAuthConfig, type OAuthTokens } from "./oauth.ts";

export type TokenClient = {
  kibo: ExtensionClient["kibo"];
  tables: ExtensionClient["tables"];
  fetch: (url: string, opts?: RequestInit) => Promise<Response>;
};

export type TokenCipher = {
  accessCt: string;
  refreshCt: string;
  keyId: string;
};

export type RotateResult = {
  newTokens: OAuthTokens;
  newCipher: TokenCipher;
};

/**
 * rotateAccessToken — decrypt the current refresh token, exchange with Microsoft,
 * re-encrypt the new token pair under Kibo, update teams_sync_state.token_expires_at.
 *
 * Throws MICROSOFT_TEAMS_TOKEN_REFRESH_FAILED if the Microsoft Identity Platform
 * refresh call fails (HTTP 4xx returned from egress proxy).
 */
export async function rotateAccessToken(
  cipher: TokenCipher,
  oauthConfig: Pick<OAuthConfig, "clientId" | "clientSecret" | "tenantId">,
  tenantId: string,
  k9o: TokenClient,
): Promise<RotateResult> {
  // 1. Decrypt the stored refresh token from Kibo.
  const { data: refreshDecrypted } = await k9o.kibo.decrypt(cipher.refreshCt, cipher.keyId);
  const refreshToken = refreshDecrypted.plaintext;

  if (!refreshToken) {
    throw new Error(
      `${MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_TOKEN_REFRESH_FAILED}: no refresh token stored`,
    );
  }

  // 2. Exchange refresh token with Microsoft Identity Platform.
  let newTokens: OAuthTokens;
  try {
    newTokens = await refreshTokens(oauthConfig, refreshToken, {
      fetch: k9o.fetch,
    } as Parameters<typeof refreshTokens>[2]);
  } catch (err) {
    throw new Error(
      `${MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_TOKEN_REFRESH_FAILED}: ${String(err)}`,
    );
  }

  // 3. Re-encrypt new tokens under Kibo.
  const [{ data: accessEnc }, { data: refreshEnc }] = await Promise.all([
    k9o.kibo.encrypt(newTokens.accessToken, "ms-teams-access-token"),
    k9o.kibo.encrypt(newTokens.refreshToken ?? "", "ms-teams-refresh-token"),
  ]);

  const newCipher: TokenCipher = {
    accessCt: accessEnc.ciphertext,
    refreshCt: refreshEnc.ciphertext,
    keyId: accessEnc.keyId,
  };

  // 4. Update token_expires_at in teams_sync_state for the tenant.
  await k9o.tables.upsert(
    "teams_sync_state",
    {
      tenant_id: tenantId,
      token_expires_at: newTokens.expiresAt,
    },
    { conflictTarget: ["tenant_id"] },
  );

  return { newTokens, newCipher };
}

/**
 * shouldRotate — returns true when the access token expires within
 * the given rotation window.
 *
 * @param tokenExpiresAtSecs - unix seconds when access token expires (0 = non-expiring)
 * @param rotationWindowSecs - rotate when expiry is within this window (default 300s)
 * @param nowSecs - injectable clock for tests
 */
export function shouldRotate(
  tokenExpiresAtSecs: number,
  rotationWindowSecs: number = 300,
  nowSecs: number = Math.floor(Date.now() / 1000),
): boolean {
  if (tokenExpiresAtSecs === 0) return false;
  return tokenExpiresAtSecs - nowSecs <= rotationWindowSecs;
}
