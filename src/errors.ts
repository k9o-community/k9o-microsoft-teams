/**
 * k9o-microsoft-teams — extension-typed-binding error codes.
 *
 * All MICROSOFT_TEAMS_* codes are extension-emitted per error-code namespace
 * boundary Rule 1 + Rule 2: extension-emitted codes use <SLUG_SCREAMING_CASE>_*
 * prefix. K9O_* platform-canonical codes (K9O_WEBHOOK_SIGNATURE_INVALID,
 * K9O_UNAUTHORIZED, etc.) are emitted by the platform substrate and are NOT
 * declared here.
 */

/** Extension-emitted error codes. */
export const MicrosoftTeamsErrorCode = {
  /** Microsoft Graph returned HTTP 429; Retry-After header applies. */
  MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED: "MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED",

  /** PATCH /subscriptions/{id} renewal call failed; subscription expiry imminent. */
  MICROSOFT_TEAMS_SUBSCRIPTION_RENEWAL_FAILED: "MICROSOFT_TEAMS_SUBSCRIPTION_RENEWAL_FAILED",

  /** Microsoft Identity Platform refresh-token exchange failed; operator must re-authorize. */
  MICROSOFT_TEAMS_TOKEN_REFRESH_FAILED: "MICROSOFT_TEAMS_TOKEN_REFRESH_FAILED",

  /** Connected tenant lacks the Graph permission scope declared at install. */
  MICROSOFT_TEAMS_TENANT_NOT_ENTITLED: "MICROSOFT_TEAMS_TENANT_NOT_ENTITLED",

  /**
   * Subscription validation-token round-trip did not complete within 10 s.
   * Graph will not create the subscription; operator can retry.
   */
  MICROSOFT_TEAMS_VALIDATION_TOKEN_HANDSHAKE_FAILED: "MICROSOFT_TEAMS_VALIDATION_TOKEN_HANDSHAKE_FAILED",
} as const;

export type MicrosoftTeamsErrorCode =
  (typeof MicrosoftTeamsErrorCode)[keyof typeof MicrosoftTeamsErrorCode];
