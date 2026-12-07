/**
 * k9o-microsoft-teams — Microsoft Graph change notification receiver.
 *
 * Microsoft Graph sends change notifications (formerly webhooks) as HTTP POSTs
 * to the registered notification URL. Each POST contains a `value` array of
 * notification objects.
 *
 * Validation handshake: When Graph creates or renews a subscription it sends a POST
 * (empty body) with `?validationToken=<token>` on the notification URL. The endpoint must
 * echo the token back as `text/plain` with a 200 within 10 seconds. Detection keys on the
 * query parameter, not the method.
 *
 * clientState verification: Each notification carries a `clientState` field that
 * must match the value registered when the subscription was created. This provides
 * per-subscription integrity verification.
 *
 * Resource URI examples:
 *   /teams/{teamId}/channels/{channelId}/messages/{messageId}
 *   /chats/{chatId}/messages/{messageId}
 *   /teams/{teamId}/channels/{channelId}
 *   /teams/{teamId}/members/{memberId}
 *   /users/{userId}/onlineMeetings/{meetingId}
 */

export type ChangeType = "created" | "updated" | "deleted" | "unknown";

export type GraphResourceType =
  | "channel_message"
  | "chat_message"
  | "channel"
  | "team_member"
  | "online_meeting"
  | "unknown";

export type NormalisedNotification = {
  /** notification.id field — dedupe key for the event ledger */
  notificationId: string;
  subscriptionId: string;
  changeType: ChangeType;
  /** Raw Graph resource URI */
  resource: string;
  /** Derived from resource URI */
  resourceType: GraphResourceType;
  /** Last path segment of the resource URI */
  resourceId: string;
  tenantId: string;
  clientState: string;
  /** resourceData.id if present */
  resourceDataId: string;
  /** Full notification object preserved verbatim */
  payload: Record<string, unknown>;
  receivedAtMs: number;
};

const KNOWN_CHANGE_TYPES = new Set<string>(["created", "updated", "deleted"]);

/**
 * verifyClientState — constant-time comparison of expected vs received clientState.
 *
 * Microsoft Graph notifications include a `clientState` field set during subscription
 * creation. Verifying it protects against spoofed notifications.
 */
export function verifyClientState(
  expectedClientState: string,
  notificationClientState: string,
): boolean {
  if (!expectedClientState || !notificationClientState) return false;
  if (expectedClientState.length !== notificationClientState.length) return false;
  let diff = 0;
  for (let i = 0; i < expectedClientState.length; i++) {
    diff |= (expectedClientState.charCodeAt(i) ?? 0) ^ (notificationClientState.charCodeAt(i) ?? 0);
  }
  return diff === 0;
}

/**
 * isValidationRequest — detect the Graph subscription validation handshake.
 *
 * Graph sends POST ?validationToken=<token> (empty body) when a subscription is created or renewed.
 */
export function isValidationRequest(query: Record<string, string | undefined>): boolean {
  return query["validationToken"] !== undefined;
}

/**
 * extractValidationToken — extract the validationToken from the query string.
 */
export function extractValidationToken(query: Record<string, string | undefined>): string {
  return String(query["validationToken"] ?? "");
}

/**
 * classifyResourceType — parse Graph resource URI to determine resource type.
 *
 * URI patterns:
 *   /teams/{id}/channels/{id}/messages/{id}  → channel_message
 *   /chats/{id}/messages/{id}                → chat_message
 *   /teams/{id}/channels/{id}                → channel (no /messages/)
 *   /teams/{id}/members/{id}                 → team_member
 *   /users/{id}/onlineMeetings/{id}          → online_meeting
 */
export function classifyResourceType(resource: string): GraphResourceType {
  if (resource.includes("/channels/") && resource.includes("/messages/")) {
    return "channel_message";
  }
  if (resource.includes("/chats/") && resource.includes("/messages/")) {
    return "chat_message";
  }
  if (resource.includes("/channels/")) {
    return "channel";
  }
  if (resource.includes("/members/")) {
    return "team_member";
  }
  if (resource.includes("/onlineMeetings/")) {
    return "online_meeting";
  }
  return "unknown";
}

/**
 * normaliseNotification — convert a single Graph notification object to NormalisedNotification.
 *
 * Called per entry in the `value` array of an inbound Graph notification POST.
 */
export function normaliseNotification(raw: Record<string, unknown>): NormalisedNotification {
  const resource = String(raw["resource"] ?? "");
  const changeTypeRaw = String(raw["changeType"] ?? "");
  const changeType: ChangeType = (KNOWN_CHANGE_TYPES.has(changeTypeRaw) ? changeTypeRaw : "unknown") as ChangeType;

  const resourceData = raw["resourceData"] as Record<string, unknown> | undefined;

  // Extract last path segment as resourceId
  const segments = resource.split("/").filter(Boolean);
  const resourceId = segments[segments.length - 1] ?? "";

  return {
    notificationId: String(raw["id"] ?? ""),
    subscriptionId: String(raw["subscriptionId"] ?? ""),
    changeType,
    resource,
    resourceType: classifyResourceType(resource),
    resourceId,
    tenantId: String(raw["tenantId"] ?? ""),
    clientState: String(raw["clientState"] ?? ""),
    resourceDataId: String(resourceData?.["id"] ?? ""),
    payload: raw,
    receivedAtMs: Date.now(),
  };
}

// ---------------------------------------------------------------------------
// Entity extractors — pull row shapes for materialised view inserts
// ---------------------------------------------------------------------------

export type ChannelMessageRow = {
  tenantId: string;
  teamId: string;
  channelId: string;
  messageId: string;
  changeType: string;
  resource: string;
  lastEventAtMs: number;
};

/**
 * extractChannelMessageRow — extract materialised row for channel message events.
 *
 * Resource URI: /teams/{teamId}/channels/{channelId}/messages/{messageId}
 * Returns null if notification is not of type channel_message.
 */
export function extractChannelMessageRow(n: NormalisedNotification): ChannelMessageRow | null {
  if (n.resourceType !== "channel_message") return null;
  const { teamId, channelId, messageId } = parseChannelMessageUri(n.resource);
  return {
    tenantId: n.tenantId,
    teamId,
    channelId,
    messageId,
    changeType: n.changeType,
    resource: n.resource,
    lastEventAtMs: n.receivedAtMs,
  };
}

export type ChatMessageRow = {
  tenantId: string;
  chatId: string;
  messageId: string;
  changeType: string;
  resource: string;
  lastEventAtMs: number;
};

/**
 * extractChatMessageRow — extract materialised row for chat message events.
 *
 * Resource URI: /chats/{chatId}/messages/{messageId}
 * Returns null if notification is not of type chat_message.
 */
export function extractChatMessageRow(n: NormalisedNotification): ChatMessageRow | null {
  if (n.resourceType !== "chat_message") return null;
  const { chatId, messageId } = parseChatMessageUri(n.resource);
  return {
    tenantId: n.tenantId,
    chatId,
    messageId,
    changeType: n.changeType,
    resource: n.resource,
    lastEventAtMs: n.receivedAtMs,
  };
}

// ---------------------------------------------------------------------------
// Private URI parsers
// ---------------------------------------------------------------------------

type ChannelMessageUriParts = { teamId: string; channelId: string; messageId: string };

function parseChannelMessageUri(resource: string): ChannelMessageUriParts {
  // /teams/{teamId}/channels/{channelId}/messages/{messageId}
  const match = resource.match(
    /\/teams\/([^/]+)\/channels\/([^/]+)\/messages\/([^/]+)/,
  );
  return {
    teamId: match?.[1] ?? "",
    channelId: match?.[2] ?? "",
    messageId: match?.[3] ?? "",
  };
}

type ChatMessageUriParts = { chatId: string; messageId: string };

function parseChatMessageUri(resource: string): ChatMessageUriParts {
  // /chats/{chatId}/messages/{messageId}
  const match = resource.match(/\/chats\/([^/]+)\/messages\/([^/]+)/);
  return {
    chatId: match?.[1] ?? "",
    messageId: match?.[2] ?? "",
  };
}
