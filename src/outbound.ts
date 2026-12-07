/**
 * k9o-microsoft-teams — outbound API surface.
 *
 * Implements the Stack-SDK call shapes:
 *
 *   teams.chat.postChannelMessage({ teamId, channelId, content, contentType })
 *   teams.chat.sendAdaptiveCard({ chatId, card })
 *   teams.meetings.create({ subject, startDateTime, endDateTime })
 *   teams.teams.addMember({ teamId, userId, roles })
 *   teams.sync.state({ tenantId })
 *
 * All calls use makeGraphFetch to proxy through k9o.fetch (manifest egress
 * allowlist enforced platform-side). All outbound calls emit audit events
 * via emitOutboundApiApplied / emitOutboundApiFailed.
 *
 * Maker-Checker gating is composed via k9o.policy when the
 * mc_outbound_threshold_messages_per_hour feature flag applies. The Maker-Checker
 * integration point is declared here and is not wired to a policy namespace.
 */

import type { ExtensionClient } from "@k9o/extension-runtime";
import { makeGraphFetch, graphPost, type GraphFetch } from "./graph.ts";
import { MicrosoftTeamsErrorCode } from "./errors.ts";
import { emitOutboundApiApplied, emitOutboundApiFailed } from "./audit.ts";

// ---------------------------------------------------------------------------
// Error-classification helpers
// ---------------------------------------------------------------------------

/**
 * isTenantEntitlementError — detect Graph 403 Authorization_RequestDenied.
 *
 * Graph returns HTTP 403 with error code "Authorization_RequestDenied" when the
 * access token does not have a required permission scope for the target resource.
 * This is a hard invariant: callers MUST surface this as
 * MICROSOFT_TEAMS_TENANT_NOT_ENTITLED so Kilimanjaro can present actionable
 * guidance (re-consent with expanded scopes) rather than a generic error.
 */
function isTenantEntitlementError(err: unknown): boolean {
  const msg = String(err);
  return (
    msg.includes("(403)") &&
    (msg.includes("Authorization_RequestDenied") ||
      msg.toLowerCase().includes("forbidden") ||
      msg.toLowerCase().includes("access denied") ||
      msg.toLowerCase().includes("insufficient privileges"))
  );
}

export type OutboundClient = {
  tables: ExtensionClient["tables"];
  audit: ExtensionClient["audit"];
  fetch: (url: string, opts?: RequestInit) => Promise<Response>;
};

// ---------------------------------------------------------------------------
// chat namespace
// ---------------------------------------------------------------------------

export type PostChannelMessageParams = {
  teamId: string;
  channelId: string;
  content: string;
  contentType?: "html" | "text";
};

export type PostChannelMessageResult = {
  id: string;
  createdDateTime: string;
};

/**
 * postChannelMessage — send a message to a Teams channel.
 *
 * POST /teams/{teamId}/channels/{channelId}/messages
 */
export async function postChannelMessage(
  params: PostChannelMessageParams,
  graphFetch: GraphFetch,
  k9o: OutboundClient,
  tenantId: string,
): Promise<PostChannelMessageResult> {
  const operation = "chat.postChannelMessage";
  try {
    const result = await graphPost<Record<string, unknown>>(
      graphFetch,
      `/teams/${params.teamId}/channels/${params.channelId}/messages`,
      {
        body: {
          contentType: params.contentType ?? "text",
          content: params.content,
        },
      },
    );
    await emitOutboundApiApplied(k9o.audit, operation, tenantId);
    return {
      id: String(result["id"] ?? ""),
      createdDateTime: String(result["createdDateTime"] ?? ""),
    };
  } catch (err) {
    if (isTenantEntitlementError(err)) {
      await emitOutboundApiFailed(k9o.audit, operation, tenantId, MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_TENANT_NOT_ENTITLED);
      throw new Error(MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_TENANT_NOT_ENTITLED);
    }
    const code = String(err).includes(MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED)
      ? MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED
      : "GRAPH_CALL_FAILED";
    await emitOutboundApiFailed(k9o.audit, operation, tenantId, code);
    throw err;
  }
}

export type SendAdaptiveCardParams = {
  chatId: string;
  card: Record<string, unknown>;
};

export type SendAdaptiveCardResult = {
  id: string;
  createdDateTime: string;
};

/**
 * sendAdaptiveCard — send an Adaptive Card to a Teams chat.
 *
 * POST /chats/{chatId}/messages with content type "html" wrapping the
 * adaptive card attachment (Graph Adaptive Card send pattern).
 */
export async function sendAdaptiveCard(
  params: SendAdaptiveCardParams,
  graphFetch: GraphFetch,
  k9o: OutboundClient,
  tenantId: string,
): Promise<SendAdaptiveCardResult> {
  const operation = "chat.sendAdaptiveCard";
  try {
    const result = await graphPost<Record<string, unknown>>(
      graphFetch,
      `/chats/${params.chatId}/messages`,
      {
        body: {
          contentType: "html",
          content: "<attachment id=\"adaptive-card-1\"></attachment>",
        },
        attachments: [
          {
            id: "adaptive-card-1",
            contentType: "application/vnd.microsoft.card.adaptive",
            content: JSON.stringify(params.card),
          },
        ],
      },
    );
    await emitOutboundApiApplied(k9o.audit, operation, tenantId);
    return {
      id: String(result["id"] ?? ""),
      createdDateTime: String(result["createdDateTime"] ?? ""),
    };
  } catch (err) {
    if (isTenantEntitlementError(err)) {
      await emitOutboundApiFailed(k9o.audit, operation, tenantId, MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_TENANT_NOT_ENTITLED);
      throw new Error(MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_TENANT_NOT_ENTITLED);
    }
    const code = String(err).includes(MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED)
      ? MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED
      : "GRAPH_CALL_FAILED";
    await emitOutboundApiFailed(k9o.audit, operation, tenantId, code);
    throw err;
  }
}

// ---------------------------------------------------------------------------
// meetings namespace
// ---------------------------------------------------------------------------

export type CreateMeetingParams = {
  subject: string;
  startDateTime: string;   // ISO 8601
  endDateTime: string;     // ISO 8601
  organizerUserId?: string;
};

export type CreateMeetingResult = {
  id: string;
  subject: string;
  startDateTime: string;
  endDateTime: string;
  joinWebUrl: string;
};

/**
 * createMeeting — schedule a new Microsoft Teams online meeting.
 *
 * POST /me/onlineMeetings (or /users/{userId}/onlineMeetings when organizerUserId set).
 */
export async function createMeeting(
  params: CreateMeetingParams,
  graphFetch: GraphFetch,
  k9o: OutboundClient,
  tenantId: string,
): Promise<CreateMeetingResult> {
  const operation = "meetings.create";
  const path = params.organizerUserId
    ? `/users/${params.organizerUserId}/onlineMeetings`
    : "/me/onlineMeetings";
  try {
    const result = await graphPost<Record<string, unknown>>(graphFetch, path, {
      subject: params.subject,
      startDateTime: params.startDateTime,
      endDateTime: params.endDateTime,
    });
    await emitOutboundApiApplied(k9o.audit, operation, tenantId);
    return {
      id: String(result["id"] ?? ""),
      subject: String(result["subject"] ?? params.subject),
      startDateTime: String(result["startDateTime"] ?? params.startDateTime),
      endDateTime: String(result["endDateTime"] ?? params.endDateTime),
      joinWebUrl: String(result["joinWebUrl"] ?? ""),
    };
  } catch (err) {
    if (isTenantEntitlementError(err)) {
      await emitOutboundApiFailed(k9o.audit, operation, tenantId, MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_TENANT_NOT_ENTITLED);
      throw new Error(MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_TENANT_NOT_ENTITLED);
    }
    const code = String(err).includes(MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED)
      ? MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED
      : "GRAPH_CALL_FAILED";
    await emitOutboundApiFailed(k9o.audit, operation, tenantId, code);
    throw err;
  }
}

// ---------------------------------------------------------------------------
// teams namespace
// ---------------------------------------------------------------------------

export type AddMemberParams = {
  teamId: string;
  userId: string;
  roles?: string[];
};

export type AddMemberResult = {
  id: string;
};

/**
 * addMember — add a member (or owner) to a Teams team.
 *
 * POST /teams/{teamId}/members
 */
export async function addMember(
  params: AddMemberParams,
  graphFetch: GraphFetch,
  k9o: OutboundClient,
  tenantId: string,
): Promise<AddMemberResult> {
  const operation = "teams.addMember";
  try {
    const result = await graphPost<Record<string, unknown>>(
      graphFetch,
      `/teams/${params.teamId}/members`,
      {
        "@odata.type": "#microsoft.graph.aadUserConversationMember",
        roles: params.roles ?? [],
        "user@odata.bind": `https://graph.microsoft.com/v1.0/users/${params.userId}`,
      },
    );
    await emitOutboundApiApplied(k9o.audit, operation, tenantId);
    return { id: String(result["id"] ?? "") };
  } catch (err) {
    if (isTenantEntitlementError(err)) {
      await emitOutboundApiFailed(k9o.audit, operation, tenantId, MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_TENANT_NOT_ENTITLED);
      throw new Error(MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_TENANT_NOT_ENTITLED);
    }
    const code = String(err).includes(MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED)
      ? MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED
      : "GRAPH_CALL_FAILED";
    await emitOutboundApiFailed(k9o.audit, operation, tenantId, code);
    throw err;
  }
}

// ---------------------------------------------------------------------------
// sync namespace
// ---------------------------------------------------------------------------

export type SyncStateResult = {
  tenantId: string;
  scope: string;
  lastNotificationId: string | null;
  lastEventReceived: string | null;
  tokenExpiresAt: number;
  installedAt: string;
};

/**
 * getSyncState — read the per-tenant sync cursor from teams_sync_state.
 */
export async function getSyncState(
  tenantId: string,
  k9o: OutboundClient,
): Promise<SyncStateResult | null> {
  const { rows } = await k9o.tables.query(
    "teams_sync_state",
    { tenant_id: tenantId },
    { limit: 1 },
  );
  const row = rows[0];
  if (!row) return null;
  return {
    tenantId: String(row["tenant_id"] ?? tenantId),
    scope: String(row["scope"] ?? ""),
    lastNotificationId: row["last_notification_id"] != null
      ? String(row["last_notification_id"])
      : null,
    lastEventReceived: row["last_event_received"] != null
      ? String(row["last_event_received"])
      : null,
    tokenExpiresAt: Number(row["token_expires_at"] ?? 0),
    installedAt: String(row["installed_at"] ?? ""),
  };
}

// ---------------------------------------------------------------------------
// makeGraphClient — wire accessToken + k9o.fetch into GraphFetch
// ---------------------------------------------------------------------------

/**
 * makeOutboundGraphFetch — convenience wrapper used by main.ts to build
 * the GraphFetch instance from the current session's decrypted access token.
 */
export { makeGraphFetch };
