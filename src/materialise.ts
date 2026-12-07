/**
 * k9o-microsoft-teams — entity materialisation handlers.
 *
 * Dispatches each NormalisedNotification to the correct per-entity upsert.
 * All writes are idempotent: upsert ON CONFLICT on the table PK.
 *
 * Entity routing:
 *   channel_message → teams_messages (resource_type = 'channel_message')
 *   chat_message    → teams_messages (resource_type = 'chat_message')
 *   channel         → teams_channels
 *   team_member     → teams_workspaces (the team anchor only; no member row is kept)
 *   online_meeting  → teams_meetings
 *
 * teams_workspaces is materialised from team-membership notifications
 * (the team_id extracted from the resource URI serves as the workspace
 * anchor; full team entity data requires a Graph enrichment call which
 * is deferred to the backfill path as an implementation choice).
 *
 * teams_events ledger is written first (append-only) for every notification
 * regardless of resource type — PK dedup by notification_id prevents
 * double-write on Graph redelivery.
 */

import type { ExtensionClient } from "@k9o/extension-runtime";
import type { NormalisedNotification } from "./webhook.ts";

export type MaterialiseClient = {
  tables: ExtensionClient["tables"];
};

// ---------------------------------------------------------------------------
// Event ledger append
// ---------------------------------------------------------------------------

/**
 * appendEventLedger — write the parsed fields of the notification (ids, types, time; not the notification body) to teams_events.
 * Primary key is notification_id (Graph notification.id); upsert is
 * effectively a no-op on redelivery.
 */
export async function appendEventLedger(
  n: NormalisedNotification,
  k9o: MaterialiseClient,
): Promise<void> {
  await k9o.tables.upsert(
    "teams_events",
    {
      notification_id: n.notificationId,
      subscription_id: n.subscriptionId,
      change_type: n.changeType,
      resource_type: n.resourceType,
      resource_data_id: n.resourceDataId,
      tenant_id: n.tenantId,
      received_at: new Date(n.receivedAtMs).toISOString(),
    },
    { conflictTarget: ["notification_id"] },
  );
}

// ---------------------------------------------------------------------------
// Per-entity materialisers
// ---------------------------------------------------------------------------

/**
 * materialiseMessage — upsert into teams_messages for both channel_message
 * and chat_message resource types. PK is (tenant_id, channel_id, message_id)
 * — for chat_message events, channel_id carries the chatId.
 */
export async function materialiseMessage(
  n: NormalisedNotification,
  k9o: MaterialiseClient,
): Promise<void> {
  if (n.resourceType !== "channel_message" && n.resourceType !== "chat_message") return;

  const channelOrChatId = extractChannelOrChatId(n.resource, n.resourceType);

  await k9o.tables.upsert(
    "teams_messages",
    {
      tenant_id: n.tenantId,
      channel_id: channelOrChatId,
      message_id: n.resourceId,
      resource_type: n.resourceType,
      change_type: n.changeType,
      last_event_at: new Date(n.receivedAtMs).toISOString(),
    },
    { conflictTarget: ["tenant_id", "channel_id", "message_id"] },
  );
}

/**
 * materialiseChannel — upsert into teams_channels from channel lifecycle events.
 */
export async function materialiseChannel(
  n: NormalisedNotification,
  k9o: MaterialiseClient,
): Promise<void> {
  if (n.resourceType !== "channel") return;

  const { teamId, channelId } = parseChannelResource(n.resource);

  await k9o.tables.upsert(
    "teams_channels",
    {
      tenant_id: n.tenantId,
      team_id: teamId,
      channel_id: channelId,
      last_change_type: n.changeType,
      last_event_at: new Date(n.receivedAtMs).toISOString(),
    },
    { conflictTarget: ["tenant_id", "team_id", "channel_id"] },
  );
}

/**
 * materialiseUser — anchor the teams_workspaces row from a team membership change event.
 * A membership notification names the membership record, not the person, so no member row is written.
 */
export async function materialiseUser(
  n: NormalisedNotification,
  k9o: MaterialiseClient,
): Promise<void> {
  if (n.resourceType !== "team_member") return;

  await materialiseWorkspaceFromTeamId(n.tenantId, parseMemberTeamId(n.resource), n.changeType, n.receivedAtMs, k9o);
}

/**
 * materialiseMeeting — upsert into teams_meetings from online meeting lifecycle events.
 */
export async function materialiseMeeting(
  n: NormalisedNotification,
  k9o: MaterialiseClient,
): Promise<void> {
  if (n.resourceType !== "online_meeting") return;

  await k9o.tables.upsert(
    "teams_meetings",
    {
      tenant_id: n.tenantId,
      meeting_id: n.resourceId,
      last_change_type: n.changeType,
      last_event_at: new Date(n.receivedAtMs).toISOString(),
    },
    { conflictTarget: ["tenant_id", "meeting_id"] },
  );
}

/**
 * materialiseWorkspaceFromTeamId — anchor a minimal teams_workspaces row
 * from a team_id extracted from a membership or channel notification.
 * Full team-entity enrichment (display_name, description) happens at backfill.
 */
export async function materialiseWorkspaceFromTeamId(
  tenantId: string,
  teamId: string,
  changeType: string,
  receivedAtMs: number,
  k9o: MaterialiseClient,
): Promise<void> {
  if (!teamId) return;
  await k9o.tables.upsert(
    "teams_workspaces",
    {
      tenant_id: tenantId,
      team_id: teamId,
      last_change_type: changeType,
      last_event_at: new Date(receivedAtMs).toISOString(),
    },
    { conflictTarget: ["tenant_id", "team_id"] },
  );
}

// ---------------------------------------------------------------------------
// Top-level dispatcher
// ---------------------------------------------------------------------------

/**
 * materialiseNotification — append to event ledger + route to entity materialiser.
 *
 * Idempotent: all upserts use conflict targets on PK columns. Safe to call
 * on Graph redeliveries.
 */
export async function materialiseNotification(
  n: NormalisedNotification,
  k9o: MaterialiseClient,
): Promise<void> {
  // 1. Append to raw event ledger (always — PK dedup on redelivery).
  await appendEventLedger(n, k9o);

  // 2. Route to per-entity materialiser.
  switch (n.resourceType) {
    case "channel_message":
    case "chat_message":
      await materialiseMessage(n, k9o);
      break;
    case "channel":
      await materialiseChannel(n, k9o);
      // Also anchor workspace from team_id in channel resource URI.
      await materialiseWorkspaceFromTeamId(
        n.tenantId,
        parseChannelResource(n.resource).teamId,
        n.changeType,
        n.receivedAtMs,
        k9o,
      );
      break;
    case "team_member":
      await materialiseUser(n, k9o);
      break;
    case "online_meeting":
      await materialiseMeeting(n, k9o);
      break;
    default:
      // unknown resource type — event ledger write is sufficient
      break;
  }

  // 3. Advance the tenant's cursor on teams_sync_state (the row install wrote). An update, not an upsert: with no row
  //    (no tenant was known at install) it changes nothing, and it never invents a row the NOT NULL `scope` would refuse.
  await k9o.tables.update(
    "teams_sync_state",
    { last_notification_id: n.notificationId, last_event_received: new Date(n.receivedAtMs).toISOString() },
    { tenant_id: n.tenantId },
  );
}

// ---------------------------------------------------------------------------
// Private URI parsers
// ---------------------------------------------------------------------------

function extractChannelOrChatId(resource: string, resourceType: string): string {
  if (resourceType === "channel_message") {
    // /teams/{teamId}/channels/{channelId}/messages/{messageId}
    const m = resource.match(/\/channels\/([^/]+)\/messages\//);
    return m?.[1] ?? "";
  }
  // chat_message: /chats/{chatId}/messages/{messageId}
  const m = resource.match(/\/chats\/([^/]+)\/messages\//);
  return m?.[1] ?? "";
}

function parseChannelResource(resource: string): { teamId: string; channelId: string } {
  // /teams/{teamId}/channels/{channelId} (may or may not have trailing /messages/...)
  const m = resource.match(/\/teams\/([^/]+)\/channels\/([^/]+)/);
  return { teamId: m?.[1] ?? "", channelId: m?.[2] ?? "" };
}

function parseMemberTeamId(resource: string): string {
  // /teams/{teamId}/members/{memberId}
  return resource.match(/\/teams\/([^/]+)\/members\//)?.[1] ?? "";
}
