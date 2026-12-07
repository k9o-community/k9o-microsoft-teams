# Microsoft Teams API reference

Every route, table, flag and error of Microsoft Teams. For orientation, see the [README](README.md).

URL of the route: `<gateway-url>/@<project-slug>/extensions/microsoft-teams/api<path>`, where `<path>` is the route path as listed here. The route takes `Authorization: Bearer <operator-token>` and the role `PROJECT_VIEWER` or higher.

An error answer is `{ "code", "message" }`.

## Contents

1. [Functions](#1-functions)
2. [Routes](#2-routes)
3. [Tables](#3-tables)
4. [Schedules](#4-schedules)
5. [Settings](#5-settings)
6. [Events the extension writes](#6-events-the-extension-writes)
7. [Errors](#7-errors)

## 1. Functions

One function, `host` (Bun, sandbox tier, `function/main.ts`), serves the Console route `GET /sync/status`. It registers no lifecycle hook and no webhook ingress.

## 2. Routes

### `GET /sync/status`

Handle method: `sync.status`

Returns the connection and sync state of one Microsoft tenant, built from the extension's own tables. It makes no Microsoft Graph call.

| | |
|---|---|
| Called by | operator token; the Console **Connection and sync** page |
| Needs | `PROJECT_VIEWER` or higher, in the project |
| Idempotent | yes (read only) |
| Limits | counts are exact up to 10,000 rows a table per tenant |

**Input** (query)

| Field | Type | Required | Notes |
|---|---|---|---|
| `tenant_id` | string | yes | The Microsoft (Entra) tenant id. Leading and trailing spaces are removed; empty is refused. |

**Output** (`200`). Times are unix seconds.

| Field | Type | Notes |
|---|---|---|
| `tenant_id` | string | As asked. |
| `installed_at` | integer | `installed_at` of the `teams_sync_state` row. Absent when empty. |
| `last_event_received_at` | integer | `last_event_received` of that row. Absent when empty. |
| `token_expires_at` | integer | `token_expires_at` of that row. `0` means the token does not expire. |
| `workspace_count`, `channel_count`, `message_count`, `meeting_count` | integer | Rows of the tenant in `teams_workspaces`, `teams_channels`, `teams_messages`, `teams_meetings`. |
| `subscriptions` | object | `active`, `expired`, `renewal_failed`, `deleted` (integer: rows of `teams_subscription_state` with `status` `active`, `expired`, `renewal_failed`, `deleted`) and `next_expiry_at` (integer: the soonest `expiration_date_time` among the `active` rows; absent when there is none). |
| `per_event_type` | array of object | One entry per event type, most events first, ties by name: `event_type` (`<resource_type>.<change_type>`, or `<resource_type>` when the change type is empty), `events_consumed` (integer), `last_event_at` (integer, absent when no event has a time). Built from the newest 10,000 `teams_events` rows of the tenant; rows with an empty `resource_type` are skipped. |

Only rows whose `tenant_id` equals `tenant_id` are counted. The route reads an allowlist of columns, so the granted scope, the last notification id, ciphertext, payloads and message text are never read.

**Errors**

| Code | Status | When | What to do |
|---|---|---|---|
| `invalid_request` | 400 | `tenant_id` is missing or empty. | Pass `tenant_id`. |
| `not_found` | 404 | `teams_sync_state` has no row for the tenant. | Check the id. |

**Example**: `snippets/illustrative/get-sync-status.ts` and `check-subscriptions.ts` (SDK), then `snippets/illustrative/get-sync-status.sh` and `check-subscriptions.sh` (curl)

## 3. Tables

Seven tables of the extension in your project, created by the one initial migration, `20260516000001_init`. The route reads all seven and writes none.

| Table | Key | Columns |
|---|---|---|
| `teams_events` | `notification_id` | `subscription_id`, `change_type`, `resource_type`, `resource_data_id`, `tenant_id`, `received_at` (timestamp, default now). Indexed by subscription and time, and by type and time. |
| `teams_subscription_state` | `subscription_id` | `resource`, `change_types` (array of string), `expiration_date_time` (timestamp), `tenant_id`, `registered_at`, `last_renewed_at` (nullable), `status` (default `active`). Indexed by `expiration_date_time`. |
| `teams_workspaces` | `tenant_id`, `team_id` | `display_name`, `description`, `last_change_type`, `last_event_at`. |
| `teams_channels` | `tenant_id`, `team_id`, `channel_id` | `last_change_type`, `last_event_at`. |
| `teams_messages` | `tenant_id`, `channel_id`, `message_id` | `resource_type`, `change_type`, `last_event_at`. Indexed by type and time. |
| `teams_meetings` | `tenant_id`, `meeting_id` | `start_date_time` (nullable), `end_date_time` (nullable), `last_change_type`, `last_event_at`. Indexed by tenant and start. |
| `teams_sync_state` | `tenant_id` | `scope`, `last_notification_id` (nullable), `last_event_received` (nullable), `token_expires_at` (integer, default `0`), `installed_at` (default now). |

Only the extension reads and writes them. No notification body, organizer, user id or user name is stored. A read through the route returns at most 1,000 rows a page and the route stops after 10 pages. There is no retention rule; the extension deletes no row.

## 4. Schedules

None. The extension declares no cron expression and no background step.

## 5. Settings

None. The manifest declares five boolean feature flags. The route reads none of them, so a change has no effect.

| Flag | Default | Scope |
|---|---|---|
| `transparency_anchor_emit_enabled` | `false` | project |
| `custody_mode_mandatory` | `false` | runtime |
| `adaptive_card_outbound_enabled` | `true` | project |
| `online_meeting_orchestration_enabled` | `false` | project |
| `audit_per_message_event_enabled` | `false` | project |

## 6. Events the extension writes

None. The function writes no audit event and triggers no workflow.

## 7. Errors

| Code | Status | Meaning | Retry |
|---|---|---|---|
| `invalid_request` | 400 | `tenant_id` is missing or empty. | After a fix. |
| `not_found` | 404 | No `teams_sync_state` row for the tenant. | Once a row exists. |

The gateway answers `K9O_UNAUTHORIZED` and `K9O_FORBIDDEN` before a request reaches the extension.
