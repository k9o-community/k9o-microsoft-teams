# Microsoft Teams

Microsoft Teams shows the connection and sync state of one connected Microsoft tenant: counts of teams, channels, messages and meetings, the health of its Microsoft Graph change-notification subscriptions, and the events received by type. It reads only its own tables in your project and calls no outside host.

## Contents

1. [Quick start](#1-quick-start)
2. [What it does and does not do](#2-what-it-does-and-does-not-do)
3. [Requirements](#3-requirements)
4. [Install and configure](#4-install-and-configure)
5. [Troubleshooting](#5-troubleshooting)
6. [What it stores and where it sends data](#6-what-it-stores-and-where-it-sends-data)
7. [Limits](#7-limits)
8. [Placeholders](#8-placeholders)
9. [Where to go next](#9-where-to-go-next)

## 1. Quick start

Read the sync state of a tenant. Enabling the extension creates its tables ([section 4](#4-install-and-configure)); the call needs an operator token with the `PROJECT_VIEWER` role or higher ([section 3](#3-requirements)).

`snippets/illustrative/get-sync-status.ts`

Illustrative: shows the shape of the call. Replace the placeholders for your project.

```ts
// Read the connection and sync state of one Microsoft tenant.
// Needs a caller with the PROJECT_VIEWER role or higher.
import { createClient } from "@k9o/core";

const k9o = createClient({
  apiKey: process.env.K9O_API_KEY,
  orgSlug: "<org-slug>",
  projectSlug: "<project-slug>",
});

const teams = k9o.extensions.get("microsoft-teams");

try {
  const state = await teams.sync.status({ query: { tenant_id: "<tenant-id>" } });
  // Times are unix seconds. token_expires_at 0 means the token does not expire.
  console.log(state.token_expires_at, state.subscriptions, state.per_event_type);
} catch (error) {
  // invalid_request: tenant_id is missing or empty.
  // not_found: no teams_sync_state row exists for this tenant id.
  console.log(`Error: ${error instanceof Error ? error.message : error}`);
}
```

The answer is `200` with the fields listed in the [API reference](api-reference.md#2-routes) when `teams_sync_state` has a row for `<tenant-id>`, and `404 not_found` when it has none.

The [usage guide](usage-guide.md) checks the subscriptions and the token and uses the Console page. More files are in [snippets/](snippets/).

## 2. What it does and does not do

It does:

- Answer `GET /sync/status?tenant_id=<tenant-id>`, served at `<gateway-url>/@<project-slug>/extensions/microsoft-teams/api/sync/status`, with the counts, subscription health, token expiry and per-event-type totals of one tenant, built from the extension's own tables.
- Show the same data on a read-only Console page, **Connection and sync**, with a Refresh button, framed at `/extensions-admin/microsoft-teams/tenants/:tenant_id/state`.
- Create seven tables in your project ([section 6](#6-what-it-stores-and-where-it-sends-data)) and read them.

It does not:

- Connect a Microsoft tenant. The function it serves has no install, OAuth callback or token-refresh route, so it never writes `teams_sync_state`. The route answers `404 not_found` for a tenant id that has no row there.
- Receive Microsoft Graph change notifications. The manifest declares no webhook ingress, so nothing writes `teams_events`, `teams_messages` or the other entity tables.
- Create, renew or delete Graph subscriptions, send messages or Adaptive Cards, create meetings, or backfill history. `openapi.yaml` lists `/install`, `/uninstall`, `/webhook` and `/sync/backfill`; the function handles none of them.
- Call Microsoft Graph, hold a Microsoft token, or read any setting. The five feature flags in the manifest are not read by the route.
- Return tokens, secrets, scopes, message text or raw rows. The route reads an allowlist of columns and returns counts and times.

## 3. Requirements

- An operator token with the `PROJECT_VIEWER` role or higher. It is the only role the route needs.
- The extension's three table grants on its own tables (`create`, `read` and `schema` on `_self`), which the manifest declares.
- Rows in `teams_sync_state` for the tenant you ask about. The route reads them whatever wrote them.
- `@k9o/core`, the client the Quick start example imports.

## 4. Install and configure

Enabling the extension creates the tables from its migrations. It has no settings and takes no configuration. The manifest declares five boolean feature flags (`transparency_anchor_emit_enabled`, `custody_mode_mandatory`, `adaptive_card_outbound_enabled`, `online_meeting_orchestration_enabled`, `audit_per_message_event_enabled`); the route reads none of them, so changing one changes nothing the extension does. See the [API reference](api-reference.md#5-settings).

The route is `GET /sync/status`, served at `<gateway-url>/@<project-slug>/extensions/microsoft-teams/api/sync/status` for an operator token with the `PROJECT_VIEWER` role or higher. The Console page is framed at `/extensions-admin/microsoft-teams/tenants/:tenant_id/state`. See the [API reference](api-reference.md).

## 5. Troubleshooting

| You see | Cause | Fix |
|---|---|---|
| `404 not_found` | `teams_sync_state` has no row for that `tenant_id`. | Check the id. The function never writes the row. |
| `400 invalid_request` | `tenant_id` is missing or empty. | Pass `?tenant_id=`. |
| Console: "No sync recorded yet" | The route answered `404`. | As for `404 not_found`. |
| Console: "No tenant selected" | The page was opened without a tenant id. | Open it from the Console tenant list. |
| `K9O_UNAUTHORIZED`, `K9O_FORBIDDEN` | The gateway refused the token or role. | Use an operator token with `PROJECT_VIEWER` or higher. |

## 6. What it stores and where it sends data

**Stores**, in seven tables of your project: `teams_events`, `teams_subscription_state`, `teams_workspaces`, `teams_channels`, `teams_messages`, `teams_meetings` and `teams_sync_state`. The served function only reads them; it writes no row.

**Sends**: nothing. The function makes no outbound request.

## 7. Limits

| Limit | Value |
|---|---|
| Rows read per table | 1,000 a page, 10 pages: counts are exact up to 10,000 rows a table, per tenant |
| Events counted in `per_event_type` | the newest 10,000 of the tenant |
| Calls per route | no limit set by the extension |

## 8. Placeholders

| Placeholder | Meaning |
|---|---|
| `<gateway-url>`, `<project-slug>` | The project's gateway URL and slug. |
| `<org-slug>` | The slug of your organization. |
| `K9O_API_KEY` | An API key of your project, read from the environment variable of that name. |
| `<operator-token>` | An operator token. |
| `<tenant-id>` | The Microsoft (Entra) tenant id, the `tenant_id` column of `teams_sync_state`. |

## 9. Where to go next

- [Usage guide](usage-guide.md): read the state, check subscriptions and the token, use the Console page.
- [API reference](api-reference.md): the route, tables, flags and errors.
- [Snippets](snippets/): the code files the pages quote.
