# Microsoft Teams usage guide

Tasks, in the order you do them. The route is in the [API reference](api-reference.md); the placeholders are in the [README](README.md#8-placeholders). Each snippet calls the extension through its handle, `k9o.extensions.get("microsoft-teams")` from `@k9o/core`, and needs a caller with the `PROJECT_VIEWER` role or higher. The handle method is the `x-k9o-method` of the operation in `openapi.yaml`, written `group.verb`: `GET /sync/status` is `sync.status`. The input object holds the route's query parameters under `query`, and no other key; the result holds the fields of its `200` answer. A handle method sends one request to the extension's declared route, with the caller's credential, and the gateway admits operator sessions only.

| Placeholder | Meaning |
|---|---|
| `<tenant-id>` | The Microsoft (Entra) tenant id, the `tenant_id` of a `teams_sync_state` row. |

## Contents

1. [Read the sync state of a tenant](#1-read-the-sync-state-of-a-tenant)
2. [Check subscriptions and the access token](#2-check-subscriptions-and-the-access-token)
3. [Use the Console page](#3-use-the-console-page)

## 1. Read the sync state of a tenant

**Goal**: get the counts, subscription health and event totals of one tenant.

**Before you start**: the extension is enabled, so its tables exist, and `teams_sync_state` has a row for the tenant.

1. Send `GET /sync/status?tenant_id=<tenant-id>`.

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

The same call with curl:

`snippets/illustrative/get-sync-status.sh`

```sh
# Illustrative: shows the shape of the call. Replace the placeholders for your project.
# Read the connection and sync state of one Microsoft tenant.
# Needs a caller with the PROJECT_VIEWER role or higher.
curl -X GET "<gateway-url>/@<project-slug>/extensions/microsoft-teams/api/sync/status?tenant_id=<tenant-id>" \
  -H "Authorization: Bearer <operator-token>" \
  -H "Accept: application/json"
```

**Check**: `200` with `tenant_id`, `token_expires_at`, the five counts, `subscriptions` and `per_event_type`. A count is the number of rows of that tenant in the matching table, so a table nothing has written to counts `0`.

**When it goes wrong**: `404 not_found` (no `teams_sync_state` row for that id; the function the extension serves does not create it); `400 invalid_request` (no `tenant_id`).

**Next**: task 2.

## 2. Check subscriptions and the access token

**Goal**: see whether the tenant's subscriptions and token need attention.

**Before you start**: task 1 answers `200`.

1. Read `subscriptions`: `active`, `expired`, `renewal_failed` and `deleted` count the rows of `teams_subscription_state` by `status`; `next_expiry_at` is the soonest `expiration_date_time` among the `active` ones.
2. Compare `token_expires_at` with the current time. `0` means no expiry.

`snippets/illustrative/check-subscriptions.ts`

Illustrative: shows the shape of the call. Replace the placeholders for your project.

```ts
// Read the sync state and report whether the subscriptions and the access token need attention.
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
  const nowSeconds = Math.floor(Date.now() / 1000);
  const tokenExpired = state.token_expires_at !== 0 && state.token_expires_at <= nowSeconds;
  const { active, expired, renewal_failed } = state.subscriptions;
  console.log({ tokenExpired, active, expired, renewal_failed, next_expiry_at: state.subscriptions.next_expiry_at });
} catch (error) {
  console.log(`Error: ${error instanceof Error ? error.message : error}`);
}
```

The same call with curl:

`snippets/illustrative/check-subscriptions.sh`

```sh
# Illustrative: shows the shape of the call. Replace the placeholders for your project.
# Read the sync state; check subscriptions.renewal_failed, subscriptions.expired and token_expires_at in the answer.
# Needs a caller with the PROJECT_VIEWER role or higher.
curl -X GET "<gateway-url>/@<project-slug>/extensions/microsoft-teams/api/sync/status?tenant_id=<tenant-id>" \
  -H "Authorization: Bearer <operator-token>" \
  -H "Accept: application/json"
```

**Check**: `renewal_failed` and `expired` are `0`, `active` is above `0`, and `tokenExpired` is `false`.

**When it goes wrong**: a `status` other than the four counted (`active`, `expired`, `renewal_failed`, `deleted`) is in none of the counts. The route reports what the tables hold; it does not renew a subscription or refresh a token.

**Next**: task 3.

## 3. Use the Console page

**Goal**: read the same state in the Console.

1. Open the extension's **Connection and sync** page for a tenant (`/extensions-admin/microsoft-teams/tenants/:tenant_id/state`).
2. Read the pills: **Connected** (token has no expiry or has not expired) or **Token expired**; and the subscription pill (`N active subscriptions`, `N subscriptions expired`, `N renewals failed` or `No active subscriptions`).
3. Press **Refresh** to read again.

**Check**: the four tiles (Teams, Channels, Messages, Meetings), the tenant details and the **Events by type** table match task 1.

**When it goes wrong**: "No sync recorded yet" is a `404` from the route (no `teams_sync_state` row). "No tenant selected" means the page was opened without a tenant id. The page is read-only; it has no connect, install or action control.

