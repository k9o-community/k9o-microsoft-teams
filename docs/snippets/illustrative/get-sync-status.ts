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
