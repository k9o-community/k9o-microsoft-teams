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
