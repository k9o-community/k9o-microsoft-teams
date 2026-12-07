# Illustrative: shows the shape of the call. Replace the placeholders for your project.
# Read the sync state; check subscriptions.renewal_failed, subscriptions.expired and token_expires_at in the answer.
# Needs a caller with the PROJECT_VIEWER role or higher.
curl -X GET "<gateway-url>/@<project-slug>/extensions/microsoft-teams/api/sync/status?tenant_id=<tenant-id>" \
  -H "Authorization: Bearer <operator-token>" \
  -H "Accept: application/json"
