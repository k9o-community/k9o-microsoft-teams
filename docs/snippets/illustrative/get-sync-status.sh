# Illustrative: shows the shape of the call. Replace the placeholders for your project.
# Read the connection and sync state of one Microsoft tenant.
# Needs a caller with the PROJECT_VIEWER role or higher.
curl -X GET "<gateway-url>/@<project-slug>/extensions/microsoft-teams/api/sync/status?tenant_id=<tenant-id>" \
  -H "Authorization: Bearer <operator-token>" \
  -H "Accept: application/json"
