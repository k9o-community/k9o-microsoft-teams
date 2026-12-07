/**
 * k9o-microsoft-teams — Microsoft Graph API fetch helper.
 *
 * Wraps k9o.fetch (the manifest-allowlisted egress proxy) with a Bearer
 * Authorization header and Microsoft Graph base URL. All Graph calls go
 * through this helper; k9o.fetch enforces the manifest's egress allowlist
 * on the platform side.
 *
 * Error contract:
 *   - HTTP 429 → MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED; caller should
 *     honour the Retry-After response header.
 *   - HTTP 401/403 → propagated as-is; caller handles per context.
 *   - Other 4xx/5xx → propagated as GraphError with status + body.
 */

import { MicrosoftTeamsErrorCode } from "./errors.ts";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

export type GraphFetch = (
  path: string,
  init?: RequestInit,
) => Promise<Response>;

/**
 * makeGraphFetch — build a Graph-scoped fetch function from k9o.fetch.
 *
 * Injects: `Authorization: Bearer <accessToken>` + `Content-Type: application/json`.
 * Path is appended to `https://graph.microsoft.com/v1.0`.
 */
export function makeGraphFetch(
  k9oFetch: (url: string, opts?: RequestInit) => Promise<Response>,
  accessToken: string,
): GraphFetch {
  return async (path: string, init: RequestInit = {}): Promise<Response> => {
    const incomingHeaders = (init.headers ?? {}) as Record<string, string>;
    const headers: Record<string, string> = {
      Authorization: `Bearer ${accessToken}`,
      "Content-Type": "application/json",
      Accept: "application/json",
      ...incomingHeaders,
    };
    const response = await k9oFetch(`${GRAPH_BASE}${path}`, { ...init, headers });
    if (response.status === 429) {
      throw new Error(MicrosoftTeamsErrorCode.MICROSOFT_TEAMS_GRAPH_API_RATE_LIMITED);
    }
    return response;
  };
}

/**
 * graphPost — convenience wrapper for POST calls to Graph.
 * Returns parsed JSON body on success (2xx); throws on 4xx/5xx.
 */
export async function graphPost<T = Record<string, unknown>>(
  graphFetch: GraphFetch,
  path: string,
  body: unknown,
): Promise<T> {
  const response = await graphFetch(path, {
    method: "POST",
    body: JSON.stringify(body),
  });
  if (!response.ok) {
    const raw = await response.json().catch(() => ({})) as Record<string, unknown>;
    const msg = String(
      (raw["error"] as Record<string, unknown>)?.["message"] ??
      raw["message"] ??
      `Graph error ${response.status}`,
    );
    throw new Error(`Graph POST ${path} failed (${response.status}): ${msg}`);
  }
  return response.json() as Promise<T>;
}

/**
 * graphPatch — convenience wrapper for PATCH calls to Graph.
 */
export async function graphPatch<T = Record<string, unknown>>(
  graphFetch: GraphFetch,
  path: string,
  body: unknown,
): Promise<T> {
  const response = await graphFetch(path, {
    method: "PATCH",
    body: JSON.stringify(body),
  });
  if (!response.ok) {
    const raw = await response.json().catch(() => ({})) as Record<string, unknown>;
    const msg = String(
      (raw["error"] as Record<string, unknown>)?.["message"] ??
      `Graph error ${response.status}`,
    );
    throw new Error(`Graph PATCH ${path} failed (${response.status}): ${msg}`);
  }
  return response.json() as Promise<T>;
}

/**
 * graphDelete — convenience wrapper for DELETE calls to Graph.
 */
export async function graphDelete(
  graphFetch: GraphFetch,
  path: string,
): Promise<void> {
  const response = await graphFetch(path, { method: "DELETE" });
  if (!response.ok && response.status !== 404) {
    throw new Error(`Graph DELETE ${path} failed (${response.status})`);
  }
}
