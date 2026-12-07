/**
 * chat: post one plain-text message to one Microsoft Teams chat or channel through Microsoft Graph.
 *
 * Deterministic broker, no inference. The recipient id and the text are sent as given and are never written to a table, a log,
 * an error or a reason. Core holds the delegated token and adds it to the request; this file sets no authorization header.
 *
 * LOCAL TYPES: the SDK carries no `messaging.send` frame yet. Shapes follow core dev (services/gateway/src/messaging/providers.ts).
 */

export const TEAMS_ROLE = "teams-user";

/** A chat id (`19:...@thread.v2`, `19:...@unq.gbl.spaces`) or a channel, written `<team id>/<channel id>`. */
const CHAT_ID = /^19:[A-Za-z0-9._=-]{1,200}@(?:thread\.[A-Za-z0-9]{1,16}|unq\.gbl\.spaces)$/;
const CHANNEL_REF = /^([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\/(19:[A-Za-z0-9._=-]{1,200}@thread\.[A-Za-z0-9]{1,16})$/;

/** The Graph path for a recipient, or undefined when it names neither a chat nor a channel. */
export function messagesPath(to: string): string | undefined {
  if (CHAT_ID.test(to)) return `/v1.0/chats/${encodeURIComponent(to)}/messages`;
  const m = CHANNEL_REF.exec(to);
  return m === null ? undefined : `/v1.0/teams/${m[1]}/channels/${encodeURIComponent(m[2]!)}/messages`;
}
export const MAX_ATTEMPTS = 3;
export const MAX_RETRY_WAIT_MS = 10_000;

export type ChatFrame = {
  readonly kind: "messaging.send";
  readonly channel: "chat";
  readonly sendId: string;
  readonly recipientIndex: number;
  readonly to: string;
  readonly text?: string;
  readonly approval?: unknown;
  readonly template?: unknown;
};

export type FailureCode =
  | "K9O_MESSAGING_PROVIDER_UNAVAILABLE"
  | "recipient_invalid"
  | "message_invalid"
  | "approval_unsupported"
  | "setup_fault"
  | `graph_${string}`;

export type SendResult =
  | { readonly result: "accepted"; readonly providerMessageId: string }
  | { readonly result: "failed"; readonly code: FailureCode; readonly reason: string };

export type ChatRequest = { method: "POST"; url: string; headers: Record<string, string>; body: string };
export type SenderResponse = { status: number; headers: Record<string, string>; body: string };

export interface AuthenticatedSender {
  send(role: string, request: ChatRequest): Promise<SenderResponse>;
}
export interface CredentialsClient {
  send(role: string, request: ChatRequest): Promise<{ status: number; headers: Record<string, string>; body: Uint8Array }>;
}

export function credentialsSender(credentials: CredentialsClient): AuthenticatedSender {
  return {
    async send(role, request) {
      const res = await credentials.send(role, request);
      return { status: res.status, headers: res.headers, body: new TextDecoder().decode(res.body) };
    },
  };
}

export const refusingSender: AuthenticatedSender = {
  async send(): Promise<SenderResponse> {
    throw new Error("no authenticated sender is wired; no request was made");
  },
};

/** Whether a thrown transport failure says core wrote no request bytes. */
export function sentState(e: unknown): false | "unknown" {
  if (e instanceof Error && (e as { code?: unknown }).code === "K9O_UPSTREAM_UNAVAILABLE") {
    const ctx = (e as { context?: Record<string, unknown> }).context;
    if (ctx !== undefined && ctx["sent"] === false) return false;
  }
  return "unknown";
}

const SEND_ID = /^[A-Za-z0-9._:~/-]{1,128}$/;
/** Graph accepts up to 28 KB of message body; the character bound keeps well inside it. */
const MAX_TEXT = 10_000;

export function parseChatFrame(raw: unknown): ChatFrame | undefined {
  if (raw === null || typeof raw !== "object") return undefined;
  const f = raw as Record<string, unknown>;
  if (f["kind"] !== "messaging.send" || f["channel"] !== "chat") return undefined;
  if (typeof f["sendId"] !== "string" || !SEND_ID.test(f["sendId"])) return undefined;
  if (typeof f["recipientIndex"] !== "number" || !Number.isInteger(f["recipientIndex"])) return undefined;
  if (typeof f["to"] !== "string") return undefined;
  return raw as ChatFrame;
}

/** Graph error codes by meaning. */
const RECIPIENT_INVALID = new Set(["NotFound", "ResourceNotFound", "Forbidden_NotMember", "ChatNotFound", "ChannelNotFound"]);
const MESSAGE_INVALID = new Set(["BadRequest", "InvalidRequest", "RequestBodyRead", "MessageTooLarge"]);
const SETUP_FAULT = new Set(["Unauthorized", "InvalidAuthenticationToken", "Forbidden", "AccessDenied", "AuthorizationRequestDenied", "InvalidScope", "TokenExpired"]);
// Retry only a rate limit. A 5xx or a server-side error name answers unavailable at once: the send may have been taken, so it is
// never repeated.
const RATE_LIMITED = new Set(["TooManyRequests", "ActivityLimitReached"]);
const SERVER_FAULT = new Set(["ServiceNotAvailable", "GatewayTimeout", "InternalServerError", "UnknownError", "Timeout"]);

const failed = (code: FailureCode, reason: string): SendResult => ({ result: "failed", code, reason });
const unavailable = (reason: string) => failed("K9O_MESSAGING_PROVIDER_UNAVAILABLE", reason);

type GraphAnswer = { id?: unknown; error?: { code?: unknown } };

function answerOf(res: SenderResponse): GraphAnswer | undefined {
  try {
    const v = JSON.parse(res.body) as unknown;
    return v !== null && typeof v === "object" ? (v as GraphAnswer) : undefined;
  } catch {
    return undefined;
  }
}

function retryAfterMs(res: SenderResponse): number {
  const v = Number(res.headers["retry-after"]);
  return Number.isFinite(v) && v > 0 ? Math.min(v * 1000, MAX_RETRY_WAIT_MS) : 1000;
}

export type ChatDeps = { sender: AuthenticatedSender; sleep?: (ms: number) => Promise<void> };

export async function handleSend(raw: unknown, deps: ChatDeps): Promise<SendResult> {
  const frame = parseChatFrame(raw);
  if (frame === undefined) return unavailable("frame_malformed");
  if (frame.approval !== undefined) return failed("approval_unsupported", "this provider sends text only");
  if (frame.template !== undefined) return failed("message_invalid", "this provider takes no template");
  const path = messagesPath(frame.to);
  if (path === undefined) return failed("recipient_invalid", "not_a_chat_or_channel");
  if (typeof frame.text !== "string" || frame.text.length === 0 || [...frame.text].length > MAX_TEXT) return failed("message_invalid", "text_missing_or_too_long");

  const sleep = deps.sleep ?? ((ms: number) => new Promise<void>((r) => setTimeout(r, ms)));
  const request: ChatRequest = {
    method: "POST",
    url: `https://graph.microsoft.com${path}`,
    headers: { "content-type": "application/json", accept: "application/json" },
    body: JSON.stringify({ body: { contentType: "text", content: frame.text } }),
  };

  for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
    let res: SenderResponse;
    try {
      res = await deps.sender.send(TEAMS_ROLE, request);
    } catch (e) {
      if (sentState(e) === false && attempt < MAX_ATTEMPTS) {
        await sleep(1000);
        continue;
      }
      return unavailable("transport_error");
    }
    const ans = answerOf(res);
    if ((res.status === 201 || res.status === 200) && typeof ans?.id === "string" && /^[\x21-\x7e]{1,256}$/.test(ans.id)) {
      return { result: "accepted", providerMessageId: ans.id };
    }
    if (res.status === 201 || res.status === 200) return unavailable("answer_unreadable");
    const error = typeof ans?.error?.code === "string" ? ans.error.code : "";
    if (res.status >= 500 || SERVER_FAULT.has(error)) return unavailable(res.status >= 500 ? `upstream_${res.status}` : "upstream_error");
    if (res.status === 429 || RATE_LIMITED.has(error)) {
      if (attempt < MAX_ATTEMPTS) {
        await sleep(retryAfterMs(res));
        continue;
      }
      return unavailable("rate_limited");
    }
    if (res.status === 404 || RECIPIENT_INVALID.has(error)) return failed("recipient_invalid", error === "" ? "http_404" : error);
    if (res.status === 401 || res.status === 403 || SETUP_FAULT.has(error)) return failed("setup_fault", error === "" ? `http_${res.status}` : error);
    if (res.status === 400 || MESSAGE_INVALID.has(error)) return failed("message_invalid", error === "" ? "http_400" : error);
    const code = `graph_${error}`;
    return /^graph_[A-Za-z0-9_]{1,40}$/.test(code) ? failed(code as FailureCode, error) : unavailable(`http_${res.status}`);
  }
  return unavailable("attempts_exhausted");
}
