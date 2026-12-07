import { describe, expect, test } from "bun:test";
import { handleSend, messagesPath, type AuthenticatedSender, type ChatRequest, type SenderResponse } from "../src/chat-send.ts";

const CHAT = "19:abc123def456@thread.v2";
const TEAM = "11111111-2222-3333-4444-555555555555";
const CHANNEL = "19:xyz789@thread.tacv2";
const frame = { kind: "messaging.send", channel: "chat", sendId: "s1", recipientIndex: 0, to: CHAT, text: "hello" };
function sender(...answers: (SenderResponse | Error)[]) {
  const calls: { role: string; request: ChatRequest }[] = [];
  const s: AuthenticatedSender = {
    async send(role, request) {
      calls.push({ role, request });
      const a = answers.shift()!;
      if (a instanceof Error) throw a;
      return a;
    },
  };
  return { s, calls };
}
const res = (status: number, body: unknown, headers: Record<string, string> = {}): SenderResponse => ({ status, headers, body: JSON.stringify(body) });
const ok = res(201, { id: "1700000000000" });
const run = (s: AuthenticatedSender, f: unknown = frame) => handleSend(f, { sender: s, sleep: async () => {} });

describe("teams chat send", () => {
  test("a chat id posts to /chats, a team/channel ref to /teams; no auth header; plain text body", async () => {
    const { s, calls } = sender(ok, ok);
    expect(await run(s)).toEqual({ result: "accepted", providerMessageId: "1700000000000" });
    expect(calls[0]!.role).toBe("teams-user");
    expect(calls[0]!.request.url).toBe(`https://graph.microsoft.com/v1.0/chats/${encodeURIComponent(CHAT)}/messages`);
    expect(JSON.parse(calls[0]!.request.body)).toEqual({ body: { contentType: "text", content: "hello" } });
    expect(Object.keys(calls[0]!.request.headers).some((h) => h.toLowerCase() === "authorization")).toBe(false);
    await run(s, { ...frame, to: `${TEAM}/${CHANNEL}` });
    expect(calls[1]!.request.url).toBe(`https://graph.microsoft.com/v1.0/teams/${TEAM}/channels/${encodeURIComponent(CHANNEL)}/messages`);
  });
  test("anything else is not a recipient", () => {
    expect(messagesPath("someone@example.com")).toBeUndefined();
    expect(messagesPath("19:abc@thread.v2/../x")).toBeUndefined();
    expect(messagesPath(`${TEAM}/abc`)).toBeUndefined();
  });
  test("Graph errors map to named codes", async () => {
    expect(await run(sender(res(404, { error: { code: "NotFound" } })).s)).toMatchObject({ code: "recipient_invalid" });
    expect(await run(sender(res(403, { error: { code: "Forbidden" } })).s)).toMatchObject({ code: "setup_fault" });
    expect(await run(sender(res(401, { error: { code: "InvalidAuthenticationToken" } })).s)).toMatchObject({ code: "setup_fault" });
    expect(await run(sender(res(400, { error: { code: "BadRequest" } })).s)).toMatchObject({ code: "message_invalid" });
    expect(await run(sender(res(409, { error: { code: "Weird" } })).s)).toMatchObject({ code: "graph_Weird" });
  });
  test("a rate limit retries up to 3 attempts; a server error is never repeated", async () => {
    const a = sender(res(429, {}, { "retry-after": "1" }), res(429, { error: { code: "TooManyRequests" } }), ok);
    expect((await run(a.s)).result).toBe("accepted");
    expect(a.calls.length).toBe(3);
    const c = sender(res(429, {}), res(429, {}), res(429, {}));
    expect(await run(c.s)).toMatchObject({ code: "K9O_MESSAGING_PROVIDER_UNAVAILABLE", reason: "rate_limited" });
    expect(c.calls.length).toBe(3);
    for (const status of [500, 502, 503, 504]) {
      const b = sender(res(status, {}), ok);
      expect(await run(b.s)).toMatchObject({ code: "K9O_MESSAGING_PROVIDER_UNAVAILABLE", reason: `upstream_${status}` });
      expect(b.calls.length).toBe(1);
    }
    for (const code of ["ServiceNotAvailable", "GatewayTimeout", "InternalServerError", "UnknownError", "Timeout"]) {
      const d = sender(res(400, { error: { code } }), ok);
      expect(await run(d.s)).toMatchObject({ code: "K9O_MESSAGING_PROVIDER_UNAVAILABLE" });
      expect(d.calls.length).toBe(1);
    }
  });
  test("a transport error retries only when nothing was sent", async () => {
    const unsent = Object.assign(new Error("x"), { code: "K9O_UPSTREAM_UNAVAILABLE", context: { sent: false } });
    expect((await run(sender(unsent, ok).s)).result).toBe("accepted");
    const maybe = Object.assign(new Error("x"), { code: "K9O_UPSTREAM_UNAVAILABLE", context: { sent: "unknown" } });
    const b = sender(maybe);
    expect(await run(b.s)).toMatchObject({ code: "K9O_MESSAGING_PROVIDER_UNAVAILABLE" });
    expect(b.calls.length).toBe(1);
  });
  test("bad frames make no call", async () => {
    const { s, calls } = sender();
    expect(await run(s, { ...frame, to: "general" })).toMatchObject({ code: "recipient_invalid" });
    expect(await run(s, { ...frame, approval: { requestId: "r", options: [] } })).toMatchObject({ code: "approval_unsupported" });
    expect(await run(s, { ...frame, template: { name: "n", values: {} } })).toMatchObject({ code: "message_invalid" });
    expect(await run(s, { ...frame, text: "" })).toMatchObject({ code: "message_invalid" });
    expect(calls.length).toBe(0);
  });
  test("nothing echoes the recipient or text", async () => {
    const r = await run(sender(res(404, { error: { code: "NotFound", message: `${CHAT} hello` } })).s);
    expect(JSON.stringify(r)).not.toContain("abc123");
    expect(JSON.stringify(r)).not.toContain("hello");
  });
});
