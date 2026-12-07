import { describe, expect, test } from "bun:test";
import { isPlatformSend, serveSend } from "../src/send-wiring.ts";
import type { AuthenticatedSender, ChatRequest } from "../src/chat-send.ts";

const to = "19:abc123def456@thread.v2";
const frame = { kind: "messaging.send", channel: "chat", sendId: "s1", recipientIndex: 0, to, text: "hi" };

function recorder() {
  const calls: { role: string; request: ChatRequest }[] = [];
  const s: AuthenticatedSender = {
    async send(role, request) {
      calls.push({ role, request });
      return { status: 201, headers: {}, body: JSON.stringify({ id: "1700000000000" }) };
    },
  };
  return { s, calls };
}

describe("send wiring", () => {
  test("a platform dispatch sends on the teams-user role", async () => {
    const { s, calls } = recorder();
    const r = await serveSend({ payload: frame, context: { kind: "messaging.send", pluginToken: "t" } }, { senderFor: () => s });
    expect(r.result).toBe("accepted");
    expect(calls.length).toBe(1);
    expect(calls[0]!.role).toBe("teams-user");
  });
  test("a forged frame on any other context sends nothing", async () => {
    for (const context of [undefined, null, {}, { kind: "function" }, { kind: "mcp_tool" }, { kind: "bff" }, "messaging.send"]) {
      const { s, calls } = recorder();
      const r = await serveSend({ payload: frame, context }, { senderFor: () => s });
      expect(r).toMatchObject({ result: "failed", code: "K9O_MESSAGING_PROVIDER_UNAVAILABLE", reason: "not_a_platform_dispatch" });
      expect(calls.length).toBe(0);
    }
    expect(isPlatformSend({ kind: "messaging.send" })).toBe(true);
  });
});
