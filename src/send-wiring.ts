/**
 * The platform wiring around `handleSend`: who may trigger a send.
 *
 * A send runs only for a frame whose DISPATCH CONTEXT says `messaging.send`. Core mints that context; a caller who invokes
 * the function directly (or through a tool token) cannot set it, so a forged `payload.kind` alone sends nothing.
 */

import { handleSend, type AuthenticatedSender, type SendResult } from "./chat-send.ts";

/** The dispatch context's own `kind`, set by core when it dispatches a provider send. */
export function isPlatformSend(context: unknown): boolean {
  return context !== null && typeof context === "object" && (context as Record<string, unknown>)["kind"] === "messaging.send";
}

export type ServeDeps = {
  /** Built per dispatch from the frame's context (the plugin token is minted per call); sends on the `teams-user` role. */
  senderFor: (context: unknown) => AuthenticatedSender;
};

/** The function handler: a send only for a platform dispatch; anything else sends nothing. */
export async function serveSend(req: { payload: unknown; context?: unknown }, deps: ServeDeps): Promise<SendResult> {
  if (!isPlatformSend(req.context)) {
    return { result: "failed", code: "K9O_MESSAGING_PROVIDER_UNAVAILABLE", reason: "not_a_platform_dispatch" };
  }
  return handleSend(req.payload, { sender: deps.senderFor(req.context) });
}
