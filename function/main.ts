/**
 * Packaged sandbox function for k9o-microsoft-teams (R18 signed function image).
 *
 * It serves the Console iframe's BFF route `GET /sync/status` and the chat send frame. The manifest declares no
 * `webhookIngress` and no hooks, so nothing else is registered.
 *
 * The registry client below is built from an inert boot context and does no I/O; the plugin token is minted per
 * dispatch and arrives on the frame, so each BFF call builds its own client from `ctx.client`.
 */
import { createExtensionClient, dispatchContextFromFrame, startInvokeServer } from "@k9o/extension-runtime";
import { registerBff } from "../src/bff.ts";
import { credentialsSender } from "../src/chat-send.ts";
import { serveSend } from "../src/send-wiring.ts";

const EXTENSION_SLUG = "microsoft-teams";

const registry = createExtensionClient({
  context: { pluginToken: "boot-inert", baseUrl: "http://127.0.0.1:0", projectId: "boot", projectSlug: "boot" },
});

// The chat send frame reaches the function by name, and runs only for a dispatch context core minted as `messaging.send`.
// The credentials client is built per dispatch from that context and sends on the provider's credential role.
registry.functions.handle("host", async (req) =>
  serveSend(req, {
    senderFor: (context) => {
      const d = dispatchContextFromFrame(context);
      const k9o = createExtensionClient({ context: { ...d.client, extensionSlug: d.client.extensionSlug ?? EXTENSION_SLUG } });
      return credentialsSender(k9o.credentials);
    },
  }),
);

registerBff(registry.bff, EXTENSION_SLUG);

startInvokeServer(registry.functions, {
  bff: registry.bff,
  hooks: registry.hooks,
  webhookIngress: registry.webhookIngress,
});
