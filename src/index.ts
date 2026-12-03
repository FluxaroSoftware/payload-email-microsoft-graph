import type { PayloadEmailAdapter } from "payload";

import { createGraphClient } from "./graph-client.ts";
import { graphMessageOf } from "./message.ts";

export type MicrosoftGraphAdapterOptions = {
  /** The Microsoft Entra tenant (directory) ID. */
  tenantId: string;
  /** The app registration's application (client) ID. */
  clientId: string;
  /** A client secret of that app registration. */
  clientSecret: string;
  /** The mailbox Payload sends from when a message names no sender. */
  defaultFromAddress: string;
  /** The sender name Payload puts in its own messages. Recipients see the mailbox's display name in Exchange instead. */
  defaultFromName: string;
  /**
   * Whether the sending mailbox keeps a copy in Sent Items.
   * @default true
   */
  saveToSentItems?: boolean;
  /**
   * How long each request to Microsoft may take before it fails, in milliseconds.
   * @default 10000
   */
  timeoutMs?: number;
};

/** Email adapter that sends Payload's mail through the Microsoft Graph `sendMail` API. */
export function microsoftGraphAdapter(options: MicrosoftGraphAdapterOptions): PayloadEmailAdapter<void> {
  const { tenantId, clientId, clientSecret, defaultFromAddress, defaultFromName } = options;
  const client = createGraphClient(
    { tenantId, clientId, clientSecret },
    { saveToSentItems: options.saveToSentItems ?? true, timeoutMs: options.timeoutMs ?? 10_000 },
  );

  return () => ({
    name: "microsoft-graph",
    defaultFromAddress,
    defaultFromName,
    sendEmail: async (message) => client.send(await graphMessageOf(message, { defaultFromAddress, defaultFromName })),
  });
}
