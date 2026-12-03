import { APIError, type SendEmailOptions } from "payload";

import type { GraphAddress, GraphMessage } from "./graph-client.ts";

/*
 * Payload types a message as Nodemailer's options. Nodemailer's types are not
 * a dependency of Payload, so every field may arrive untyped and is narrowed here.
 */

/** `"Name" <address>` or `Name <address>`, the way Nodemailer writes a named address. */
const NAMED_ADDRESS = /^\s*(?:"([^"]*)"|([^<]*?))\s*<([^<>]+)>\s*$/;

function entry(address: string, name: string | undefined): GraphAddress[] {
  const bare = address.trim();
  const shown = name?.trim();
  if (bare === "") return [];
  return [shown ? { address: bare, name: shown } : { address: bare }];
}

function addressOf(value: unknown): GraphAddress[] {
  if (typeof value === "string") {
    const named = NAMED_ADDRESS.exec(value);
    return named ? entry(named[3] ?? "", named[1] ?? named[2]) : entry(value, undefined);
  }
  if (typeof value === "object" && value !== null && "address" in value && typeof value.address === "string") {
    return entry(value.address, "name" in value && typeof value.name === "string" ? value.name : undefined);
  }
  return [];
}

/** An address field as Nodemailer takes it: an address, a named address, an `{ name, address }` object, or a list of those. */
export function addressesOf(value: unknown): GraphAddress[] {
  return Array.isArray(value) ? value.flatMap(addressOf) : addressOf(value);
}

export type MessageDefaults = {
  defaultFromAddress: string;
  defaultFromName: string;
};

function senderOf(value: unknown, defaults: MessageDefaults): GraphAddress {
  const [from] = addressesOf(value);
  return from ?? { address: defaults.defaultFromAddress, name: defaults.defaultFromName };
}

/** One of Payload's messages as Microsoft Graph sends it. */
export function graphMessageOf(message: SendEmailOptions, defaults: MessageDefaults): GraphMessage {
  const to = addressesOf(message["to"]);
  if (to.length === 0) throw new APIError("The email has no recipient", 400);

  const html: unknown = message["html"];
  const text: unknown = message["text"];
  const body =
    typeof html === "string"
      ? ({ contentType: "HTML", content: html } as const)
      : typeof text === "string"
        ? ({ contentType: "Text", content: text } as const)
        : null;
  if (body === null) throw new APIError("The email has no HTML or text body", 400);

  const subject: unknown = message["subject"];

  return {
    from: senderOf(message["from"], defaults),
    to,
    replyTo: addressesOf(message["replyTo"]),
    subject: typeof subject === "string" ? subject : "",
    body,
  };
}
