import { readFile } from "node:fs/promises";

import { APIError, type SendEmailOptions } from "payload";

import type { GraphAddress, GraphAttachment, GraphMessage } from "./graph-client.ts";

/*
 * Payload types a message as Nodemailer's options. Nodemailer's types are not
 * a dependency of Payload, so every field may arrive untyped and is narrowed here.
 */

/** `"Name" <address>` or `Name <address>`, the way Nodemailer writes a named address. */
const NAMED_ADDRESS = /^\s*(?:"([^"]*)"|([^<]*?))\s*<([^<>]+)>\s*$/;

/** A comma or semicolon that is not inside a quoted name. */
const LIST_SEPARATOR = /[,;](?=(?:[^"]*"[^"]*")*[^"]*$)/;

/** A URL scheme such as `https:` or `data:`; two letters at least, so a Windows drive letter is a local path. */
const URL_SCHEME = /^[a-z][a-z\d+.-]+:/i;

function entry(address: string, name: string | undefined): GraphAddress[] {
  const bare = address.trim();
  const shown = name?.trim();
  if (bare === "") return [];
  return [shown ? { address: bare, name: shown } : { address: bare }];
}

function addressOf(value: unknown): GraphAddress[] {
  if (typeof value === "string") {
    return value.split(LIST_SEPARATOR).flatMap((part) => {
      const named = NAMED_ADDRESS.exec(part);
      return named ? entry(named[3] ?? "", named[1] ?? named[2]) : entry(part, undefined);
    });
  }
  if (typeof value === "object" && value !== null && "address" in value && typeof value.address === "string") {
    return entry(value.address, "name" in value && typeof value.name === "string" ? value.name : undefined);
  }
  return [];
}

/**
 * An address field as Nodemailer takes it: an address, a named address, a
 * comma-separated list of those, an `{ name, address }` object, or an array of any of these.
 */
export function addressesOf(value: unknown): GraphAddress[] {
  return Array.isArray(value) ? value.flatMap(addressOf) : addressOf(value);
}

function field(value: object, key: string): unknown {
  return key in value ? (value as Record<string, unknown>)[key] : undefined;
}

async function contentBytesOf(attachment: object, filename: string): Promise<string> {
  const content = field(attachment, "content");
  const path = field(attachment, "path");

  if (content !== undefined) {
    if (Buffer.isBuffer(content)) return content.toString("base64");
    if (typeof content === "string") {
      const encoding = field(attachment, "encoding") ?? "utf8";
      if (typeof encoding !== "string" || !Buffer.isEncoding(encoding)) {
        throw new APIError(`Attachment "${filename}" has an encoding Node cannot decode`, 400);
      }
      return Buffer.from(content, encoding).toString("base64");
    }
    throw new APIError(`Attachment "${filename}" must have content as a string or a Buffer`, 400);
  }
  if (typeof path === "string" && !URL_SCHEME.test(path)) {
    return (await readFile(path)).toString("base64");
  }
  throw new APIError(`Attachment "${filename}" must have content or the path of a local file`, 400);
}

async function attachmentOf(attachment: unknown): Promise<GraphAttachment> {
  if (typeof attachment !== "object" || attachment === null) {
    throw new APIError("An attachment must be an object", 400);
  }
  const filename = field(attachment, "filename");
  if (typeof filename !== "string" || filename === "") {
    throw new APIError("An attachment has no filename", 400);
  }
  const contentType = field(attachment, "contentType");
  const cid = field(attachment, "cid");

  return {
    name: filename,
    contentBytes: await contentBytesOf(attachment, filename),
    ...(typeof contentType === "string" ? { contentType } : {}),
    ...(typeof cid === "string" ? { isInline: true, contentId: cid } : {}),
  };
}

export type MessageDefaults = {
  defaultFromAddress: string;
  defaultFromName: string;
};

function senderOf(value: unknown, defaults: MessageDefaults): GraphAddress {
  const [from] = addressesOf(value);
  return from ?? { address: defaults.defaultFromAddress, name: defaults.defaultFromName };
}

/** A body given as a string or a Buffer; anything else counts as no body. */
function bodyText(value: unknown): string {
  if (typeof value === "string") return value;
  return Buffer.isBuffer(value) ? value.toString("utf8") : "";
}

/** One of Payload's messages as Microsoft Graph sends it. */
export async function graphMessageOf(message: SendEmailOptions, defaults: MessageDefaults): Promise<GraphMessage> {
  const to = addressesOf(message["to"]);
  if (to.length === 0) throw new APIError("The email has no recipient", 400);

  const html = bodyText(message["html"]);
  const text = bodyText(message["text"]);
  const body =
    html !== ""
      ? ({ contentType: "HTML", content: html } as const)
      : text !== ""
        ? ({ contentType: "Text", content: text } as const)
        : null;
  if (body === null) throw new APIError("The email has no HTML or text body", 400);

  const subject: unknown = message["subject"];
  const attachments: unknown = message["attachments"];

  return {
    from: senderOf(message["from"], defaults),
    to,
    cc: addressesOf(message["cc"]),
    bcc: addressesOf(message["bcc"]),
    replyTo: addressesOf(message["replyTo"]),
    subject: typeof subject === "string" ? subject : "",
    body,
    attachments: Array.isArray(attachments) ? await Promise.all(attachments.map(attachmentOf)) : [],
  };
}
