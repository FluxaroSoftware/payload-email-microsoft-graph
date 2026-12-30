import { setTimeout as wait } from "node:timers/promises";

import { APIError } from "payload";

export type GraphCredentials = {
  tenantId: string;
  clientId: string;
  clientSecret: string;
};

export type GraphAddress = { address: string; name?: string };

export type GraphAttachment = {
  name: string;
  contentBytes: string;
  contentType?: string;
  isInline?: true;
  contentId?: string;
};

export type GraphMessage = {
  from: GraphAddress;
  to: GraphAddress[];
  cc: GraphAddress[];
  bcc: GraphAddress[];
  replyTo: GraphAddress[];
  subject: string;
  body: { contentType: "HTML" | "Text"; content: string };
  attachments: GraphAttachment[];
};

export type GraphSendOptions = {
  saveToSentItems: boolean;
  timeoutMs: number;
};

/** A token this close to expiry is not used for a new request. */
const TOKEN_MARGIN_MS = 5 * 60_000;

/** sendMail attempts in all when Microsoft answers 429 or 503. */
const MAX_ATTEMPTS = 3;

/** The wait before another attempt when Microsoft names none. */
const DEFAULT_RETRY_AFTER_MS = 1_000;

function recipients(addresses: GraphAddress[]) {
  return addresses.map(({ address, name }) => ({
    emailAddress: name === undefined ? { address } : { address, name },
  }));
}

function graphBody(message: GraphMessage, saveToSentItems: boolean) {
  const [from] = recipients([message.from]);
  return {
    message: {
      subject: message.subject,
      body: message.body,
      from,
      toRecipients: recipients(message.to),
      ...(message.cc.length === 0 ? {} : { ccRecipients: recipients(message.cc) }),
      ...(message.bcc.length === 0 ? {} : { bccRecipients: recipients(message.bcc) }),
      ...(message.replyTo.length === 0 ? {} : { replyTo: recipients(message.replyTo) }),
      ...(message.attachments.length === 0
        ? {}
        : {
            attachments: message.attachments.map((attachment) => ({
              "@odata.type": "#microsoft.graph.fileAttachment",
              ...attachment,
            })),
          }),
    },
    saveToSentItems,
  };
}

/** `Retry-After` as seconds or as an HTTP date, in milliseconds from now. */
function retryAfterMs(header: string | null): number {
  if (header === null) return DEFAULT_RETRY_AFTER_MS;
  const seconds = Number(header);
  if (Number.isFinite(seconds)) return Math.max(0, seconds * 1000);
  const date = Date.parse(header);
  return Number.isNaN(date) ? DEFAULT_RETRY_AFTER_MS : Math.max(0, date - Date.now());
}

/**
 * Status 500 keeps the message out of Payload's HTTP response: Payload shows an
 * APIError's message to the client for any other status, and Microsoft's answer
 * names the app, the tenant and the mailbox. Payload still logs the message.
 */
async function failure(request: string, response: Response): Promise<APIError> {
  return new APIError(`${request} failed with status ${response.status}: ${await response.text()}`, 500);
}

/**
 * Sends messages with the client credentials flow, each from the mailbox of
 * its `from` address. The access token is kept and reused until shortly before it expires.
 */
export function createGraphClient(credentials: GraphCredentials, options: GraphSendOptions) {
  let token: { value: string; expiresAt: number } | null = null;
  let tokenRequest: Promise<string> | null = null;

  /** Messages sent while a token is being fetched wait for that same request. */
  function accessToken(): Promise<string> {
    if (token !== null && Date.now() < token.expiresAt - TOKEN_MARGIN_MS) return Promise.resolve(token.value);
    tokenRequest ??= requestToken().finally(() => {
      tokenRequest = null;
    });
    return tokenRequest;
  }

  async function requestToken(): Promise<string> {
    const response = await fetch(
      `https://login.microsoftonline.com/${encodeURIComponent(credentials.tenantId)}/oauth2/v2.0/token`,
      {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: new URLSearchParams({
          grant_type: "client_credentials",
          client_id: credentials.clientId,
          client_secret: credentials.clientSecret,
          scope: "https://graph.microsoft.com/.default",
        }),
        /* A followed 307 or 308 sends the body, here the client secret, to any host it names. */
        redirect: "error",
        signal: AbortSignal.timeout(options.timeoutMs),
      },
    );
    if (!response.ok) throw await failure("Microsoft token request", response);
    const { access_token, expires_in } = (await response.json()) as { access_token: string; expires_in: number };
    token = { value: access_token, expiresAt: Date.now() + expires_in * 1000 };
    return access_token;
  }

  /**
   * Microsoft answers 202 with no body when it accepts a message. A wait longer
   * than `timeoutMs` is not waited for: the message fails instead of holding
   * the request that sends it.
   */
  async function send(message: GraphMessage): Promise<void> {
    const missing = (["tenantId", "clientId", "clientSecret"] as const).filter((key) => !credentials[key]);
    if (missing.length > 0) {
      throw new APIError(`The Microsoft Graph email adapter has no ${missing.join(", ")}`, 500);
    }

    const body = JSON.stringify(graphBody(message, options.saveToSentItems));
    const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(message.from.address)}/sendMail`;

    for (let attempt = 1; ; attempt++) {
      const response = await fetch(url, {
        method: "POST",
        headers: { Authorization: `Bearer ${await accessToken()}`, "Content-Type": "application/json" },
        body,
        redirect: "error",
        signal: AbortSignal.timeout(options.timeoutMs),
      });
      if (response.status === 202) return;
      /* A rotated secret or a changed scope: the next message fetches a new token. */
      if (response.status === 401) token = null;

      const throttled = response.status === 429 || response.status === 503;
      const waitMs = retryAfterMs(response.headers.get("Retry-After"));
      if (!throttled || attempt === MAX_ATTEMPTS || waitMs > options.timeoutMs) {
        throw await failure("Microsoft Graph sendMail", response);
      }
      await response.body?.cancel();
      await wait(waitMs);
    }
  }

  return { send };
}
