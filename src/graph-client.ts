import { APIError } from "payload";

export type GraphCredentials = {
  tenantId: string;
  clientId: string;
  clientSecret: string;
};

export type GraphAddress = { address: string; name?: string };

export type GraphMessage = {
  from: GraphAddress;
  to: GraphAddress[];
  replyTo: GraphAddress[];
  subject: string;
  body: { contentType: "HTML" | "Text"; content: string };
};

export type GraphSendOptions = {
  saveToSentItems: boolean;
  timeoutMs: number;
};

function recipient({ address, name }: GraphAddress) {
  return { emailAddress: name === undefined ? { address } : { address, name } };
}

async function requestToken(credentials: GraphCredentials, timeoutMs: number): Promise<string> {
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
      signal: AbortSignal.timeout(timeoutMs),
    },
  );
  if (!response.ok) {
    throw new APIError(
      `Microsoft token request failed with status ${response.status}: ${await response.text()}`,
      response.status,
    );
  }
  const { access_token } = (await response.json()) as { access_token: string };
  return access_token;
}

/**
 * Sends one message with the client credentials flow, from the mailbox of its
 * `from` address. Microsoft answers 202 with no body when it accepts it.
 */
export async function sendGraphMail(
  credentials: GraphCredentials,
  message: GraphMessage,
  options: GraphSendOptions,
): Promise<void> {
  const token = await requestToken(credentials, options.timeoutMs);
  const response = await fetch(
    `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(message.from.address)}/sendMail`,
    {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({
        message: {
          subject: message.subject,
          body: message.body,
          from: recipient(message.from),
          toRecipients: message.to.map(recipient),
          ...(message.replyTo.length === 0 ? {} : { replyTo: message.replyTo.map(recipient) }),
        },
        saveToSentItems: options.saveToSentItems,
      }),
      signal: AbortSignal.timeout(options.timeoutMs),
    },
  );
  if (response.status !== 202) {
    throw new APIError(
      `Microsoft Graph sendMail failed with status ${response.status}: ${await response.text()}`,
      response.status,
    );
  }
}
