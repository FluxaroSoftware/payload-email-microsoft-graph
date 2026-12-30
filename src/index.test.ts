import assert from "node:assert/strict";
import { createServer, type RequestListener } from "node:http";
import type { AddressInfo } from "node:net";
import { test } from "node:test";

import { microsoftGraphAdapter } from "./index.ts";

const options = {
  tenantId: "tenant-id",
  clientId: "client-id",
  clientSecret: "client-secret",
  defaultFromAddress: "noreply@example.com",
  defaultFromName: "Example",
};

type Reply = { status: number; retryAfter?: string } | "timeout";

/** Answers token requests itself and each sendMail with the next reply, the last one repeating. */
function mockGraph(
  t: import("node:test").TestContext,
  replies: Reply[] = [{ status: 202 }],
  expiresIn = 3599,
  tokenStatus = 200,
) {
  const sends: { url: string; body: any }[] = [];
  const tokens: string[] = [];
  t.mock.method(globalThis, "fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = String(input);
    if (url.startsWith("https://login.microsoftonline.com/")) {
      tokens.push(url);
      if (tokenStatus !== 200) return new Response("AADSTS7000215: Invalid client secret", { status: tokenStatus });
      await Promise.resolve();
      return Response.json({ access_token: `token-${tokens.length}`, expires_in: expiresIn });
    }
    sends.push({ url, body: JSON.parse(String(init?.body)) });
    const reply = replies[Math.min(sends.length, replies.length) - 1] ?? { status: 202 };
    if (reply === "timeout") throw new DOMException("The operation was aborted due to timeout", "TimeoutError");
    return new Response(reply.status === 202 ? null : "refused", {
      status: reply.status,
      headers: reply.retryAfter === undefined ? {} : { "Retry-After": reply.retryAfter },
    });
  });
  return { sends, tokens };
}

test("the adapter sends from the sender's own mailbox and keeps a copy by default", async (t) => {
  const { sends } = mockGraph(t);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });
  assert.equal(adapter.defaultFromAddress, "noreply@example.com");
  assert.equal(adapter.defaultFromName, "Example");

  await adapter.sendEmail({
    from: '"Example" <noreply@example.com>',
    to: "editor@example.com",
    subject: "Reset your password",
    html: "<p>Link</p>",
  });

  assert.equal(sends.length, 1);
  assert.equal(sends[0]?.url, "https://graph.microsoft.com/v1.0/users/noreply%40example.com/sendMail");
  const body = sends[0]?.body;
  assert.deepEqual(body.message.from, { emailAddress: { address: "noreply@example.com", name: "Example" } });
  assert.deepEqual(body.message.toRecipients, [{ emailAddress: { address: "editor@example.com" } }]);
  assert.equal(body.message.replyTo, undefined);
  assert.equal(body.saveToSentItems, true);
});

test("saveToSentItems: false keeps no copy", async (t) => {
  const { sends } = mockGraph(t);
  const adapter = microsoftGraphAdapter({ ...options, saveToSentItems: false })({ payload: {} as never });

  await adapter.sendEmail({ to: "editor@example.com", text: "Hi" });

  assert.equal(sends[0]?.body.saveToSentItems, false);
});

test("cc, bcc and attachments reach Graph in its own shape", async (t) => {
  const { sends } = mockGraph(t);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await adapter.sendEmail({
    to: "a@example.com",
    cc: "b@example.com",
    bcc: "c@example.com",
    html: '<img src="cid:logo">',
    attachments: [{ filename: "logo.png", content: Buffer.from("png"), cid: "logo", contentType: "image/png" }],
  });

  const message = sends[0]?.body.message;
  assert.deepEqual(message.ccRecipients, [{ emailAddress: { address: "b@example.com" } }]);
  assert.deepEqual(message.bccRecipients, [{ emailAddress: { address: "c@example.com" } }]);
  assert.deepEqual(message.attachments, [
    {
      "@odata.type": "#microsoft.graph.fileAttachment",
      name: "logo.png",
      contentBytes: "cG5n",
      contentType: "image/png",
      isInline: true,
      contentId: "logo",
    },
  ]);
});

test("one token serves every message until shortly before it expires", async (t) => {
  const { tokens } = mockGraph(t);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await adapter.sendEmail({ to: "a@example.com", text: "Hi" });
  await adapter.sendEmail({ to: "a@example.com", text: "Hi" });

  assert.equal(tokens.length, 1);
});

test("a token about to expire is fetched again", async (t) => {
  const { tokens } = mockGraph(t, [{ status: 202 }], 60);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await adapter.sendEmail({ to: "a@example.com", text: "Hi" });
  await adapter.sendEmail({ to: "a@example.com", text: "Hi" });

  assert.equal(tokens.length, 2);
});

test("429 and 503 are tried again after the wait Microsoft asks for", async (t) => {
  const { sends } = mockGraph(t, [{ status: 429, retryAfter: "0" }, { status: 503, retryAfter: "0" }, { status: 202 }]);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await adapter.sendEmail({ to: "a@example.com", text: "Hi" });

  assert.equal(sends.length, 3);
});

test("throttling gives up after three attempts", async (t) => {
  const { sends } = mockGraph(t, [{ status: 429, retryAfter: "0" }]);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await assert.rejects(adapter.sendEmail({ to: "a@example.com", text: "Hi" }), /status 429/);
  assert.equal(sends.length, 3);
});

test("a timeout is not tried again, because the message may have gone", async (t) => {
  const { sends } = mockGraph(t, ["timeout", { status: 202 }]);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await assert.rejects(adapter.sendEmail({ to: "a@example.com", text: "Hi" }), { name: "TimeoutError" });
  assert.equal(sends.length, 1);
});

/** Payload shows an APIError's message to the client unless its status is 500. */
function isPrivateError(pattern: RegExp) {
  return (error: Error & { status?: number }) => {
    assert.match(error.message, pattern);
    assert.equal(error.status, 500);
    return true;
  };
}

test("a refusal from Microsoft throws a 500 that keeps Microsoft's status and message out of the response", async (t) => {
  mockGraph(t, [{ status: 403 }]);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await assert.rejects(
    adapter.sendEmail({ to: "editor@example.com", text: "Hi" }),
    isPrivateError(/status 403: refused/),
  );
});

test("a failed token request throws a 500 with Microsoft's answer", async (t) => {
  const { sends } = mockGraph(t, [{ status: 202 }], 3599, 401);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await assert.rejects(adapter.sendEmail({ to: "a@example.com", text: "Hi" }), isPrivateError(/status 401: AADSTS7000215/));
  assert.equal(sends.length, 0);
});

test("a missing credential is named before anything is sent", async (t) => {
  const { sends, tokens } = mockGraph(t);
  const adapter = microsoftGraphAdapter({ ...options, clientSecret: "" })({ payload: {} as never });

  await assert.rejects(adapter.sendEmail({ to: "a@example.com", text: "Hi" }), isPrivateError(/clientSecret/));
  assert.equal(tokens.length + sends.length, 0);
});

test("a wait longer than the timeout is not waited for", async (t) => {
  const { sends } = mockGraph(t, [{ status: 429, retryAfter: "600" }]);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await assert.rejects(adapter.sendEmail({ to: "a@example.com", text: "Hi" }), /status 429/);
  assert.equal(sends.length, 1);
});

test("Retry-After as an HTTP date in the past is tried again at once", async (t) => {
  const { sends } = mockGraph(t, [{ status: 503, retryAfter: "Wed, 21 Oct 2015 07:28:00 GMT" }, { status: 202 }]);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await adapter.sendEmail({ to: "a@example.com", text: "Hi" });
  assert.equal(sends.length, 2);
});

test("a 503 without Retry-After is tried again after the default wait", async (t) => {
  const { sends } = mockGraph(t, [{ status: 503 }, { status: 202 }]);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await adapter.sendEmail({ to: "a@example.com", text: "Hi" });
  assert.equal(sends.length, 2);
});

test("a 401 drops the token, so the next message fetches a new one", async (t) => {
  const { tokens } = mockGraph(t, [{ status: 401 }, { status: 202 }]);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await assert.rejects(adapter.sendEmail({ to: "a@example.com", text: "Hi" }), /status 401/);
  await adapter.sendEmail({ to: "a@example.com", text: "Hi" });
  assert.equal(tokens.length, 2);
});

test("messages sent at the same time share one token request", async (t) => {
  const { tokens } = mockGraph(t);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await Promise.all([
    adapter.sendEmail({ to: "a@example.com", text: "Hi" }),
    adapter.sendEmail({ to: "b@example.com", text: "Hi" }),
  ]);
  assert.equal(tokens.length, 1);
});

async function listen(t: import("node:test").TestContext, handler: RequestListener): Promise<string> {
  const server = createServer(handler);
  await new Promise<void>((resolve) => server.listen(0, "127.0.0.1", resolve));
  t.after(() => {
    server.close();
    server.closeAllConnections();
  });
  return `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
}

/** Sends through a local stand-in for Microsoft that redirects one of its hosts to another origin. */
async function requestsAtOtherOrigin(t: import("node:test").TestContext, redirected: "login" | "graph") {
  let requests = 0;
  let redirects = 0;
  const other = await listen(t, (_request, response) => {
    requests++;
    response.end("{}");
  });
  const microsoft = await listen(t, (request, response) => {
    request.resume();
    if (request.url === `/${redirected}`) {
      redirects++;
      response.writeHead(307, { Location: other }).end();
    } else response.end(JSON.stringify({ access_token: "token", expires_in: 3599 }));
  });
  const realFetch = globalThis.fetch;
  t.mock.method(globalThis, "fetch", (input: string, init?: RequestInit) =>
    realFetch(`${microsoft}/${new URL(input).hostname.split(".")[0]}`, init),
  );
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await assert.rejects(adapter.sendEmail({ to: "a@example.com", text: "Hi" }));
  assert.equal(redirects, 1);
  return requests;
}

test("the client secret does not follow a redirect to another origin", async (t) => {
  assert.equal(await requestsAtOtherOrigin(t, "login"), 0);
});

test("the message does not follow a redirect to another origin", async (t) => {
  assert.equal(await requestsAtOtherOrigin(t, "graph"), 0);
});
