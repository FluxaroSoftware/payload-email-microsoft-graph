import assert from "node:assert/strict";
import { test } from "node:test";

import { microsoftGraphAdapter } from "./index.ts";

const options = {
  tenantId: "tenant-id",
  clientId: "client-id",
  clientSecret: "client-secret",
  defaultFromAddress: "noreply@example.com",
  defaultFromName: "Example",
};

function mockGraph(t: import("node:test").TestContext, sendStatus = 202) {
  const sends: { url: string; body: any }[] = [];
  t.mock.method(globalThis, "fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = String(input);
    if (url.startsWith("https://login.microsoftonline.com/")) {
      return Response.json({ access_token: "token", expires_in: 3599 });
    }
    sends.push({ url, body: JSON.parse(String(init?.body)) });
    return new Response(sendStatus === 202 ? null : "refused", { status: sendStatus });
  });
  return sends;
}

test("the adapter sends from the sender's own mailbox and keeps a copy by default", async (t) => {
  const sends = mockGraph(t);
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
  const sends = mockGraph(t);
  const adapter = microsoftGraphAdapter({ ...options, saveToSentItems: false })({ payload: {} as never });

  await adapter.sendEmail({ to: "editor@example.com", text: "Hi" });

  assert.equal(sends[0]?.body.saveToSentItems, false);
});

test("a refusal from Microsoft throws with its status and message", async (t) => {
  mockGraph(t, 403);
  const adapter = microsoftGraphAdapter(options)({ payload: {} as never });

  await assert.rejects(adapter.sendEmail({ to: "editor@example.com", text: "Hi" }), (error: Error & { status?: number }) => {
    assert.match(error.message, /status 403: refused/);
    assert.equal(error.status, 403);
    return true;
  });
});
