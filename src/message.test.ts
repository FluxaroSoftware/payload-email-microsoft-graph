import assert from "node:assert/strict";
import { test } from "node:test";

import { addressesOf, graphMessageOf } from "./message.ts";

const defaults = { defaultFromAddress: "noreply@example.com", defaultFromName: "Example" };

test("an address is a bare address, a named address, an object or a list of those", () => {
  assert.deepEqual(addressesOf("editor@example.com"), [{ address: "editor@example.com" }]);
  assert.deepEqual(addressesOf('"Doe, Jane" <jane@example.com>'), [{ address: "jane@example.com", name: "Doe, Jane" }]);
  assert.deepEqual(addressesOf("Jane <jane@example.com>"), [{ address: "jane@example.com", name: "Jane" }]);
  assert.deepEqual(addressesOf({ name: "", address: "jane@example.com" }), [{ address: "jane@example.com" }]);
  assert.deepEqual(addressesOf(["a@example.com", { name: "B", address: "b@example.com" }]), [
    { address: "a@example.com" },
    { address: "b@example.com", name: "B" },
  ]);
  assert.deepEqual(addressesOf(undefined), []);
  assert.deepEqual(addressesOf("  "), []);
});

test("Payload's reset mail goes as HTML from the sender it names", () => {
  const html = '<a href="https://example.com/admin/reset/token">Reset</a>';

  assert.deepEqual(
    graphMessageOf(
      { from: '"Example" <noreply@example.com>', to: "editor@example.com", subject: "Reset your password", html },
      defaults,
    ),
    {
      from: { address: "noreply@example.com", name: "Example" },
      to: [{ address: "editor@example.com" }],
      replyTo: [],
      subject: "Reset your password",
      body: { contentType: "HTML", content: html },
    },
  );
});

test("a message without a sender goes from the default address and name", () => {
  assert.deepEqual(graphMessageOf({ to: "a@example.com", text: "Hi" }, defaults).from, {
    address: "noreply@example.com",
    name: "Example",
  });
});

test("a sender given as an object keeps its own address and name", () => {
  assert.deepEqual(
    graphMessageOf({ from: { address: "sales@example.com", name: "Sales" }, to: "a@example.com", text: "Hi" }, defaults)
      .from,
    { address: "sales@example.com", name: "Sales" },
  );
});

test("a text body goes as text, and a reply-to goes along when there is one", () => {
  assert.deepEqual(
    graphMessageOf(
      { to: ["a@example.com", "b@example.com"], replyTo: "Jane <jane@example.com>", subject: "Hello", text: "Text" },
      defaults,
    ),
    {
      from: { address: "noreply@example.com", name: "Example" },
      to: [{ address: "a@example.com" }, { address: "b@example.com" }],
      replyTo: [{ address: "jane@example.com", name: "Jane" }],
      subject: "Hello",
      body: { contentType: "Text", content: "Text" },
    },
  );
});

test("a message without a recipient or a body is refused, not sent half", () => {
  assert.throws(() => graphMessageOf({ subject: "Hello", html: "<p>Hello</p>" }, defaults), /no recipient/);
  assert.throws(() => graphMessageOf({ to: "a@example.com", subject: "Hello" }, defaults), /no HTML or text body/);
});
