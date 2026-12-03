import assert from "node:assert/strict";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Readable } from "node:stream";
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

test("Payload's reset mail goes as HTML from the sender it names", async () => {
  const html = '<a href="https://example.com/admin/reset/token">Reset</a>';

  assert.deepEqual(
    await graphMessageOf(
      { from: '"Example" <noreply@example.com>', to: "editor@example.com", subject: "Reset your password", html },
      defaults,
    ),
    {
      from: { address: "noreply@example.com", name: "Example" },
      to: [{ address: "editor@example.com" }],
      cc: [],
      bcc: [],
      replyTo: [],
      subject: "Reset your password",
      body: { contentType: "HTML", content: html },
      attachments: [],
    },
  );
});

test("a message without a sender goes from the default address and name", async () => {
  assert.deepEqual((await graphMessageOf({ to: "a@example.com", text: "Hi" }, defaults)).from, {
    address: "noreply@example.com",
    name: "Example",
  });
});

test("a sender given as an object keeps its own address and name", async () => {
  const message = await graphMessageOf(
    { from: { address: "sales@example.com", name: "Sales" }, to: "a@example.com", text: "Hi" },
    defaults,
  );
  assert.deepEqual(message.from, { address: "sales@example.com", name: "Sales" });
});

test("a text body goes as text, and a reply-to goes along when there is one", async () => {
  const message = await graphMessageOf(
    { to: ["a@example.com", "b@example.com"], replyTo: "Jane <jane@example.com>", subject: "Hello", text: "Text" },
    defaults,
  );
  assert.deepEqual(message.to, [{ address: "a@example.com" }, { address: "b@example.com" }]);
  assert.deepEqual(message.replyTo, [{ address: "jane@example.com", name: "Jane" }]);
  assert.deepEqual(message.body, { contentType: "Text", content: "Text" });
});

test("a message without a recipient or a body is refused, not sent half", async () => {
  await assert.rejects(graphMessageOf({ subject: "Hello", html: "<p>Hello</p>" }, defaults), /no recipient/);
  await assert.rejects(graphMessageOf({ to: "a@example.com", subject: "Hello" }, defaults), /no HTML or text body/);
});

test("a comma-separated list is split outside quoted names", () => {
  assert.deepEqual(addressesOf('a@example.com, B <b@example.com>, "Doe, Jane" <jane@example.com>'), [
    { address: "a@example.com" },
    { address: "b@example.com", name: "B" },
    { address: "jane@example.com", name: "Doe, Jane" },
  ]);
});

test("cc and bcc go along", async () => {
  const message = await graphMessageOf(
    { to: "a@example.com", cc: "b@example.com, c@example.com", bcc: [{ address: "d@example.com", name: "D" }], text: "Hi" },
    defaults,
  );
  assert.deepEqual(message.cc, [{ address: "b@example.com" }, { address: "c@example.com" }]);
  assert.deepEqual(message.bcc, [{ address: "d@example.com", name: "D" }]);
});

test("attachments go as base64, from a string, a Buffer, base64 text or a local file, and a cid makes one inline", async (t) => {
  const dir = await mkdtemp(join(tmpdir(), "graph-mail-"));
  t.after(() => rm(dir, { recursive: true }));
  const file = join(dir, "terms.pdf");
  await writeFile(file, "%PDF");

  const message = await graphMessageOf(
    {
      to: "a@example.com",
      html: '<img src="cid:logo">',
      attachments: [
        { filename: "note.txt", content: "Hello" },
        { filename: "data.bin", content: Buffer.from([1, 2, 3]), contentType: "application/octet-stream" },
        { filename: "encoded.txt", content: "SGVsbG8=", encoding: "base64" },
        { filename: "terms.pdf", path: file, contentType: "application/pdf" },
        { filename: "logo.png", content: Buffer.from("png"), cid: "logo", contentType: "image/png" },
      ],
    },
    defaults,
  );

  assert.deepEqual(message.attachments, [
    { name: "note.txt", contentBytes: "SGVsbG8=" },
    { name: "data.bin", contentBytes: "AQID", contentType: "application/octet-stream" },
    { name: "encoded.txt", contentBytes: "SGVsbG8=" },
    { name: "terms.pdf", contentBytes: "JVBERg==", contentType: "application/pdf" },
    { name: "logo.png", contentBytes: "cG5n", contentType: "image/png", isInline: true, contentId: "logo" },
  ]);
});

test("an attachment without a filename, or as a stream or a URL, is refused", async () => {
  await assert.rejects(
    graphMessageOf({ to: "a@example.com", text: "Hi", attachments: [{ content: "Hello" }] }, defaults),
    /filename/,
  );
  await assert.rejects(
    graphMessageOf(
      { to: "a@example.com", text: "Hi", attachments: [{ filename: "a.txt", content: Readable.from(["Hello"]) }] },
      defaults,
    ),
    /string or a Buffer/,
  );
  await assert.rejects(
    graphMessageOf(
      { to: "a@example.com", text: "Hi", attachments: [{ filename: "a.txt", path: "https://example.com/a.txt" }] },
      defaults,
    ),
    /local file/,
  );
  await assert.rejects(
    graphMessageOf(
      { to: "a@example.com", text: "Hi", attachments: [{ filename: "a.txt", path: "data:text/plain;base64,SGVsbG8=" }] },
      defaults,
    ),
    /local file/,
  );
});

test("string content is decoded with its encoding, and wrapped base64 is cleaned up", async () => {
  const message = await graphMessageOf(
    {
      to: "a@example.com",
      text: "Hi",
      attachments: [
        { filename: "a.bin", content: "0102ff", encoding: "hex" },
        { filename: "b.txt", content: "SGVs\nbG8=", encoding: "base64" },
      ],
    },
    defaults,
  );
  assert.deepEqual(
    message.attachments.map((attachment) => attachment.contentBytes),
    ["AQL/", "SGVsbG8="],
  );
});

test("an attachment with an unknown encoding is refused, not sent garbled", async () => {
  await assert.rejects(
    graphMessageOf(
      { to: "a@example.com", text: "Hi", attachments: [{ filename: "a.txt", content: "x", encoding: "quoted-printable" }] },
      defaults,
    ),
    /encoding/,
  );
});

test("a semicolon separates addresses too", () => {
  assert.deepEqual(addressesOf("a@example.com; b@example.com"), [{ address: "a@example.com" }, { address: "b@example.com" }]);
});

test("the body is the first non-empty one, HTML before text, as a string or a Buffer", async () => {
  assert.deepEqual((await graphMessageOf({ to: "a@example.com", html: "", text: "Text" }, defaults)).body, {
    contentType: "Text",
    content: "Text",
  });
  assert.deepEqual((await graphMessageOf({ to: "a@example.com", html: Buffer.from("<p>Hi</p>") }, defaults)).body, {
    contentType: "HTML",
    content: "<p>Hi</p>",
  });
  await assert.rejects(graphMessageOf({ to: "a@example.com", html: "", text: "" }, defaults), /no HTML or text body/);
});
