# payload-email-microsoft-graph

A [Payload](https://payloadcms.com) email adapter that sends mail through the [Microsoft Graph `sendMail` API](https://learn.microsoft.com/graph/api/user-sendmail), from a Microsoft 365 mailbox, without SMTP.

- Works with Payload 3 and Payload 4 (beta).
- No runtime dependencies: it uses Node's own `fetch`.
- Built for least privilege: the app can be limited to the one mailbox it sends from.

## Install

```sh
npm install payload-email-microsoft-graph
```

Requires Node 22 or later.

## Usage

```ts
import { buildConfig } from 'payload'
import { microsoftGraphAdapter } from 'payload-email-microsoft-graph'

export default buildConfig({
  email: microsoftGraphAdapter({
    tenantId: process.env.MS_TENANT_ID,
    clientId: process.env.MS_CLIENT_ID,
    clientSecret: process.env.MS_CLIENT_SECRET,
    defaultFromAddress: 'noreply@example.com',
    defaultFromName: 'Example',
  }),
})
```

## Options

| Option | Type | Default | Meaning |
|---|---|---|---|
| `tenantId` | `string` | required | The Microsoft Entra tenant (directory) ID. |
| `clientId` | `string` | required | The app registration's application (client) ID. |
| `clientSecret` | `string` | required | A client secret of that app registration. |
| `defaultFromAddress` | `string` | required | The mailbox Payload sends from when a message names no sender. Payload's own mail, such as the password reset link, always uses it. |
| `defaultFromName` | `string` | required | The sender name shown with `defaultFromAddress`. |
| `saveToSentItems` | `boolean` | `true` | Whether the sending mailbox keeps a copy in Sent Items. |
| `timeoutMs` | `number` | `10000` | How long each request to Microsoft may take before it fails. |

## How a message is sent

- **Sender.** A message goes out from the mailbox in its `from` address, or from `defaultFromAddress` when it has none. The app must be allowed to send as that mailbox; if it is not, Microsoft refuses the message and the adapter throws its error.
- **Recipients.** `to`, `cc`, `bcc` and `replyTo` take what Nodemailer takes: an address, `Name <address>`, a comma-separated list of those, an `{ name, address }` object, or an array of any of these.
- **Body.** The HTML body is sent when there is one, otherwise the text body. A message with neither is refused.
- **Attachments.** An attachment needs a `filename` and either `content` (a string or a Buffer; a string with `encoding: 'base64'` is taken as already encoded) or a `path` to a local file. An attachment with a `cid` is sent inline, for use in the HTML as `<img src="cid:...">`. Any other kind of attachment, such as a stream or a URL, is refused.
- **Other Nodemailer options** (headers, priority, calendar events and the like) are not sent.
- **Failures.** A request that Microsoft answers with 429 or 503 is tried again after the wait Microsoft asks for, up to three attempts in all. A request that times out is not tried again, because the message may already have been sent. Every other failure throws a Payload `APIError` with Microsoft's status and message.
- **Access token.** The token is fetched once and reused until shortly before it expires.

## Limits

- The whole request, attachments included, must stay under Microsoft Graph's size limit for `sendMail`, about 4 MB. Larger attachments need an upload session, which this adapter does not do.
- Only client-secret authentication is supported.

## License

[MIT](LICENSE)
