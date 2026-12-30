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

## Set up Microsoft 365

The app gets no permission in Microsoft Entra. Exchange Online grants it the right to send as one mailbox only, with [RBAC for Applications](https://learn.microsoft.com/exchange/permissions-exo/application-rbac). A `Mail.Send` permission granted in Entra would let the app send as every mailbox in the tenant, and the Exchange scope cannot narrow it: the two grants add up.

1. **A mailbox to send from.** A shared mailbox works and needs no licence: Exchange admin center → **Recipients** → **Mailboxes** → **Add a shared mailbox**, for example `noreply@example.com`.
2. **An app registration.** Microsoft Entra admin center → **App registrations** → **New registration**, accounts in this directory only, no redirect URI.
   - From **Overview**, note the *Application (client) ID* and the *Directory (tenant) ID*.
   - Under **Certificates & secrets**, add a client secret and copy its **Value**; it is shown once.
   - Under **API permissions**, add nothing.
3. **Let the app send as that mailbox only**, in PowerShell with the [ExchangeOnlineManagement](https://www.powershellgallery.com/packages/ExchangeOnlineManagement) module, signed in as a direct member of the *Organization Management* role group. In a tenant that has never customised its roles, run `Enable-OrganizationCustomization` once first.

   ```powershell
   Connect-ExchangeOnline
   ```

   Take both IDs from Entra → **Enterprise applications** → your app → **Overview**; the Object ID under App registrations is a different one:

   ```powershell
   New-ServicePrincipal -AppId <client-id> -ObjectId <enterprise-application-object-id> -DisplayName "Payload mail"
   ```

   ```powershell
   New-ManagementScope -Name "payload-mail" -RecipientRestrictionFilter "PrimarySmtpAddress -eq 'noreply@example.com'"
   ```

   ```powershell
   New-ManagementRoleAssignment -App <client-id> -Role "Application Mail.Send" -CustomResourceScope "payload-mail"
   ```

4. **Check it.** `InScope` must be `True` for the sending mailbox and `False` for any other:

   ```powershell
   Test-ServicePrincipalAuthorization -Identity <client-id> -Resource noreply@example.com
   ```

   This test skips Exchange's cache; sending itself works 30 minutes to 2 hours after the assignment.

### The name recipients see

Recipients see the display name of the sending mailbox, whatever name the message carries. Give each sender its own mailbox, with the display name you want shown, such as `Example Shop` for `noreply@shop.example.com`. When one app sends for several sites or brands, give each its own mailbox and widen the scope's filter to cover them:

```powershell
Set-ManagementScope -Identity "payload-mail" -RecipientRestrictionFilter "PrimarySmtpAddress -eq 'noreply@shop.example.com' -or PrimarySmtpAddress -eq 'noreply@blog.example.com'"
```

Each Payload app then sets its own mailbox as `defaultFromAddress`.

## Usage

```ts
import { buildConfig } from 'payload'
import { microsoftGraphAdapter } from 'payload-email-microsoft-graph'

export default buildConfig({
  email: microsoftGraphAdapter({
    tenantId: process.env.MS_TENANT_ID || '',
    clientId: process.env.MS_CLIENT_ID || '',
    clientSecret: process.env.MS_CLIENT_SECRET || '',
    defaultFromAddress: 'noreply@example.com',
    defaultFromName: 'Example',
  }),
})
```

A missing credential does not stop Payload from starting, so a build without the secrets still works; each message then fails with an error that names what is missing.

## Options

| Option | Type | Default | Meaning |
|---|---|---|---|
| `tenantId` | `string` | required | The Microsoft Entra tenant (directory) ID. |
| `clientId` | `string` | required | The app registration's application (client) ID. |
| `clientSecret` | `string` | required | A client secret of that app registration. |
| `defaultFromAddress` | `string` | required | The mailbox Payload sends from when a message names no sender. Payload's own mail, such as the password reset link, always uses it. |
| `defaultFromName` | `string` | required | The sender name Payload puts in its own messages. Recipients see the mailbox's display name instead; see [The name recipients see](#the-name-recipients-see). |
| `saveToSentItems` | `boolean` | `true` | Whether the sending mailbox keeps a copy in Sent Items. |
| `timeoutMs` | `number` | `10000` | How long each request to Microsoft may take before it fails. |

## How a message is sent

- **Sender.** The `from` address picks the mailbox a message goes out from; without one, it is `defaultFromAddress`. The app must be allowed to send as that mailbox; if it is not, Microsoft refuses the message. Anyone who can set `from`, such as an editor filling in a form's sender, picks the mailbox, so keep the app's scope to the mailboxes it should use ([Set up Microsoft 365](#set-up-microsoft-365)). Recipients see the display name of that mailbox in Exchange, not the name in `from` or `defaultFromName`: in our tests Exchange replaced the name the adapter sent ([The name recipients see](#the-name-recipients-see)).
- **Recipients.** `to`, `cc`, `bcc` and `replyTo` take an address, `Name <address>` or `"Name" <address>`, a list of those separated by commas or semicolons, an `{ name, address }` object, or an array of any of these. Nodemailer's rarer forms, such as address groups, comments and escaped quotes inside a name, are not supported.
- **Body.** The first non-empty body is sent, HTML before text, each as a string or a Buffer. A message with neither is refused.
- **Attachments.** An attachment needs a `filename` and either `content` or a `path` to a local file. `content` is a Buffer or a string; a string is decoded with its `encoding` (any encoding Node knows, such as `base64` or `hex`; UTF-8 when there is none), and an unknown encoding is refused. An attachment with a `cid` is sent inline, for use in the HTML as `<img src="cid:...">`. Streams, URLs and `data:` URIs are refused. The adapter reads any `path` the Node process can read, so never pass a path that a visitor or editor can choose.
- **Other Nodemailer options** (headers, priority, calendar events and the like) are not sent.
- **Failures.** A request that Microsoft answers with 429 or 503 is tried again after the wait its `Retry-After` header asks for, or after one second when there is none, up to three attempts in all. A wait longer than `timeoutMs` is not waited for: the message fails at once, so it never holds the request that sends it for long. A request that times out is not tried again, because the message may already have been sent.
- **Errors.** A refusal from Microsoft, a failed token request or a missing credential throws a Payload `APIError` with status 500. Its message holds Microsoft's status and answer, which Payload logs but does not send to the client: they name the app, the tenant and the mailbox. A timeout throws Node's `TimeoutError` and a network failure Node's `TypeError`. A redirect is never followed and fails the same way, so the client secret and the message reach no other host. A message Payload cannot send (no recipient, no body, a bad attachment) throws an `APIError` with status 400.
- **Access token.** The token is fetched once, shared by messages sent at the same time, and reused until shortly before it expires. After a 401 the next message fetches a new one, so a rotated secret takes effect without a restart.

## Limits

- Attachments travel inside the `sendMail` request. Microsoft [sends files of 3 MB and more through an upload session](https://learn.microsoft.com/graph/outlook-large-attachments), which this adapter does not do, so keep each attachment under 3 MB.
- Only client-secret authentication is supported.

## License

[MIT](LICENSE)
