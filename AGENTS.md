# payload-email-microsoft-graph

A public, MIT-licensed npm package: a Payload email adapter that sends through the Microsoft Graph `sendMail` API. What it does and its options are in [README.md](README.md); keep that file true with every change.

## Layout

| Path | What it is |
|---|---|
| `src/index.ts` | The only public export, `microsoftGraphAdapter`, and its options type |
| `src/message.ts` | Turns Payload's Nodemailer-shaped message into a Graph message; reads local attachment files, no network |
| `src/graph-client.ts` | Token and `sendMail` requests to Microsoft |

## Conventions

- Public repository: no client names, real addresses, tenant IDs or links to private repositories in code, tests, issues or commits. Tests use `example.com`.
- No runtime dependencies; `payload` is a peer dependency covering Payload 3 and the Payload 4 beta. Anything exported from `src/index.ts` is a semver promise.
- Checks: `npm run typecheck`, `npm test`, `npm run build`. CI runs them on Payload 3.0.0, the newest Payload 3 and the Payload 4 beta.
- `main` is PR-only; the ruleset requires the `checks` job.
