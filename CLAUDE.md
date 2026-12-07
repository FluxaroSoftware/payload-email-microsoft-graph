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
- `main` is PR-only and takes squash merges only, with the PR title as the commit message and no body; the ruleset requires the `checks` job. A merge commit would carry the PR title a second time, and release-please would list every change twice.

## Releasing

Versions and release notes come from the commit messages, so every PR title follows conventional commits (it becomes the one commit on `main`): `fix:` makes a patch, `feat:` a minor version, and while the version is below 1.0 a breaking change (`feat!:`) makes a minor version too. Never bump `version` by hand.

On every push to `main`, [release-please](https://github.com/googleapis/release-please) in `release.yml` keeps one release PR open with the next version and its `CHANGELOG.md` entry. Merging that PR tags `v<version>`, creates the GitHub release and publishes to npm in the same run, through trusted publishing (npm trusts `release.yml`; there is no npm token). A `Release-As: 0.2.0-beta.1` footer in a commit forces a version; one with a pre-release part goes out under the npm tag `next`.

`release.yml` needs the repository secret `RELEASE_TOKEN`: a fine-grained token for this repository only, with contents and pull requests write. A release PR opened with `GITHUB_TOKEN` starts no CI, so the required `checks` would never report. Config: `release-please-config.json` and `.release-please-manifest.json`.

The publish job is the only one that may ask GitHub for the OIDC token npm trusts, so it runs no third-party code: a separate job installs with `--ignore-scripts`, tests and builds, and the publish job only downloads that `dist` and runs `npm publish --ignore-scripts`. Keep it that way, and keep `--ignore-scripts` on every `npm ci`.
