# Releasing FetchXML Studio

The npm package `@mohsinonxrm/pptb-fetchxml-studio` is published by CI
(`.github/workflows/release.yml`) when a `v*` tag is pushed. Nobody runs `npm publish`
locally. The same process is used by Command Bar Studio and Dataverse Request Studio.

## Branches

| Branch | Holds | Tags | npm |
|---|---|---|---|
| `main` | The current **stable** release, plus hotfixes | `vX.Y.Z` | `latest` |
| `release/X.Y` | The next minor release while it **stabilizes**; exists from the feature freeze until `X.Y.0` ships | `vX.Y.0-beta.N`, `vX.Y.0-rc.N` | `beta` |
| `dev` | Development of the release after that; **never frozen** | none | — |
| `support/X.Y` | Critical fixes for the previous minor release; created only when needed (see *Supported versions*) | `vX.Y.Z` | `support-X.Y` |

- Work happens on branches cut from `dev`, merged into `dev` by PR (squash is fine).
- Merges **between** long-lived branches (`main`, `release/*`, `support/*`, `dev`) always
  use a **merge commit**, so history is shared and fixes are never lost.
- CI (`ci.yml`) runs on every PR and on pushes to `dev`, `main`, `release/**` and
  `support/**`. A ruleset on those branches requires PRs and the `check` status.

## Every PR

- Add your user-facing changes under `## [Unreleased]` in `CHANGELOG.md`, and update the
  README's feature docs if behaviour changes.
- Don't change the version: it's set when a release is cut. That keeps PRs independent,
  so they can merge in any order.
- Put `Closes #N` in the PR description. PRs into `dev` close the issue on merge. For PRs
  into `main`, `release/*` or `support/*`, the issue closes when the squash commit (which
  includes the description) reaches `dev` through the forward merge.

## Where a fix goes

**Fix on the oldest supported branch that has the bug, then merge forward:**
`support/X.Y` → `main` → `release/X.Y` → `dev`. Never copy a fix backwards from `dev`.

| The bug exists in | Fix PR into | Release | Then merge forward |
|---|---|---|---|
| The current stable release (and later) | `hotfix/X.Y.Z` → `main` | tag `vX.Y.Z` on `main` → `latest` | `main` → `release/*` (if open) → `dev` |
| Only the release being stabilized | `release/X.Y` | tag `vX.Y.0-beta.N` → `beta` | `release/X.Y` → `dev` |
| Only `dev` | `dev` | with the next release | — |
| The previous minor only (support window) | `support/X.Y` | tag `vX.Y.Z` → `support-X.Y` | to `main` if it applies there too |

When a forward merge conflicts badly because the code has moved on, re-apply the fix on
the newer branch in a small companion PR instead.

**Resolving forward-merge conflicts** in `CHANGELOG.md`, `package.json` (with its `readmeUrl`),
`package-lock.json`, the version badge (`assets/badges/version.svg`) and the README's badge lines:
keep the **higher** of the two versions (semver), with its lock fields, then run `npm run badges`
for its badges, badge lines and `readmeUrl`, and the target branch's `[Unreleased]` section on top; add the incoming dated sections in
version order, highest first. So the newest dated section is always the branch's version, which
`check-release.mjs` checks. For example, a `1.5.1` hotfix merged into `dev` at `1.5.0` makes
`dev` `1.5.1`; merged into `dev` at `1.6.0-beta.2`, `dev` stays `1.6.0-beta.2` with `[1.5.1]`
below its section.

## Every release: what changes

Each release-prep PR (beta, rc, stable, hotfix or support) changes exactly these, and nothing else
needs a manual edit:

| What | How | Checked by |
|---|---|---|
| **Version** (semver: `X.Y.Z`, `X.Y.Z-beta.N` or `X.Y.Z-rc.N`) in `package.json` and `package-lock.json` | `npm version X.Y.Z[-beta.N] --no-git-tag-version` updates both | `check-release.mjs` (CI and `release.yml`); the tag must match too |
| **CHANGELOG** | Rename `## [Unreleased]` to `## [X.Y.Z] - YYYY-MM-DD` and add an empty `## [Unreleased]` above it | `check-release.mjs`: the newest section is the version, dated, with entries |
| **README badges and `readmeUrl`** | `npm run badges` regenerates `assets/badges/*.svg` from `package.json`: the version (yellow for pre-releases), the PPTB `minAPI`, `@pptb/types`, React, TypeScript, Fluent UI and the license. It points the README's badge lines at the version's tag, and sets `configurations.readmeUrl` (see *README images*) | `check-release.mjs`: the files are current, the README shows them at the version's tag, `readmeUrl` is the version's, and nothing uses `img.shields.io` |
| **Icon** | Nothing to do: the build bundles the gold Insider icon for `-beta.N` / `-rc.N` and the release icon for `X.Y.Z` | `check-release.mjs --dist` compares `dist/icons/icon.svg` with the right source |
| **npm package** | Published by `release.yml` on the tag, with provenance, to `beta`, `latest` or `support-X.Y` | `release.yml` |
| **GitHub Release** | Created by `release.yml` on the tag: pre-release for betas, latest for stable on `main`. Its notes are the channel, the PPTB requirement and the CHANGELOG section, then GitHub's PR list | `release.yml` |

CI runs `check-release.mjs` on every PR and on pushes to `dev`, `main`, `release/**` and
`support/**`, so a release-prep PR that misses one of them fails before it merges; on other PRs
it confirms the branch is still consistent.

Branches cut before the check existed (for example a `support/1.4` cut from a `v1.4.*` tag) run
the workflow of their own commit: they get neither the check nor the notes from the CHANGELOG.
Check those by hand against this table, and paste the CHANGELOG section into the GitHub Release
after it's created.

## Before every tag: the release build in PPTB

Every PR is checked in PPTB on its own branch build. A tag publishes a different build: the
branch with every merged change and the version bump, built by `release.yml` from a clean
install, with the Insider icon for betas. Run that exact build in PPTB before pushing any tag
(beta, rc, stable or hotfix):

1. **Rehearse on the commit you'll tag:** the release-prep merge on `release/X.Y` for a beta,
   or `main` for a stable release or hotfix: `gh workflow run release.yml --ref <branch>`. Its
   `build` job uploads the tarball the tag would publish, as the `package` artifact.
2. **Download and unpack it** in an empty folder: `gh run download <run-id> -n package`, then
   `tar -xzf *.tgz`.
3. **Load `package/` in PPTB** as a local tool (Debug → Load Local Tool), in the PPTB version
   the tool targets (`minAPI`), on a non-production connection. Use temporary records only and
   delete them afterwards. Check:
   - it loads with no console errors, follows the light and dark theme, and shows the right
     icon (the Insider icon for betas);
   - a query runs, more rows load on scroll, and Retrieve all stops when asked;
   - each destructive dialog (Delete, Bulk delete, Run workflow, Activate / Deactivate, Close)
     names the environment and scope; cancel it, or run it on a temporary record;
   - Load view, and Save view with a temporary personal view;
   - the changes in this release's CHANGELOG section.
4. **Record the result** on the release's tracking issue: the PPTB version and what was
   checked. Then tag **the same commit**. If something fails, fix it by PR first; a new commit
   needs a new rehearsal and a new check.

The smoke test of the published beta (*Stabilizing*, step 2) stays: it checks the package as
users install it from npm, before it goes to `latest`.

## Release lifecycle

### 1. Feature freeze: cut the release branch

Once the release's scope is in `dev`:

```bash
git switch dev && git pull && git switch -c release/1.5 && git push -u origin release/1.5
```

`dev` carries on with the next release straight away.

### 2. Betas (from `release/X.Y`)

1. On a branch from `release/1.5`: `npm version 1.5.0-beta.13 --no-git-tag-version`,
   rename `## [Unreleased]` to `## [1.5.0-beta.13] - YYYY-MM-DD` (add a new empty
   `## [Unreleased]` above it), run `npm run badges` (see *Every release: what
   changes*), and PR it into `release/1.5`.
2. Check the release build in PPTB (*Before every tag*), then tag the PR's merge commit on `release/1.5`: `git switch release/1.5 && git pull && git tag v1.5.0-beta.13 && git push origin v1.5.0-beta.13`.
3. Run *After every release* (below), then merge `release/1.5` into `dev` (merge commit) so `dev` has the fixes.

`-beta.N` and `-rc.N` publish to the npm `beta` tag as a GitHub pre-release; `latest`
doesn't change. The build bundles the gold Insider icon for pre-releases.

### 3. Stabilizing (beta → stable)

Before promoting a beta to `latest`:

1. **Milestone clear:** every issue in the milestone is closed or moved.
2. **Smoke test** the latest beta, installed from npm, in the PPTB version the tool
   targets (`minAPI`). Run the manual checks the tracking issue lists.
3. **Soak:** 7 days with no new P0/P1 bug against the latest beta. Each fix ships as a
   new `beta.N`, and the clock restarts.
4. **Health:** CI green on `release/X.Y`; `npm audit --omit=dev --audit-level=high`
   reports 0.

### 4. Stable release (to `main`)

1. Release-prep PR into `release/1.5`: `npm version 1.5.0 --no-git-tag-version`, a
   `[1.5.0]` CHANGELOG section that summarises the betas above their history (see
   `[1.4.2]`), and `npm run badges`.
2. PR `release/1.5` → `main`, merged with a merge commit.
3. Check the release build in PPTB (*Before every tag*), then tag the merge commit on `main`: `git switch main && git pull && git tag v1.5.0 && git push origin v1.5.0`.
4. Run *After every release*, then merge `main` into `dev` (merge commit). **Keep `release/1.5`**,
   frozen (no new commits): every 1.5 beta's `readmeUrl` reads its README from it (#379).

## Hotfixes (to the current stable release)

1. Branch `hotfix/1.4.3` from `main`; fix, set the version (`1.4.3`), date its CHANGELOG
   section, run `npm run badges`; PR into `main` (merge commit).
2. Check the release build in PPTB (*Before every tag*), then tag `v1.4.3` on `main` → npm `latest`, and run *After every release*.
3. Merge `main` forward into `release/*` (if one is open) and `dev`, keeping the higher version
   (*Resolving forward-merge conflicts*) and each target's `[Unreleased]` entries.

## Supported versions

- **The current stable release** (`main`) gets fixes as hotfixes.
- **The previous minor release** gets **critical and security fixes for 30 days** after
  the next minor ships, **only when the next minor requires a newer PPTB** (the same rule as
  Command Bar Studio and Dataverse Request Studio, adopted at 1.7.0). Otherwise users can always
  update, and the previous minor is deprecated when the next one ships. FetchXML Studio 1.5
  required PPTB 1.2.7, so 1.4.x stayed available for users who couldn't update PPTB yet. When
  such a fix is needed, create
  `support/1.4` from the last `v1.4.*` tag
  (`git switch -c support/1.4 v1.4.2 && git push -u origin support/1.4`), PR the fix into
  it with the version, its CHANGELOG section and `npm run badges -- --support` (automatic when
  run on `support/1.4`; the release check on PRs into `support/1.4` requires it), and tag
  `v1.4.4` there. When the support window ends, keep `support/1.4`, frozen: its releases'
  `readmeUrl` reads from it (#379). It publishes to the npm `support-1.4` tag, never `latest`,
  and isn't marked as the latest GitHub Release.
- **1.5.x** keeps the window it got at 1.6.0, until 2026-12-22 (1.6.0 needed the same PPTB, so
  under the rule above 1.5.x would end at 1.6.0; the window already promised stands).
- **1.6.x gets a support window at 1.7.0** (2026-12-13, by the rule above): 1.7.0 needs PPTB
  1.2.8, where 1.6 needs 1.2.7, so 1.6.x gets critical and security fixes until 2027-01-12, on
  `support/1.6` if one is needed.
- Older versions aren't supported. `SECURITY.md` lists the supported versions.

## Milestones and tracking

- Each release has a milestone (`v1.5.0`, `v1.4.3`). It's the release that **ships** the
  change, and its closed issues are the list of what the release contains. Close issues
  as they're done; that doesn't lose track of them.
- What each beta contains is its `[X.Y.Z-beta.N]` CHANGELOG section and its GitHub
  pre-release notes.
- A **"Release X.Y.Z" tracking issue** in the minor release's milestone holds the
  stabilizing checklist. The milestone closes when the stable release ships.

## What `release.yml` does

Checks the tag matches `package.json` and chooses the channel from the version and the
tagged commit:

| Tag | Tagged commit must be on | npm tag | GitHub Release |
|---|---|---|---|
| `vX.Y.Z-beta.N`, `vX.Y.Z-rc.N` | any branch (normally `release/X.Y`) | `beta` | pre-release |
| `vX.Y.Z` | `support/X.Y` | `support-X.Y` | not marked latest |
| `vX.Y.Z` | `main`, with `X.Y` = main's own version line | `latest` | latest |

`support/X.Y` is checked first: it merges forward into `main`, so an older line's commit can
be on `main` too, and it must never move `latest` back.

Any other tag fails before publishing. The GitHub Release notes are built from the CHANGELOG
section (`check-release.mjs --notes`); edit the release afterwards only to add context, such as
how a fix was verified or a known issue.

It runs in separate jobs, so the code that installs and runs dependencies never holds
publishing rights (#188):

| Job | Runs on | Permissions | What it does |
|---|---|---|---|
| `build` | always | read the repository | Checks the tag and chooses the channel; checks the release metadata (`check-release.mjs`); `npm ci --ignore-scripts` (no cache); the runtime audit (no high or critical findings), lint, tests, validation, build (with the type check), the bundled icon, the DOMPurify check; writes the release notes (previewed in the run summary); packs the tarball and checks its contents. |
| `publish` | tag push only | npm OIDC token (`id-token: write`) | Installs no project dependencies: downloads the tarball and publishes it with provenance. |
| `rehearse` | manual run only | none | `npm publish --dry-run` of the tarball, without provenance or an npm token. |
| `github-release` | tag push only | write the repository | Creates the GitHub Release with the notes `build` wrote. |

Node (24.22.0), npm (11.21.1) and the actions (by full commit SHA, the tag in a comment) are
pinned to versions at least 14 days old. Dependabot proposes newer actions on `dev`; other
branches get them when `dev` reaches them through a release. Move the Node and npm pins by
hand. Only one release run per ref runs at a time. If a run fails after publishing, use
*Re-run failed jobs*: a full re-run stops at `publish`, since npm never accepts a version twice.

**Rehearse a release** after the version bump and before the tag, on a branch whose workflow
changed: `gh workflow run release.yml --ref <branch>` (or Actions → *Release* → *Run workflow*
once `dev` has the manual trigger). It runs every check and `npm publish --dry-run`, and
creates no GitHub Release. npm's dry run refuses a version that's already published, so on an
unbumped branch the rehearsal stops with a notice after the checks. It doesn't exercise the
npm token exchange or provenance signing. A manual run never publishes, even on a tag.

## After every release

1. **npm:** `npm view @mohsinonxrm/pptb-fetchxml-studio dist-tags` shows the new version on its
   tag. The registry can take a few minutes to show it after the run.
2. **Icon:** unpack the published tarball (`npm pack @mohsinonxrm/pptb-fetchxml-studio@X.Y.Z`, then
   `tar -xzf *.tgz`, in an empty folder) and compare `package/dist/icons/icon.svg` with `icons/icon-insider.svg` (betas) or
   `icons/icon.svg`.
3. **GitHub Release:** add any context the CHANGELOG doesn't carry.
4. **Tracking issue:** comment on the release's tracking issue (the soak restarts with each beta).
5. **Forward merge** into the newer branches (*Where a fix goes*).
6. **Deprecate** the version it replaces (the previous beta, or the previous patch), with the
   same message as before. The owner runs it, since npm asks for 2FA:
   `npm deprecate @mohsinonxrm/pptb-fetchxml-studio@<old> "No longer supported. Install the latest release (npm tag latest) or the current beta (npm tag beta)."`
7. **Milestone:** close it when its stable release ships.

## README images

PPTB shows the README in its main window, whose CSP only allows images from GitHub and
`*.githubusercontent.com`, and escapes raw HTML. So README images are files in the repo, linked
by absolute `https://raw.githubusercontent.com/<owner>/<repo>/...` URLs, never
`img.shields.io` or HTML tags. The badges are generated into `assets/badges/` by
`npm run badges` (`.github/scripts/badges.mjs`), in shields.io's flat style, as Command Bar Studio
does.

**Each version shows its own badges and README (#379).** npm keeps the README of every published
version, and ToolBox's details page reads `configurations.readmeUrl`, so neither may follow `main`
(a beta's page used to show the stable release's version and minimum ToolBox):

- **Badge images** are read from the version's tag, `refs/tags/v<version>/assets/badges/...`. The
  tag is immutable. Between release prep and tagging the images don't load on GitHub, which only
  affects the release-prep PR's preview; the tag exists before npm and ToolBox show the package.
- **`readmeUrl`** can't be the tag: `pptb-validate` fetches it in CI and in the release build,
  before the tag exists. It reads the branch the version is released from, which holds its README:
  a prerelease its release branch (`refs/heads/release/X.Y/README.md`), a support release its
  support branch (`refs/heads/support/X.Y/README.md`, `npm run badges -- --support`), and any other
  stable release `main`. Release and support branches are **kept, frozen**, after their line moves
  on, so those URLs keep working. A stable release on `main` shows `main`'s README, which is the
  newer stable's once one ships.

`npm run badges` writes both for the version in `package.json`, and `check-release.mjs` fails when
either is out of date: on a PR into (or a push to) `main` or `support/X.Y`, `readmeUrl` must be that
branch's; elsewhere either is accepted. Screenshots are still read from `main`.

## One-time setup

- **npm trusted publisher**: npmjs.com → package → *Settings* → *Trusted publishing* →
  *GitHub Actions*: user `mohsinonxrm`, repository `pptb-mxrm-fetchxml-studio`, workflow
  `release.yml`, no environment, *Allow npm publish*. No npm token is needed.
- `repository.url` in `package.json` must point at this GitHub repository, or provenance
  and trusted publishing fail.
- A ruleset on `dev`, `main`, `release/**` and `support/**` requiring PRs and the `check`
  status.
- Repository *Settings* → *Pull Requests* → squash merging → default commit message
  **"Pull request title and description"**, so `Closes #N` travels with the commit.
