# Automatic updates

## Repository audit and architecture

This project is a **CEP** Illustrator extension, not UXP or hybrid. The evidence is `CSXS/manifest.xml`, the HTML panel, `CSInterface.js`, ExtendScript in `jsx/hostscript.jsx`, and the CSXS 11 runtime declaration. The unchanged plugin ID is `com.signarama.helper`; the initial version is `1.0.0`. No UXP manifest, `.ccx` build, Adobe signing configuration, package manager metadata, release workflow, updater, or packaging script existed before this implementation.

The existing panel settings are written by ExtendScript to an OS user-data location and a development snapshot exists at `.local/panel-settings.json`. Update preferences are deliberately separate from both the extension and the existing panel settings. No Git remote is configured in this checkout, so repository visibility could not be established. The updater uses anonymous public GitHub Release access and contains no credential. If the repository is private, automatic API/download access is intentionally unavailable: publish assets through a protected company endpoint with short-lived URLs, or require the user to download the release in an authenticated browser. Never add a PAT to the extension.

## Design and behavior

The panel checks `https://api.github.com/repos/Monshi10x/Signarama-Illustrator-Helper/releases` asynchronously 1.5 seconds after every panel startup, unless automatic checks are disabled. **Check for Updates** always performs a fresh check. Stable is the default channel and ignores drafts and prereleases; beta allows prereleases. The checker inspects only the newest compatible published release with `update.json` and compares that version with the installed version; it does not download manifests for every historical release. Malformed manifests, disallowed download hosts, wrong plugin IDs/types, or non-newer semantic versions are rejected. GitHub release downloads may redirect from `github.com` to the exact `release-assets.githubusercontent.com` asset host; both are allowlisted while lookalike domains and non-HTTPS URLs remain rejected.

The Updates tab has one button. It checks, then becomes **Update now**. Progress, success and errors all show in the tab: no PowerShell, no Windows prompt and no second window. Illustrator stays open.

Installing, in `updater.js`:

1. The ZIP is downloaded and its size and SHA-256 are checked.
2. It is read in memory (`archive.js`; every file's CRC and path is checked), and the plugin ID and version must match.
3. The files it replaces are copied to a backup. The two latest backups are kept.
4. The files are written in place, the manifest last. Files the new version no longer has are removed from `CSXS`, `css`, `js` and `jsx`. `jsx/scripts` and `.local` are never cleaned.
5. If anything fails, every file is put back.
6. The panel reloads itself as the new version. A restart is only asked for when the manifest changed, because Illustrator reads that at start-up.

If this Windows user can't write to the installed folder, the update goes to `%APPDATA%\Adobe\CEP\extensions\Signarama-Illustrator-Helper` instead. CEP loads the highest version of an extension, so it takes over the next time Illustrator starts.

Update logic is separated into:

- `semver.js`: semantic parsing and comparison.
- `manifest.js`: strict update metadata and release selection.
- `runtime.js`: GitHub checks, external preferences, downloads, hashing and logging.
- `archive.js`: ZIP reading and path safety.
- `updater.js`: validate, back up, replace and roll back.
- `ui.js`: panel state only.

## Paths and retained data

CEP installation paths vary by deployment. Common paths are `%APPDATA%\Adobe\CEP\extensions\Signarama-Illustrator-Helper` on Windows and `~/Library/Application Support/Adobe/CEP/extensions/Signarama-Illustrator-Helper` on macOS. The updater operates on the actual running extension directory rather than assuming either location.

Updater state is outside that replaceable directory:

| Data | Windows | macOS |
| --- | --- | --- |
| Root | `%APPDATA%\Signarama\Illustrator Helper` | `~/Library/Application Support/Signarama/Illustrator Helper` |
| Preferences | `update-preferences.json` under root | same |
| Downloads | `updates\downloads` | `updates/downloads` |
| Backups | `updates\backups\<version>` | `updates/backups/<version>` |
| Logs | `updates\logs\YYYY-MM-DD.jsonl` | `updates/logs/YYYY-MM-DD.jsonl` |

At most ten update log files are retained. Logs contain non-sensitive status and errors; query strings, auth headers, tokens, licence data, and full private signed URLs are never logged. Existing panel preferences, presets, and local data are not copied into the ZIP or installation swap, so they survive. Update preference schema 1 is merged idempotently with defaults when read.

## Versions, builds, and releases

`package.json` is the version source of truth. Before validation, CI synchronizes both CEP manifest attributes to it so a previously mismatched branch can recover instead of blocking the version job. `npm run lint` then verifies the synchronized values. Every validated push to `main` or `master` automatically increments the patch version, synchronizes both CEP manifest attributes, commits the result with `[skip ci]`, tags that commit, and publishes a stable GitHub Release containing the updater assets. The repository must allow GitHub Actions write access to the protected branch. For a manual version change, keep the files synchronized with:

```bash
npm version patch --no-git-tag-version
npm run version:sync
npm run lint
npm test
npm run build
npm run package
git add package.json package-lock.json CSXS/manifest.xml
git commit -m "Release v$(node -p "require('./package.json').version")"
git tag "v$(node -p "require('./package.json').version")"
git push origin HEAD
git push origin --tags
```

The automatic branch workflow and the manual tag workflow build, package, compute SHA-256, generate `update.json`, and attach the ZIP, manifest, and `SHA256SUMS` to a GitHub Release. For an automatic branch release, the workflow passes the intended version tag through `UPDATE_TAG` because GitHub keeps its reserved `GITHUB_REF_NAME` set to the branch name. The automatic workflow uses GitHub CLI to create a published release and its tag together after packaging succeeds, avoiding orphan version tags. It then queries the same unauthenticated GitHub API used by the extension and fails unless the release is publicly discoverable, non-draft, stable, and contains all updater assets; the successful check prints the public release URL in the Actions log. The extension discovers versions from these published releases—not from the version displayed in branch files or from tags alone. Confirm releases at `https://github.com/Monshi10x/Signarama-Illustrator-Helper/releases`. The repository itself must be public because the installed extension intentionally contains no GitHub credential. The workflows use only the repository-scoped `GITHUB_TOKEN`; no custom secret is required. Configure Actions with **Read and write permissions** for repository contents and releases. Protect `main`/`master` while allowing this workflow to push its version commit.

For a beta, set a SemVer prerelease in both version locations (for example `1.1.0-beta.1`), commit, and tag it exactly:

```bash
git tag v1.1.0-beta.1
git push origin HEAD v1.1.0-beta.1
```

The workflow marks tags containing `-` as GitHub prereleases and the generator assigns the beta channel. Only users explicitly selecting beta receive them. Return to stable by selecting Stable; no data migration is performed by this updater.

## Rollback and uninstall

Rollback is automatic when an install fails. To go back by hand, close Illustrator and copy the contents of `updates/backups/<version>` over the extension folder. A backup holds only the files that the update replaced or removed.

To uninstall, close Illustrator and remove the extension directory. Optionally remove the external Signarama root above to delete update preferences, packages, backups, and logs; leaving it preserves settings for reinstall.

## Security decisions and limitations

- Only HTTPS and an explicit GitHub host allowlist are accepted; TLS verification remains enabled.
- No GitHub or Adobe credentials are embedded. Public releases are the supported unattended source.
- SHA-256, package size, plugin ID, semantic version, required structure, and ZIP paths are checked before replacement.
- Downloaded content is never executed before verification. `eval` is not used by updater metadata code.
- ZIP filenames are locally derived from validated SemVer.
- Antivirus or company policy may block writing the files. The old version is then kept and the tab says so.
- Adobe package signing did not exist in the repository. ZIP hashing provides integrity, but not publisher identity beyond GitHub/TLS. Add ZXP signing in CI if a trusted certificate becomes available.
- Automated tests cover install, rollback, the read-only fallback and the tab itself. Reloading inside Illustrator must be tried by hand.

## Manual acceptance checklist

Before production, test offline/current/available checks, skip and remind-later, stable and beta selection, interrupted and bad-checksum downloads, corrupt/traversal archives, insufficient permissions, successful replacement, forced rollback, settings retention, and existing panel operations. Repeat on supported Windows and macOS versions with the actual Illustrator build.

## Publishing a script from the panel

**Scripts > Publish a script** writes a file to `jsx/scripts` on the repository's default branch (`master`) through the GitHub API. That push starts the release workflow, so everyone gets the script with the next update.

The repository is public, so no key is in the code. Each computer that may publish is set up once with a fine-grained GitHub key (this repository only, Contents: Read and write). It is encrypted with the publishing password (scrypt and AES-256-GCM) in `publish-key.json` under the root above. Neither the key nor the password is logged or saved with the panel settings.

If the branch already has a script of that name (in any mix of capitals), the panel says it already exists and asks before overwriting it.
