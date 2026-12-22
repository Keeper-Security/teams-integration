# Changelog

All notable changes to the Keeper Security app for Microsoft Teams are documented in this file.

## [1.3.1] - 2026-12-22

### Changed

- Updated the Keeper Secrets Manager SDK to 18.1.0, which adds federated (OIDC) authentication.
- Depends on `botframework-connector` directly instead of the full `botbuilder` package, which the app did not use.

### Security

- Dropping `botbuilder` removes `htmlparser2` and `domutils` and their advisories from the image.

## [1.3.0] - 2026-12-22

### Added

- **OIDC support on Kubernetes.** When running in Docker or Kubernetes, `localhost` / `127.0.0.1` in the Keeper service URL is rewritten to the `commander` service name.

### Changed

- The image is based on Node.js 24 (`node:24-slim`); Node.js 20 is end of life.
- Updated the Keeper Secrets Manager SDK to 17.6.0.

### Security

- The container now runs as a non-root user (`USER 1000:1000`).
  **Upgrade note:** data volumes created by earlier releases are owned by root. The `docker-compose.yml` in this release fixes their ownership automatically through a one-shot `teams-app-data-init` service; update your compose file before pulling the new image. With another setup, run `docker run --rm -v teams-app-data:/app/data --user 0 --entrypoint chown keeper/teams-app:latest -R 1000:1000 /app/data` once. On Kubernetes, set `fsGroup: 1000` for mounted volumes. If the data directory is not writable, the app now exits at startup with these instructions instead of running without saving its state.
- Improved log handling: sensitive values are redacted from log output.
- Approval IDs are generated with `crypto.randomBytes` instead of `Math.random()`.
- Updated `axios` to 1.22.0, `@azure/identity` to 4.14.1 (`@azure/msal-node` 7.x) and `@microsoft/teams.apps` / `@microsoft/teams.common` to 2.3.0. Updated transitive `proxy-addr`, `body-parser`, `follow-redirects`, `qs` and `ws` to patched versions.
- The release workflow pins its actions to commit SHAs and limits the `GITHUB_TOKEN` to read access.

## [1.2.0] - 2026-06-29

### Added

- **Nested Share Folder (NSF) support.** Record creation and access grants now detect whether the target shared folder is a Nested Share Folder and route through dedicated NSF, role-based paths (`createNsfRecord`, `grantNsfRecordAccess`, `grantNsfFolderAccess`) instead of the classic shared-folder flow. Subfolders inherit NSF status from their parent. Applies to `keeper-create-secret`, record requests, and folder requests.
- **Rotate-credentials-on-expiry for time-bound access.** Record and folder request approval cards now include a "Rotate credentials when access expires" toggle. When enabled — and rotation is configured on the underlying records — credentials auto-rotate via PAM when the granted access expires (`--rotate-on-expiration`). The result card surfaces a "Credential Rotation: Enabled on expiry" status, and rotation-not-configured errors are detected and reported.
- **Asynchronous post-create record resolution.** A new flow (`handlers/approval/postCreate.js`, `lookupRecordUidAfterCreate`) resolves the record UID after a record-add / nsf-record-add completes and updates the approval card in place.

### Changed

- CI: upgraded `actions/checkout` to v6 and `docker/login-action` to v4 for Node 24 compatibility.

### Security

- Dependency bumps (transitive): `qs` 6.15.1 → 6.15.3, `form-data` 4.0.5 → 4.0.6, `ws` 7.5.10 → 7.5.11, `side-channel` 1.1.0 → 1.1.1, `hasown` 2.0.3 → 2.0.4.

## [1.1.0] - 2026-05-11

### Added

- Enhanced the `keeper-create-secret` command with shared-folder selection, subfolder support, and improved UX.

### Fixed

- Addressed findings from the penetration-test report.

### Security

- Upgraded `dotenv` to v17.
- Dependency group bumps via Dependabot.

## [1.0.0] - 2026-03-13

### Added

- Initial release: Keeper Security bot for Microsoft Teams — request access to records and folders, share credentials securely with one-time links, SSO Cloud device approvals, and manage approval workflows directly from Teams.

[1.3.1]: https://github.com/Keeper-Security/teams-integration/releases/tag/v1.3.1
[1.3.0]: https://github.com/Keeper-Security/teams-integration/releases/tag/v1.3.0
[1.2.0]: https://github.com/Keeper-Security/teams-integration/releases/tag/v1.2.0
[1.1.0]: https://github.com/Keeper-Security/teams-integration/releases/tag/v1.1.0
[1.0.0]: https://github.com/Keeper-Security/teams-integration/releases/tag/v1.0.0
