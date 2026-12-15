# WinTuner GUI – Project Status

## Current Version

Development version: **0.10.29**

Latest published stable release: **v0.10.29**

Repository:
`manuelhoefler17-gif/WinTuner-GUI`

Branches:

- `main` = stable
- `Test` = active development
- Changes are developed and tested on `Test`
- Changes reach `main` only through Pull Requests

The v0.10.28 release is published and verified. The retry fix and release metadata reached `main` through Pull Requests #155 and #156; `Test` is synchronized with `main` after each merge.

## 0.10.29 Release Preparation

- Implementation integrated through Pull Request #159 at de5cef0 after both GitHub checks passed; main and Test were synchronized.
- Final local validation: 64 PowerShell files parsed without errors; 347 Pester tests passed; git diff --check passed.
- User confirmed the separate search-result selection workflow and the real package-list upload after the nested artifact-validator fix.
- Release metadata dated 2026-12-15. Distribution uses WinTuner_GUI.ps1 and WinTuner_GUI.ps1.sha256; tagged standalone dependency bootstrap and downloaded assets are verified as part of publication.
- Remaining validation limits are broader installation-report E2E cases and live confirmation of AutoUpdate on the reported global assignment. Controlled old-app cleanup and sanitized diagnostic export remain future work.

## Development Work for 0.10.29

- Added a package-list dialog in WinGet Apps with TXT/CSV import, exact ID/version resolution, duplicate handling, local-package versus verified-tenant upload modes, background processing, per-package results and cooperative cancellation. Limits are 500 input rows/1 MB; upload creates new unassigned Intune apps. Existing centralized artifact validation/reuse and final upload validation are preserved; reviewed versions cannot silently fall back. The reported Notepad++.Notepad++ ID now passes import and real source resolution.
- Automated list coverage includes TXT/CSV, plus signs, unsafe IDs, unresolved/duplicate plans, package-only isolation, validated reuse, hash/artifact/version blocking, tenant changes, cancellation before uploads and progress-write failures. The actual GUI worker is exercised through JSON in both modes with simulated uploads. Real read-only preview resolved 7zip.7zip, Microsoft.PowerToys and Notepad++.Notepad++. Desktop automation did not expose the newly started GUI window. The user subsequently confirmed the manual search/selection flow and, on 2026-12-15, the real package-list upload after the nested-module fix.

- Imported TXT/CSV entries now accept app names as well as exact IDs. Names search WinGet and expand to deduplicated exact package options marked RequiresSelection; the unspecialized plan cannot run until explicit selection creates an exact operation plan. Missing searches stay unresolved. Live FileZilla verification matched the winget CLI: only GregorKrebs.NeoSSHWinManager via its alternative tag, no FileZilla package in the queried source. No substitute is selected automatically.
- Package-list mode changes now preserve imported rows, exact reviewed versions, results and checkbox selection. Added asynchronous name/ID search with up to 100 safe matches per query in a separate result grid. Clicking one match adds only that exact package, checked, to the package list; new searches replace only the result grid. Duplicate clicks preserve the existing version, result and checkbox. Imported resolved IDs start checked; imported name suggestions remain unchecked. The package list has a 500-app limit. Only checked resolved apps enter the operation plan; successful rows are unchecked while failures/unprocessed rows remain available for explicit retry.
- Reproduced the reported all-upload failure locally: the nested upload module could not resolve Test-WinTunerPackageArtifact. The upload module now imports its own Core dependency. Regression tests exercise actual nested final validation with only the external deployment stubbed, including zero deployments if the exact artifact disappears. Upload results expose sanitized stage/type/HTTP diagnostics; the user confirmed the real tenant upload after this fix on 2026-12-15.
- Read-only live name search for OLE DB resolved the distinct Microsoft.SQLServer.OLEDBDriver.18 and .19 packages. Native WinForms control tests cover preserved rows/checks on mode changes and subset-result mapping by package ID. No real tenant writes were performed by automated validation.
- The fixed-call security refactor was integrated separately into main through PR #158 on 2026-11-02 (merge 057b941), after all 238 tests on the stable baseline, both GitHub checks and an automated review without findings. main/Test were synchronized; all 24 saved local development files were restored and SHA256-verified. The remaining 0.10.29 work passed 347 local tests and its package-list upload was manually confirmed; Git integration was authorized on 2026-12-15. No tag/release was created by this integration; the external scanner must be rerun against main.

- Feature-list item 6: read-only installation-status viewer in Settings, available while signed in and idle. App selection includes name, version and exact Intune ID; refresh reads only that app's report.
- Managed-app inventory uses paginated Graph beta reads in the same verified session as the installation report. External/cyclic pagination is rejected; the expected tenant is checked before/after each request and results are discarded if the GUI identity/session changes.
- Shows installed, pending, failed, not-installed and not-applicable device counts separately with a retrieval timestamp. Missing/malformed reports and access errors never become fake zero counts. Upload success remains separate from device-installation success.
- Initial app-list loading reads the first report once. Later app/report reads are manual; there is no continuous polling or report query per inventory entry. Existing superseded versions remain selectable by exact version/ID.
- Background reads support asynchronous cancellation on closing the viewer. Report errors are sanitized and do not alter existing upload/update results. No new permissions or report persistence were added.
- Addressed the reported confusing username lock after logout with a selected profile. Interactive usernames are editable while signed out and idle; user input or committed recent-account selection visibly switches to manual sign-in, preserves the input and saved profile, and clears old tenant/application credentials.
- Added direct Manual sign-in and Tenant profiles controls with explanatory header text and room for narrow-window theme layout. Programmatic restoration keeps its profile; connected/busy states block changes and save failures block login.
- Manual testing exposed the obsolete installSummary API path despite its remaining API reference page. Switched to Microsoft's documented getAppStatusOverviewReport replacement, with exact app filtering, schema-based Int64 mapping and UTF-8/HTTP response handling. The POST helper is restricted to this read-only report action; general Graph requests retain GET/PATCH only.
- Report failures now expose sanitized stage/HTTP/category/type/allowlisted Graph-code diagnostics, not raw bodies or a blanket tenant-change explanation. Manual refresh is paced and identical report errors are logged at most once per thirty seconds per app/view until recovery.
- The reported Chrome SHA256 mismatch remains safely blocked. The batch result now explains the integrity failure, and a digest containing 429/500-like digits cannot cause automatic integrity retries. No bypass or unvalidated fallback was added.
- Automated validation passed: all 64 PowerShell files parse without errors, all 347 Pester tests pass, and git diff --check passes. Tests cover report schema/order, UTF-8 and HTTP responses, Int64 and zero counts, absent/ambiguous/invalid reports, exact returned app IDs, paginated/empty inventories, external/cyclic link rejection, tenant changes, safe POST restrictions and sanitized HTTP diagnostics. The actual report worker is covered with interactive, client-secret and certificate contexts. Native ComboBox events cover profile restoration versus user edits, recent-account selection, partial/full username validation, logout editability, credential clearing, preserved profile files and busy/save-failure guards. Integrity tests verify zero uploads for a hash mismatch and no retries caused by HTTP-like digits in a digest.
- The test runner now also fails when Pester reports a failed test container/discovery, even when FailedCount is zero.
- HTTP 404 package-build results now identify the package/version and explain catalog versus resource availability without assuming whether a manifest or installer failed. No upload follows a failed build; unrelated errors and integrity failures retain their own handling.
- Investigated missing AutoUpdate on global Available targets: the existing helper was target-independent, but stopped at its first assignment error and did not verify persisted changes. Per-assignment failures now allow later targets to proceed; changed settings are read back, and unresolved warnings surface in the GUI summary. Tests explicitly cover All users/All devices, preserved settings/targets, mixed intents, continuation after 404 and unchanged readback. Live confirmation of the reported global-target case remains pending.
- Final manual GUI/tenant validation is pending, including comparison with Intune and closing the viewer during an active read. The user authorized the v0.10.29 tag and release on 2026-12-15; broader live-report/global-target cases remain documented validation limits.
- Added a startup check for the latest stable upstream WinTuner module from the public PSGallery. Missing/new versions are installed at CurrentUser scope before exact-version import, without removing existing versions, changing trust or skipping publisher checks. Gallery failures explicitly warn before using an installed version; failed known updates/imports stop startup. A loaded older module requires a fresh process.
- Live startup-helper validation installed and imported the Gallery's stable WinTuner 1.4.1 for the current user. All eight required upstream cmdlets and the existing deployment parameters are present. No tenant writes were performed during validation. Brother iPrint&Scan was identified by the user as the app affected by the pending global-target AutoUpdate case.
- Remaining feature-list items after this block: 7 (controlled old-app cleanup), 8 (sanitized diagnostic export).
- Addressed the reported security-check pattern by removing BuildPackage/ValidateArtifact/DeployPackage executable parameters from app updates, Discovery deployment and individual uploads. Fixed private helper calls preserve the prior build, exact-validation, Graph-ID/KeepAssignments and deployment behavior. Pester mocks replace callback injection in tests; isolated-runspace substitutes remain test-only. Boundary tests reject all three parameters before executing supplied code and check deployment forwarding/code-like text as data. The external security scanner has not been rerun; other callback interfaces and download integrity are outside this focused change.

## Completed Work for 0.10.28

- Investigated the reported Claude update retries: package creation returned HTTP 429; the later attempt succeeded. Duplicate retry lines came from calling both Update-Status (which logs already) and Write-Log.
- Background package retry progress now carries the numeric HTTP status through the JSON boundary and uses one status/log call. Raw response bodies and authentication data are excluded from retry messages.
- HTTP 429 without a usable Retry-After now uses 15/30 second fallback waits. Valid server delays remain authoritative; other transient fallback waits, three-attempt cap, 120-second total wait budget, cancellation and deployment replay protection remain intact.
- Automated validation passed: all 56 PowerShell files parse without errors, all 226 Pester tests pass, and git diff --check passes. Regression coverage exercises the real package-build/batch/JSON/GUI-log path with a simulated 429, verifies exactly one retry log entry and one deployment after recovery, and covers longer backoff, server Retry-After precedence, budget limits, cancellation and non-retryable failures.
- The user confirmed that the error did not occur in the final manual GUI test and authorized continuation. A real 429/retry was not reproduced in that test; retry behavior is covered by automated regression tests. The external service's rate limit cannot be removed by this fix.
- The fix was integrated through Pull Request #155 after both GitHub checks passed, and Test/main were synchronized at f857b7f. The user approved tagging and publication of v0.10.28.
- Planned feature-list item 6 (installation status) remains next after this focused retry fix.

Release completed on 2026-10-29:

- Merged release metadata through Pull Request #156 after both GitHub checks passed.
- Created and pushed annotated tag v0.10.28 from synchronized main/Test commit 025be47.
- Published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum.
- Independently downloaded both assets and verified version, syntax and SHA256 integrity.
- Executed the downloaded script's actual standalone bootstrap in a fresh temporary folder. All 19 runtime files match their tagged Git blobs exactly, parse without errors and produce release marker 0.10.28.
- WinTuner_GUI.ps1 SHA256: 2D92C69B9B971D6F7DCEA8FC873F2DA85D3204BCD6DBCC86D0298D496F5EEDDB.

## Completed Work for 0.10.27

- Feature-list item 5: named tenant profiles containing expected tenant GUID, authentication mode/identity and default package folder, with opt-in copying of an existing DPAPI-protected secret.
- Added Settings profile management, explicit manual configuration, startup restoration and a profile/tenant/authentication header.
- Profile switching requires a disconnected, idle GUI and clears the previous identity. Authentication edits detach the profile; saving a profile does not relabel or switch an active session.
- The login worker verifies the actual tenant against the selected profile before Intune inventory reads or app-only permission preflight. Missing/malformed selected profiles block login.
- Profile storage is separate from caches, schema validated and written atomically under a named mutex. Tenant IDs of existing profiles are immutable; no plaintext credentials or tokens are stored.
- Automated validation passed: all 55 PowerShell files parse, all 221 Pester tests pass, and git diff --check passes. Tests include DPAPI-only profile secrets, credential isolation, malformed/duplicate profile blocking, profile restoration and the actual login worker rejecting a wrong tenant in all three modes before Intune inventory/preflight reads.
- The user confirmed the final profile workflow and successful profile restoration after a GUI restart. The interactive profile manager was tested with a saved customer configuration.
- Implementation was integrated through Pull Request #152 after both GitHub checks passed; `Test` and `main` were synchronized at 9daea99.
- The user authorized tagging and publication of v0.10.27; app-only profile login has automated coverage but was not explicitly confirmed in this final manual test.
- Remaining feature-list items after profiles: 6 (installation status), 7 (controlled old-app cleanup), 8 (sanitized diagnostic export).

Release completed on 2026-10-29:

- Merged release metadata through Pull Request #153 after both GitHub checks passed. The implementation was previously merged through Pull Request #152.
- Created and pushed annotated tag v0.10.27 from synchronized main/Test commit 371e7bf.
- Published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum.
- Independently downloaded both assets and verified version, syntax and SHA256 integrity.
- Executed the downloaded script's actual standalone bootstrap in a fresh temporary folder. All 19 runtime files match their tagged Git blobs exactly, parse without errors and produce release marker 0.10.27.
- WinTuner_GUI.ps1 SHA256: 6B3EC1DD3307BD1983C36A2E7AB3417A2559D35A1FEA5DF3955CB50D691B6A65.

## Completed Work for 0.10.26

- Implemented feature-list item 4: persistent tenant/package update rules for Update All exclusions and exact-version pins/holds, with optional reason and local-time expiry.
- Exclusions affect only Update All; deliberately checked updates remain allowed. Pins affect both update actions and do not initiate downgrades.
- Keep held/skipped results visible, calculate button/check-all eligibility centrally, and show applied rules/skipped apps in deployment preview.
- Validate current rules before preview/build and before upload. Validate pinned target availability in WinGet and block stale approvals when the effective target changes.
- Store rules independently of credentials in %APPDATA%\WinTunerGUI\UpdateRules\<tenant-id>.json with tenant/schema validation, serialized atomic writes and fail-closed loading.
- Refresh idle rule/expiry display every 30 seconds, and preserve rules across cache clearing, tenant switches and app replacement.
- Automated validation passed: 53 PowerShell files parsed without errors, all 204 Pester tests passed, and git diff --check passed. Tests cover tenant-separated storage, malformed-file blocking, expiry, exact pins/holds, original-candidate preservation, action state and the actual worker with exclusions, pinned targets and mid-build rule changes.
- The user confirmed the final manual GUI rule workflow worked and authorized publication of v0.10.26.

Release completed on 2026-10-29:

- Merged implementation and release metadata through Pull Request #150 after both GitHub checks passed.
- Created and pushed annotated tag v0.10.26 from main/Test commit e82a92a.
- Published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum.
- Downloaded both assets again and verified version, syntax and SHA256 integrity.
- Executed the downloaded script's standalone bootstrap; all 18 runtime files match the tagged release and parse without errors, and the release marker is 0.10.26.
- WinTuner_GUI.ps1 SHA256: D49053AE90EBCA2B72E6F6DC23B764F5F7294503A611B21A5EE28E5E91759CB8.

Next feature-list items: 5 (tenant profiles), 6 (installation status), 7 (controlled old-app cleanup), 8 (sanitized diagnostic export).

## Completed Work for 0.10.25

First implementation block from the agreed feature list:

1. Bounded transient retries for package builds and direct delegated Graph calls; no automatic replay of complete deployments.
2. Read-only deployment preview with live assignment details, explicit approval and final stale-plan/version checks before upload.
3. Local tenant-scoped update history with per-item persistence, Settings viewer and CSV export.

Manual preview testing found that Graph v1.0 does not expose Win32 displayVersion. The live app-version read now uses beta, while assignment requests remain on v1.0. A missing version fails with a separate diagnostic; the worker fixture now models the endpoint difference.

Automated release validation passed: 51 PowerShell files parsed without errors, all 190 Pester tests passed, and git diff --check passed. Coverage includes the actual GUI worker with simulated Intune APIs (preview without writes, approved deployment, stale assignment blocking and history persistence), as well as the Graph API version-field regression.

Manual validation completed:

- Preview displayed the correct old/target versions and Available/Required/no-assignment cases for 7-Zip and Adobe Reader.
- A real 7-Zip update from 26.03 to 26.05 completed and appeared in the tenant history as Updated.
- The user supplied the CSV export with the expected tenant, operation, app, version and outcome fields.
- The user authorized commit, PR, merge and publication of v0.10.25.

Release completed on 2026-10-29:

- Merged implementation and release metadata through Pull Request #148 after both GitHub checks passed.
- Created and pushed annotated tag v0.10.25 from main/Test commit 16b3607.
- Published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum.
- Downloaded both assets again and verified version, syntax and SHA256 integrity.
- Executed the downloaded script's standalone bootstrap; all 17 runtime files match the tagged release and parse without errors, and the release marker is 0.10.25.
- WinTuner_GUI.ps1 SHA256: 2C1536E2728F56C816FCCFAF63031B8F6A792A0244055D082C8369FA35D28502.

Following implementation blocks, in priority order:

4. Exclude apps from Update All or pin versions, optionally with a reason and expiry.
5. Tenant profiles with clear active-tenant and authentication identity display.
6. Show installation success/pending/failure counts after upload.
7. Propose old app cleanup using retention rules and dependency/assignment checks.
8. Export a sanitized support/diagnostic report.

## Completed Work for 0.10.24

- Isolate update-scan progress callback failures so a temporary progress-file write collision cannot abort an otherwise valid scan; add a regression test covering reporting failures at all stages.
- Shared interactive sign-in requests all four existing delegated scopes through WinTuner.
- Direct Graph requests for Discovery and Available-assignment AutoUpdate use Get-WtToken from the same credential provider, including its token renewal.
- User and tenant are checked through Graph /me and /organization before session metadata is shared across runspaces. No tokens are stored in that shared metadata.
- Logout and a new login clear the shared interactive context. Client-secret/certificate Graph SDK flows remain in place.
- Automated release validation passed: 45 PowerShell files parsed without errors, 170 Pester tests passed, and git diff --check passed. Tests cover shared permission requests, identity rejection, failed tenant verification, provider token retrieval on later requests, PATCH content, external URL rejection, runspace reuse/logout, the existing app-only request path, and update-scan progress failures.
- The user confirmed a single interactive sign-in in the GUI and authorized publishing v0.10.24. Long-lived token renewal has not yet been validated in a tenant session.
- The current GUI log also records a completed update scan with 19 checked apps and 11 candidates.

Release completed on 2026-10-29:

- Merged implementation and release metadata through Pull Request #146 after both GitHub checks passed.
- Created and pushed annotated tag v0.10.24 from main/Test commit 49f085e.
- Published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum.
- Downloaded both assets again and verified version, syntax and SHA256 integrity.
- Executed the downloaded script's standalone bootstrap; all 15 runtime files match the tagged release and parse without errors, and the release marker is 0.10.24.
- WinTuner_GUI.ps1 SHA256: 579A60C595346BAEDBAF3CAF0B2079ED2C46A5E26AD5B8B4638FE4A058B9B3BD.

## Completed Work for 0.10.23

- Enable AutoUpdate superseded apps on copied Available assignments of the newly deployed app after an existing Intune app is updated.
- Preserve other assignment settings and skip other assignment intents.
- Report configuration failures as warnings after a successful deployment, avoiding an unnecessary repeated deployment.
- Manual tenant test confirmed Greenshot updated from 1.3.315 to 1.3.328 and its Available assignment shows AutoUpdate = Yes.
- A transient HTTP 429 during package creation failed safely; a user-initiated retry succeeded.
- Release validation passed: 44 PowerShell files parsed without errors, 161 Pester tests passed, and git diff --check passed.
- Unified interactive authentication is deferred to the next development change after this release.

Release completed on 2026-10-29:

- Merged implementation and release metadata through Pull Request #144 after both GitHub checks passed.
- Created and pushed annotated tag v0.10.23 from main/Test commit bfa7081.
- Published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum.
- Downloaded both assets again and verified SHA256 integrity.
- Executed the standalone bootstrap from the downloaded GUI script; all 15 runtime files match the tagged release and parse without errors, and the release marker is 0.10.23.
- WinTuner_GUI.ps1 SHA256: CCB8263EA2ADADF95735B60E4CCA0225251D81F5A673F7617DDAEB84E20053E2.

---

## Development Environment

Primary local repository:

`C:\Intune\WinTuner\Entwicklung`

Do not modify:

`C:\Intune\WinTuner\WinTuner_GUI.ps1`

PowerShell version:

PowerShell 7 (`pwsh.exe`)

Run the development GUI with:

`pwsh.exe -File .\WinTuner_GUI.ps1`

A Git checkout is considered a development environment.

Development checkouts use local `Modules` and `Workers` files and must not silently replace them with release files.

---

## Current Architecture

Main application:

- `WinTuner_GUI.ps1`

Modules:

- `Modules/WinTuner.AppUpdate.psm1`
- `Modules/WinTuner.Retry.psm1`
- `Modules/WinTuner.UpdateHistory.psm1`
- `Modules/WinTuner.UpdateRules.psm1`
- `Modules/WinTuner.Authentication.psm1`
- `Modules/WinTuner.Connection.psm1`
- `Modules/WinTuner.Core.psm1`
- `Modules/WinTuner.DiscoveryDeployment.psm1`
- `Modules/WinTuner.DiscoveryScan.psm1`
- `Modules/WinTuner.Intune.psm1`
- `Modules/WinTuner.Logging.psm1`
- `Modules/WinTuner.PackageBuild.psm1`
- `Modules/WinTuner.PackageUpload.psm1`
- `Modules/WinTuner.Settings.psm1`
- `Modules/WinTuner.SupersededRemoval.psm1`
- `Modules/WinTuner.UpdateScan.psm1`
- `Modules/WinTuner.Winget.psm1`

Workers:

- `Workers/WinTuner.DiscoveryWorker.ps1`

Tests:

- `Tests/`

---

## Completed Work for 0.10.14

### Self Update

The self-update system has been stabilized.

Implemented:

- automatic restart after successful update
- removal of obsolete manual restart prompt
- backup before script replacement
- rollback if update replacement/restart fails
- SHA256 validation support
- temporary download before replacement
- semantic version comparison
- standalone release bootstrap
- development checkout detection

Important behavior:

A Git checkout must not download release dependencies over local development files.

If required local development files are missing, startup stops with a development error.

---

### Discovery

The Discovered Apps workflow has been significantly improved.

Implemented:

- Microsoft Graph pagination
- retry handling
- detected-app cache
- persistent WinGet discovery cache
- isolated PowerShell worker processes
- batched WinGet lookups
- cancellation support
- duplicate search-term handling
- fuzzy matching
- application-name normalization
- cache-hit reporting
- Graph Fresh/Cached status
- last successful discovery timestamp

Repeated discovery scans should make heavy use of cached data when appropriate.

---

### Update Scan UX

Update scanning now reports:

- total applications checked
- update candidates found

Example:

`Update scan complete | Checked: 18 | Candidates: 13`

---

### Package Creation and Upload

Package handling has been hardened.

Implemented:

- session-based same-version package reuse
- selecting another package version invalidates Upload
- successful package builds store the effective built version
- obsolete `.wtpackage` handling removed
- upload validates package root existence
- upload validates `win32LobApp.json`
- upload reads the exact expected `.intunewin` filename from metadata
- upload is blocked if the exact referenced `.intunewin` is missing

Deployment still uses:

`Deploy-WtWin32App -PackageId ... -Version ... -RootPackageFolder ...`

---

### Centralized Upload State

Upload button state is now calculated centrally.

The state considers:

- tenant connection
- selected application
- selected package version
- built version
- package metadata
- expected `.intunewin`

State is recalculated on:

- app selection changes
- version changes
- login
- logout
- successful build
- package reuse
- upload errors

A failed upload must not blindly re-enable the Upload button.

---

### README

README has been rewritten for the current architecture.

It now documents:

- modular architecture
- Modules and Workers
- release bootstrap
- development checkout behavior
- package validation
- session-based package reuse
- discovery pipeline
- cache behavior
- self-update
- Test -> Pull Request -> main workflow
- troubleshooting
- future plans

---

## Important Design Decisions

### Package Reuse

Current behavior:

Package reuse supports GUI restarts, but existing package folders are never trusted solely because they exist.

For the currently selected package ID and version, reuse requires:

- a package directory under the selected package root
- readable `win32LobApp.json` metadata
- a metadata `displayVersion` matching the selected version
- a safe leaf filename ending in `.intunewin`
- the exact non-empty `.intunewin` referenced by the metadata
- no path traversal or reparse-point package file

`$script:builtVersions` remains an in-memory state cache. After a restart it is repopulated only from an artifact that passes the same centralized validation used for Upload state, post-build checks, and click-time upload checks.

Invalid or stale artifacts keep Upload disabled and package creation rebuilds them.

---

### Upload Safety

Never enable Upload only because a directory or `.intunewin` exists.

The selected package/version and the build metadata must match.

Click-time validation remains a final defense even if UI state already indicates the package is ready.

---

### Git Workflow

Never develop directly on `main`.

Normal process:

`Test -> Pull Request -> main`

After a PR merge:

1. pull `main`
2. fast-forward local `Test`
3. push `Test`
4. verify `main` and `Test` are identical

Do not use:

`git add .`

or:

`git add -A`

Stage only explicitly intended files.

---

## 0.10.14 Release Status

Released: **2026-09-09**

Completed:

- finalized `CHANGELOG.md` for 0.10.14
- completed manual E2E testing
- verified version references and release documentation
- validated PowerShell syntax and automated tests
- created tag `v0.10.14`
- published the GitHub release
- attached `WinTuner_GUI.ps1` and its SHA256 checksum
- verified standalone dependency bootstrap
- verified self-update from v0.10.13 to v0.10.14, including automatic restart, backup, dependency refresh, and checksum validation

---

## 0.10.15 Release Status

Released: **2026-09-10**

Completed:

- safe package reuse across GUI restarts
- centralized persistent artifact validation
- package-root state recalculation
- automated positive and negative package-artifact tests
- centralized Updates action state based on connection, scan results, selection, and active operations
- filter-stable checked update candidates
- tenant-specific update candidate cleanup on logout
- automated update-action-state tests
- centralized Discovery action state for connection, scan, cancellation, deployment, results, and selection
- filter- and sort-stable Discovery selections with unique object mapping
- partial-result cleanup after canceled or failed Discovery scans
- tenant-specific Discovery cleanup on logout
- successful Discovery deployment removal from the candidate list
- automated Discovery action-state tests
- exact post-build artifact validation before Update and Discovery deployments
- centralized protected package-root validation across package creation, Upload, Updates, and Discovery
- automated package-root validation tests
- installed-to-available version display, candidate/checked counts, and confirmation for checked updates
- Update All based on the current verified scan result
- Discovery match-confidence display and CSV export
- shared local syntax/Pester test runner
- GitHub Actions checks for pull requests to main and pushes to Test
- corrected settings and cache-path documentation
- responsive main content, Updates, Discovery, and header controls without unused space or button overlap
- finalized CHANGELOG.md for 0.10.15
- validated 14 PowerShell files and 39 automated tests
- created and published tag v0.10.15
- published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum
- verified the published assets and checksum through an independent download
- verified standalone dependency bootstrap directly from tag v0.10.15
- verified self-update from v0.10.14 to v0.10.15, including checksum validation, backup, replacement, restart, and dependency bootstrap

---

## 0.10.16 Release Status

Released: **2026-09-11**

Completed:

- moved the Intune and WinGet update scan into an isolated PowerShell runspace
- kept the WinForms UI responsive while the scan loads and checks applications
- changed **Search Updates** into **Cancel Scan** while a scan is active
- added cooperative cancellation after the current WinGet query
- discarded partial candidates on cancellation or scan failure
- kept update and logout actions centrally disabled during the background scan
- added a dedicated update-scan module and automated positive, fallback, cancellation, missing-version, and error tests
- added clean update-scan runspace shutdown when the GUI closes
- moved the Superseded Apps tenant query into an isolated PowerShell runspace
- centralized Superseded search and deletion state around connection, active operations, current results, and valid selection
- changed bulk Superseded deletion to use the current verified search result instead of loading a second tenant list
- added clean Superseded-search runspace shutdown when the GUI closes
- added automated Superseded action-state and cross-workflow busy-state tests
- moved the WinGet Apps package search into an isolated PowerShell runspace
- kept WinGet result ordering and the current query stable while the background search completes
- centralized package-search controls around active operations, current results, and valid selection
- disabled tenant workflows while a WinGet package search owns the shared progress UI
- added clean package-search runspace shutdown when the GUI closes
- added automated WinGet package-search action-state tests
- upgraded GitHub Actions checkout from v4 to v7 for the native Node.js 24 runtime
- moved WinGet version-list retrieval into an isolated PowerShell runspace
- kept the cached version ordering and modal version picker behavior while preventing concurrent workflows
- added clean version-lookup runspace shutdown when the GUI closes
- moved **Create package** into an isolated PowerShell runspace
- preserved package reuse and exact post-build artifact validation on the UI workflow
- kept 404 fallback and hash-mismatch decisions explicit without showing dialogs from the worker runspace
- added clean package-build runspace shutdown when the GUI closes
- added automated package-build fallback and retry tests
- moved **Upload to Tenant** into an isolated PowerShell runspace
- retained click-time artifact validation and added a second exact validation inside the upload worker immediately before deployment
- kept package selection and Upload available after tenant deployment failures while invalid artifacts remain blocked
- added clean package-upload runspace shutdown when the GUI closes
- added automated upload validation, deployment-error, and workflow-routing tests
- moved checked and all-app update deployment into an isolated PowerShell runspace
- kept exact post-build artifact validation immediately before every update deployment
- removed only successful updates from the current candidate list while preserving failed candidates for retry
- added clean update-deployment runspace shutdown when the GUI closes
- added automated update-deployment success, missing-ID, invalid-artifact, partial-failure, and workflow-routing tests
- moved individual and bulk Superseded deletion into an isolated runspace with per-app results and failure-preserving retry behavior
- moved the full Discovery Graph, normalization, cached WinGet matching, deduplication, and cancellation pipeline into an isolated runspace
- moved checked Discovery package creation, exact artifact validation, and tenant deployment into an isolated runspace
- moved post-authentication tenant verification retries out of the WinForms thread
- removed all remaining `DoEvents()` re-entrancy points
- reduced Login, Superseded, and Discovery event handlers to focused workflow entry points
- added module-level negative-path tests and isolated-runspace integration tests for the new workflows

Validation completed:

- PowerShell syntax validation passed for all 34 repository scripts and modules
- all 93 Pester tests passed
- a separate PowerShell runspace loaded the installed WinTuner module and completed the update-scan logic
- cooperative runspace cancellation completed without blocking the caller
- the tenant-connected GUI remained responsive while moving, resizing, and switching tabs during a scan
- canceling a tenant scan worked, and a subsequent full update scan completed successfully
- the tenant-connected Superseded Apps search kept the GUI responsive and returned its current result list with correct action states
- the Superseded search action was enabled after tenant verification, and Discovery search, publisher, and sort controls remained visible through resize and maximization
- the WinGet Apps package search kept the GUI responsive and restored result, version, and package actions after completion
- the WinGet version list loaded without blocking the GUI, and the modal picker restored the expected package actions after selection or cancellation
- package creation completed without blocking window movement, resizing, or tab changes; the exact 7zip.7zip 26.03 artifact passed validation and was safely reused on the second request
- the upload safety module revalidated that exact artifact in an isolated runspace before a non-writing deployment callback
- the update-deployment module revalidated the exact 7zip.7zip 26.03 artifact in an isolated runspace before a non-writing Graph-ID deployment callback
- a real tenant app update completed through the background worker while the GUI remained responsive and the successful candidate was removed from the current update list
- the real tenant upload of 7zip.7zip 26.03 completed successfully in the background while the GUI remained responsive and cleared the package selection afterward
- finalized `CHANGELOG.md` for 0.10.16
- created and pushed annotated tag `v0.10.16` from the synchronized `main` and `Test` commit
- verified standalone dependency bootstrap directly from tag `v0.10.16`, including all 14 runtime files and the release marker
- published the GitHub release with `WinTuner_GUI.ps1` and its SHA256 checksum
- independently downloaded both release assets and verified version, syntax, and SHA256 integrity

Next candidates:

- tenant-connected end-to-end automation where credentials and a safe test tenant can be provided
- further Discovery refinements based on production feedback

---

## 0.10.17 Release Status

Released: **2026-09-11**

Completed:

- restore the Login button immediately after logout when the retained username is valid
- establish the Microsoft Graph context during the initial tenant login and reuse it across background runspaces
- handle fresh Graph dictionary responses in Discovery normalization
- retry the narrow transient Intune collection-enumeration failure while loading existing managed apps
- add regression coverage for fresh Graph data, the transient enumeration retry, logout state, initial Graph authentication, and process-wide context reuse

Automated validation:

- PowerShell syntax validation passed for all 34 repository scripts and modules
- all 98 Pester tests passed

- merged the implementation through Pull Request #125 and the validation status through Pull Request #126
- finalized the 0.10.17 changelog and release version references
- created and pushed annotated tag v0.10.17 from synchronized main and Test
- published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum
- independently verified the published assets, checksum, syntax, and standalone dependency bootstrap

---

## 0.10.18 Release Status

Released: **2026-09-11**

Merged through Pull Request #128 and manually validated:

- added a Discovery checkbox that bypasses the detected-app cache for a deliberately fresh Graph scan
- passed the force-refresh choice explicitly into the isolated Discovery runspace
- kept the refresh choice disabled while a scan or conflicting workflow is active
- added clear status and log reporting for cached-allowed versus forced-fresh scans
- added an interactive read-only tenant E2E runner covering WinTuner authentication, bounded tenant verification, Graph authentication, and detected-app retrieval
- ensured the E2E runner contains no package deployment, creation, or tenant-removal commands and always disconnects both sessions
- updated README test instructions, cache guidance, roadmap, and the previously stale stable-release text
- documented the complete delegated Microsoft Graph permission set requested during login, including its source, purpose, admin-consent requirement, and separate Intune-role requirement
- manually confirmed the forced-fresh Discovery scan returns current tenant results

Additional work merged through Pull Request #129 and manually validated:

- added a Settings dialog that exposes all required delegated Microsoft Graph permissions before sign-in
- manually confirmed the dialog opens before sign-in and displays correctly

Automated validation:

- PowerShell syntax validation passed for all 37 repository scripts and modules
- all 107 Pester tests passed, including focused Discovery, E2E safety, and permission-documentation tests

Pull Requests #128, #129, #130, and #131 were merged. The release commit is present on main and Test.

Release completed:

- finalized the 0.10.18 changelog and verified the application version
- created and pushed annotated tag v0.10.18 from synchronized main and Test commit e6d4de4
- published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum
- independently downloaded both assets and verified the declared and actual SHA256
- verified the downloaded script reports version 0.10.18 and has no PowerShell syntax errors
- verified standalone dependency bootstrap directly from tag v0.10.18
- verified all 14 runtime files match the release content, the release marker is 0.10.18, and no temporary downloads remain
- verified WinTuner_GUI.ps1 SHA256: E1B0ADD03A4D242625D9AA3F1DB21B0578F668D8111698087BC26CB5E61BD1C1

---

## 0.10.19 Release Status

Released: **2026-09-12**

Current scope:

- return Graph retrieval time and cache age with detected-app results
- propagate Graph source metadata through the isolated Discovery pipeline
- show fresh/cached Graph source and cached-data age in the Discovery header, status, and logs
- report the exact Discovery processing stage on failure
- retain the latest Update batch success/failure summary in the Updates tab
- explain that failed Update candidates remain available for retry
- provide a read-only two-pass tenant E2E mode for fresh Graph retrieval followed by verified persistent cache reuse
- add focused automated regression coverage for these behaviors

Validation completed:

- PowerShell syntax validation passed for all 38 repository scripts and modules
- all 117 Pester tests passed
- manually confirmed fresh and cached Discovery source/age display
- manually confirmed the persistent Updates result summary and retry behavior
- manually confirmed the two-pass read-only tenant cache validation

Release completed:

- merged the implementation through Pull Request #133
- corrected the publication date through Pull Request #134
- created and pushed annotated tag v0.10.19 from synchronized main and Test commit 866671f
- published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum
- independently downloaded both assets and verified the declared and actual SHA256
- verified the downloaded script reports version 0.10.19 and has no PowerShell syntax errors
- verified standalone dependency bootstrap directly from tag v0.10.19
- verified all 14 runtime files match the release content, the release marker is 0.10.19, and no temporary downloads remain
- verified WinTuner_GUI.ps1 SHA256: C99A2F47084BCA648D1E8CCFC74E3F84A3A414E16D95903923007CAF2BE14107

---

## 0.10.20 Release Status

Released: **2026-09-12**

Completed and merged through Pull Request #136:

- app-only Microsoft Entra authentication with a customer-owned App Registration
- client-secret login with a masked field, optional Windows DPAPI CurrentUser-protected reuse, and no plaintext secret persistence or logging
- certificate login using a certificate with an accessible private key from CurrentUser\My
- authentication settings for mode, tenant, client ID, DPAPI-protected client secret and certificate thumbprint
- centralized validation for authentication configuration, local certificate availability and Microsoft Graph process context
- reuse of a validated app-only Graph process context by the login verification and Discovery runspaces
- mode-specific permission guidance in Authentication settings plus clearly separated User Login and customer-owned Entra Application requirements in the general GUI summary and README
- interactive user sign-in retained as the default
- automated validation passed for all 43 PowerShell files and 145 Pester tests
- manual GUI validation confirmed authentication-mode persistence, secure secret storage, mode-specific permission guidance and dialog layout
- read-only app-only tenant validation confirmed direct Microsoft Graph mobile-app access and Get-WtWin32Apps retrieval
- main and Test were synchronized at merge commit e36bfd4

Release completed:

- merged the release documentation through Pull Request #137
- created and pushed annotated tag `v0.10.20` from synchronized `main` and `Test` commit `827c927`
- published the GitHub release with `WinTuner_GUI.ps1` and its SHA256 checksum
- independently downloaded both assets and verified the declared and actual SHA256
- verified the downloaded script reports version 0.10.20 and has no PowerShell syntax errors
- verified standalone dependency bootstrap directly from tag `v0.10.20`
- verified all 15 runtime files match the release content and the release marker is 0.10.20
- verified `WinTuner_GUI.ps1` SHA256: `A898D57269254249CC895417F6A92EA859FAF15620F95087C9047DF9EECABC28`

---

## 0.10.21 Release Status

Released: **2026-09-12**

Completed and merged through Pull Request #139:

- clear only the dedicated `WinTuner-PowerShell-CC.nocae` cache before app-only WinTuner authentication
- preserve Microsoft Graph's general MSAL cache and unrelated IdentityService files
- validate `DeviceManagementApps.ReadWrite.All` and `DeviceManagementManagedDevices.Read.All` independently through read-only Graph requests
- identify the exact missing Application permission without exposing raw Intune service JSON
- extend the read-only tenant E2E runner to Interactive, ClientSecret and Certificate modes
- accept E2E client secrets as `SecureString`, clear temporary connection values and prohibit tenant-write commands
- update app-only status, diagnostic and test instructions for the fresh-token behavior

Validation completed:

- PowerShell syntax validation passed for all 43 repository scripts and modules
- all 157 Pester tests passed
- read-only ClientSecret tenant E2E confirmed both Application permissions, 11 managed Win32 apps and 544 detected apps
- fresh-to-cached Discovery validation returned the same 544 detected apps and performed 0 tenant writes
- final manual GUI validation confirmed app-only login, logout/relogin, permission checks, Discovery, Updates and Superseded Apps behavior

Release completed:

- finalized the changelog through Pull Request #140
- created and pushed annotated tag `v0.10.21` from synchronized `main` and `Test` commit `7809828`
- published the GitHub release with `WinTuner_GUI.ps1` and its SHA256 checksum
- independently downloaded both assets and verified version, syntax and SHA256 integrity
- verified standalone dependency bootstrap directly from tag `v0.10.21`
- verified all 15 runtime files match the release content and the release marker is 0.10.21
- verified `WinTuner_GUI.ps1` SHA256: `36EF43CA5920AD8DF831D56F51BE78F5318F60D27C7D5CE07F91EF225F57D0A1`

---

## 0.10.22 Release Status

Released: **2026-09-28**

Completed:

- preserved the WinGet target version across the isolated Discovery worker, normalized results and persistent cache
- rejected incomplete WinGet matches that cannot be deployed safely
- invalidated and refreshed legacy Discovery cache entries without a target version
- added regression coverage for fresh worker results, cache hits and legacy-cache refresh
- manually confirmed the corrected Discovery deployment flow
- live-validated target versions for ams.SolutionAG.ams.Client.X64 and Autodesk.NavisworksFreedom.2027

Validation completed:

- PowerShell syntax validation passed for all 44 repository scripts and modules
- all 160 Pester tests passed
- git diff --check passed

Release completed:

- merged the implementation and release metadata through Pull Request #142
- created and pushed annotated tag v0.10.22 from synchronized main and Test commit c0d2c44
- published the GitHub release with WinTuner_GUI.ps1 and its SHA256 checksum
- independently downloaded both assets and verified version, syntax and SHA256 integrity
- verified standalone dependency bootstrap directly from tag v0.10.22
- verified all 15 runtime files match the tagged release content and the release marker is 0.10.22
- verified WinTuner_GUI.ps1 SHA256: 805E3373ABED06A7852A563D5B54ADADAFA90F52AB73BBE24D7139B7F169A9D2

---

## Testing Expectations

Before committing significant changes:

- run PowerShell syntax validation
- inspect `git diff`
- run `git diff --check`
- test affected GUI flow
- test negative/error paths where relevant

Do not commit until behavior is confirmed.

---

## Coding / Patch Style

Prefer small, safe, incremental changes.

For automated patches:

- use `$ErrorActionPreference = 'Stop'`
- assert expected matches before replacement
- modify in memory
- parse PowerShell syntax before writing
- write only after validation succeeds
- avoid broad regex replacements
- avoid editing unrelated files
- avoid placeholder code such as `...`

For significant function changes, prefer replacing a complete known block rather than fragile partial edits.

---

## Current Release History Context

Latest published stable release:

**v0.10.29**

Current development version:

**0.10.29**

0.10.28 was published and its assets/standalone bootstrap verified on 2026-10-29. The `main` and `Test` branches are synchronized after each release-documentation merge.
