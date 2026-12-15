# WinTuner GUI

> 🚀 A PowerShell-based graphical interface for packaging, deploying, discovering and updating Microsoft Intune Win32 applications with WinGet and WinTuner.

[![PowerShell Version](https://img.shields.io/badge/PowerShell-7.0%2B-blue.svg)](https://github.com/PowerShell/PowerShell)
[![License](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)
[![Version](https://img.shields.io/badge/version-0.10.28-orange.svg)](CHANGELOG.md)

## 🎯 Overview

**WinTuner GUI** provides a graphical workflow around the WinTuner PowerShell module by Stephan van Rooij.

It simplifies common Microsoft Intune Win32 application tasks:

- Search WinGet packages
- Select current or older package versions
- Create WinTuner packages
- Upload packages to Microsoft Intune
- Scan existing applications for updates
- Discover applications reported by Intune and match them to WinGet
- Bulk-package and update multiple applications
- Cache expensive WinGet and Microsoft Graph lookups
- Keep long-running tenant and WinGet operations responsive, with safe cancellation where supported

WinTuner GUI requires **PowerShell 7**.

---

## ✨ Key Features

### 📦 WinGet packaging and deployment

- Search WinGet packages directly from the GUI
- Select a specific package version when required
- Package applications through WinTuner
- Reuse matching packages across GUI sessions after validating their metadata and exact `.intunewin` file
- Validate package metadata before upload
- Validate the exact `.intunewin` referenced by `win32LobApp.json`
- Prevent stale application or version selections from enabling Upload
- Upload packages directly to the connected Intune tenant

Existing package folders from earlier GUI sessions are reused only when the selected package ID and version match a valid package directory, the `displayVersion` in readable `win32LobApp.json`, and its exact non-empty `.intunewin` file.

### 🔄 Update management

- Scan WinTuner-managed Intune Win32 applications in a background runspace
- Keep the GUI responsive, show live progress and cancel an active scan safely
- Compare deployed versions with available WinGet versions
- Display the number of checked applications and update candidates
- Select individual or multiple applications
- Keep checked candidates selected while filtering the list
- Enable update actions only when their required scan results and selections exist
- Clear tenant-specific candidates on logout
- Package and deploy updates in bulk

### 🔍 Discovered Apps

The **Discovered Apps** workflow reads application inventory from Microsoft Intune and attempts to match discovered applications with WinGet packages.

The discovery pipeline includes:

- Microsoft Graph pagination and retry handling
- Cached Intune detected-app results
- Persistent WinGet discovery cache
- Application-name normalization and fuzzy matching
- Duplicate search-term handling
- Entire Graph retrieval, normalization and matching orchestration in a background runspace
- Isolated PowerShell worker processes for scalable WinGet queries
- Batched WinGet queries
- Cancellation support with partial-result cleanup
- Action-state validation based on connection, scan, deployment, results, and checked selections
- Filter- and sort-stable selection mapping
- Tenant-specific result cleanup on logout
- Cache hit statistics
- Fresh/cached Graph status
- Timestamp of the last successful discovery

Repeated scans can therefore be significantly faster when cached data is still valid.

### 💾 Caching

WinTuner GUI uses multiple caches for different workloads:

- In-memory WinGet version cache
- Persistent WinGet version cache
- Persistent WinGet discovery cache
- Cached Microsoft Intune detected-app results

The Settings tab provides **Clear All Caches** to clear the local caches used by WinTuner GUI.

Cache lifetimes are workload-specific rather than controlled by one global TTL.

### 🔐 Safer package state handling

Upload availability is calculated from the current application state.

It considers:

- Tenant connection
- Current package selection
- Selected package version
- Successfully built version
- Package metadata
- Expected `.intunewin` file

Existing packages can be reused across GUI sessions only after the selected package ID and version resolve to a valid package directory. WinTuner GUI requires matching `displayVersion` in readable `win32LobApp.json` metadata and the exact non-empty `.intunewin` file referenced by its safe filename.

Changing the application, package version, or package root recalculates Upload readiness. Invalid or stale artifacts cannot enable Upload and are rebuilt when package creation is requested.

### 🔄 Self-update

WinTuner GUI can check GitHub for newer releases.

The self-update process includes:

- Automatic and manual update checks
- Semantic version comparison
- Optional SHA256 validation
- Temporary download before replacement
- Backup of the current script
- Automatic restart after successful update
- Rollback when replacement or restart fails
- Bootstrap of required modular runtime files

### ⚙️ Settings and usability

- Persistent application settings
- Interactive, client-secret, or certificate authentication
- Named tenant profiles with verified tenant and authentication display (since 0.10.27)
- Remembered username support
- Recent-user history
- Background tenant-connection verification with bounded retries
- Configurable package output folder
- Dark and light themes
- Search and filtering
- Status information for long-running operations
- Log rotation
- Crash and exception logging

---

## 📋 Requirements

- Windows 10/11 or Windows Server
- PowerShell 7.0 or newer
- Internet access
- WinGet
- Microsoft Graph access
- Microsoft Intune permissions required to manage Win32 applications

WinTuner GUI uses the **WinTuner** PowerShell module.

If the module is not available, the application attempts to install it automatically for the current user.

Manual installation:

```powershell
Install-Module -Name WinTuner -Scope CurrentUser
```

### Authentication and Microsoft Graph permissions

Interactive user sign-in remains the default. Configure another mode before signing in through **Settings > Authentication...**.

| Mode | Required configuration | Credential handling |
| --- | --- | --- |
| Interactive user | Microsoft 365 user principal name | Microsoft sign-in handles the user credential. The username can be remembered when requested. |
| Client secret | Tenant ID or verified domain, application client ID | Enter the secret in a masked field and optionally protect it with Windows DPAPI for reuse by the same Windows user on the same computer. Otherwise, it is requested for each login. The plaintext secret is never saved or logged. |
| Certificate | Tenant ID or verified domain, application client ID, certificate thumbprint | The thumbprint is saved. The certificate and accessible private key must be in `CurrentUser\My`; private-key material is never copied into WinTuner settings. |

#### User login (interactive)

No customer-owned Entra App Registration is required. Starting with version 0.10.24, one shared WinTuner sign-in requests these delegated Microsoft Graph permissions for both module commands and direct Graph requests:

| Delegated permission | Requested by | Purpose |
| --- | --- | --- |
| `DeviceManagementApps.ReadWrite.All` | Shared WinTuner login | Read and manage Intune applications, including Win32 app uploads and updates. |
| `DeviceManagementConfiguration.ReadWrite.All` | Shared WinTuner login | Preserve the upstream WinTuner scope for reading and managing Intune configuration and policy data. |
| `DeviceManagementManagedDevices.Read.All` | Shared WinTuner login | Read managed-device inventory and detected applications used by Discovery. |
| `Directory.Read.All` | Shared WinTuner login | Read directory data, including the tenant identity verified during sign-in. |

A tenant administrator must grant consent for all delegated permissions. The signed-in account also needs an appropriate Intune role for the operations it performs. These permissions belong to the interactive sign-in path and do not need to be added to the customer-owned app-only registration.

Discovery and assignment updates obtain their access tokens from the existing WinTuner credential provider for each request. There is no second interactive Graph PowerShell login. The GUI shares only verified user/tenant metadata across its background runspaces; it does not save access tokens in settings or its own cache. Token renewal remains with the WinTuner credential provider. Entra consent, MFA, or sign-in policies can still require interaction. Logout clears the shared session metadata and disconnects both providers. Client-secret and certificate authentication retain their existing Graph SDK connection.

#### Entra application (client secret or certificate)

App-only authentication requires a customer-owned Microsoft Entra App Registration with only these Microsoft Graph **application permissions**:

- `DeviceManagementApps.ReadWrite.All` for listing, creating, updating and removing Intune applications
- `DeviceManagementManagedDevices.Read.All` for Discovery detected-app inventory

Add these under **Microsoft Graph > Application permissions**, not Delegated permissions. Delegated permissions and `User.Read` are not required on this App Registration. A tenant administrator must select **Grant admin consent** before app-only login. The tenant must also have an active Microsoft Intune license. Restrict access and credential lifetime according to the tenant's security policy. WinTuner GUI clears only WinTuner's dedicated app-only token cache before each app-only login, forcing the current Entra application roles to be requested without clearing Microsoft Graph's general sign-in cache.
The same summary is available before sign-in from **Settings > Graph Permissions...**. Review the [Microsoft Graph permissions reference](https://learn.microsoft.com/en-us/graph/permissions-reference) and [Microsoft Intune Graph access setup](https://learn.microsoft.com/en-us/intune/developer/configure-graph-api-access) before approving access.

---

## 🚀 Installation

### GitHub release

For normal usage, use the latest published GitHub release.

Download `WinTuner_GUI.ps1` and run it with PowerShell 7:

```powershell
pwsh.exe -File .\WinTuner_GUI.ps1
```

Standalone releases bootstrap the additional runtime files required by the application when they are missing or belong to another release version.

### Git checkout

For development or testing:

```powershell
git clone https://github.com/manuelhoefler17-gif/WinTuner-GUI.git
cd WinTuner-GUI
pwsh.exe -File .\WinTuner_GUI.ps1
```

A Git checkout is treated as a development environment.

The GUI uses the local files from `Modules` and `Workers` and does not replace them with files downloaded from the currently published release.

If required development files are missing, startup stops with a development error instead of silently mixing local and release files.

---

## 🗂️ Project Structure

```text
WinTuner-GUI/
├── WinTuner_GUI.ps1
├── Modules/
│   ├── WinTuner.AppUpdate.psm1
│   ├── WinTuner.Authentication.psm1
│   ├── WinTuner.Connection.psm1
│   ├── WinTuner.Core.psm1
│   ├── WinTuner.DiscoveryDeployment.psm1
│   ├── WinTuner.DiscoveryScan.psm1
│   ├── WinTuner.Intune.psm1
│   ├── WinTuner.InstallationStatus.psm1
│   ├── WinTuner.Logging.psm1
│   ├── WinTuner.PackageBuild.psm1
│   ├── WinTuner.PackageUpload.psm1
│   ├── WinTuner.Settings.psm1
│   ├── WinTuner.SupersededRemoval.psm1
│   ├── WinTuner.TenantProfiles.psm1
│   ├── WinTuner.UpdateScan.psm1
│   └── WinTuner.Winget.psm1
├── Workers/
│   └── WinTuner.DiscoveryWorker.ps1
├── Tests/
├── README.md
├── CHANGELOG.md
└── LICENSE
```

### Main components

**`WinTuner_GUI.ps1`**
WinForms user interface, application orchestration, authentication workflow, packaging controls and update handling.

**`WinTuner.AppUpdate.psm1`**
Testable background package-build, exact artifact validation and tenant-deployment batching for existing apps.

**`WinTuner.Authentication.psm1`**
Authentication configuration validation, Windows DPAPI protection for optional client-secret reuse, certificate checks and safe WinTuner connection-parameter construction.

**`WinTuner.Connection.psm1`**
Bounded, testable tenant-connection verification used after authentication.

**`WinTuner.Core.psm1`**
Shared core functionality.

**`WinTuner.DiscoveryDeployment.psm1`**
Background package build, exact artifact validation and tenant deployment for checked Discovery results.

**`WinTuner.DiscoveryScan.psm1`**
Testable Discovery orchestration for Graph inventory, normalization, cached WinGet matching, deduplication and cancellation.

**`WinTuner.Intune.psm1`**
Microsoft Intune and detected-app integration.

**`WinTuner.Logging.psm1`**
Logging and log-management functionality.

**`WinTuner.PackageBuild.psm1`**
Testable package creation and WinGet version fallback decisions used by the background build workflow.

**`WinTuner.PackageUpload.psm1`**
Exact artifact revalidation and tenant deployment used by the background upload workflow.

**`WinTuner.Settings.psm1`**
Persistent settings handling.

**`WinTuner.InstallationStatus.psm1`**
Read-only, tenant-bound managed-app pagination and per-app device installation summaries, with strict count validation and sanitized service errors.

**`WinTuner.SupersededRemoval.psm1`**
Background deletion batching with per-app results and safe handling of already absent apps.

**`WinTuner.TenantProfiles.psm1`**
Validated local tenant profiles, atomic profile persistence, credential-isolated configuration switching and expected/actual tenant validation.

**`WinTuner.UpdateScan.psm1`**
Testable update candidate scanning, progress and cooperative cancellation logic.

**`WinTuner.Winget.psm1`**
WinGet lookup, version and discovery functionality.

**`WinTuner.DiscoveryWorker.ps1`**
Isolated worker used for scalable WinGet discovery queries.

---

## 💻 Basic Workflow

### 1. Login

1. Open **Settings > Authentication...** when a mode other than the default interactive user sign-in is required.
2. For interactive sign-in, enter the Microsoft 365 UPN and optionally remember it. For app-only sign-in, configure the tenant, client ID and either client-secret or certificate mode.
3. Click **Login to Tenant**.
4. Complete interactive authentication. In client-secret mode, the saved DPAPI-protected secret is used automatically; if none is stored, enter it in the masked one-login prompt.

WinTuner GUI validates the selected configuration, establishes WinTuner and Microsoft Graph contexts, and verifies tenant access with bounded retries in a background runspace before enabling tenant-dependent actions. Decrypted client secrets are discarded after the connection attempt. Discovery workers reuse only the validated process-wide Graph context.
### 2. Create and deploy a WinGet application

1. Open **WinGet Apps**.
2. Search for an application. The WinGet query runs in the background so the window remains responsive.
3. Select the package after the current search finishes.
4. Optionally choose a specific version. The version list loads in the background before the selection dialog opens.
5. Select the package output folder.
6. Click **Create package**. Package creation runs in the background so the window remains responsive.
7. After a valid build, click **Upload**. The exact artifact is revalidated in the background immediately before tenant deployment.

Changing the selected version invalidates the previous Upload state. The new version must first be built or safely reused.

### 3. Scan for updates

1. Open **Updates**.
2. Click **Search Updates**. The scan runs in the background and reports the current application and progress.
3. To stop a running scan, click **Cancel Scan**. The current WinGet query finishes and partial results are discarded.
4. Review each candidate's installed and available version.
5. Filter the results if required; checked candidates remain selected when hidden by the filter.
6. Select the applications to update.
7. Review the candidate count and checked count.
8. Review the deployment preview for the checked or all-candidates operation. It shows versions, tenant, assignment intents, target group IDs (including exclusions and filters), and the planned Available-assignment AutoUpdate setting.
9. Click **Start updates**, or **Cancel** to leave Intune unchanged. The preview only reads Intune data; package creation starts after approval.

Update actions remain disabled until their required candidates or checked selections exist. Logout is disabled during scans and deployments. Both update actions use the current verified scan result, then build, validate, and deploy each app in an isolated background runspace. When an existing Intune app is superseded, WinTuner automatically enables **AutoUpdate superseded apps** on its copied **Available** assignments; Required, Uninstall, and other assignment intents are not changed. Successful apps are removed from the list while failed apps remain available for retry. The candidate summary keeps the latest batch result visible, including successful and failed counts.

Before each upload, the existing Intune version and assignment settings are checked again. A changed assignment or a built version that differs from the approved preview blocks that app's upload and requires a new review. This includes automatic previous-version package fallback.

In development version 0.10.29, AutoUpdate configuration handles Available assignments independently, including **All users** and **All devices**. One failed assignment no longer prevents processing later assignments. Changed settings are read back before reporting success; unconfirmed settings appear as warnings in the update summary and must be checked in Intune. A warning does not undo a successful upload or automatically repeat deployment. Assignment targets, filters and Required/Uninstall intents are not changed.

From version 0.10.25, transient HTTP 408, 429, 500, 502, 503 and 504 errors and timeout exceptions during package creation or direct delegated Graph requests have at most three attempts with a total retry-wait budget of 120 seconds. `Retry-After` is honored when available; otherwise increasing delays are used. Update package retries show their wait and attempt in the status/log. Complete app deployments are never automatically repeated. Authentication failures, hash mismatches and missing resources retain their existing handling. The Graph SDK keeps its own retry handling for app-only requests.

From version 0.10.28, HTTP 429 without a usable `Retry-After` uses 15 and 30 seconds of backoff; other transient failures keep the 3 and 5 second fallback. A valid `Retry-After` takes precedence, including shorter delays. A server delay exceeding the remaining retry-wait budget stops the operation instead of retrying early. Background update retry messages appear once and include the HTTP status when known. These waits reduce immediate repeated requests but cannot guarantee that an external service will lift its rate limit before the final attempt.

In development version 0.10.29, HTTP 404 package-build failures show the package ID/version and missing-resource guidance. A package can still appear in the WinGet catalog while its manifest or installer is unavailable. Check the source and refresh package metadata before retrying; a 404 alone does not identify which resource failed. Failed builds are not uploaded, and installer integrity checks remain mandatory.

Open **Settings > Update history...** while signed in to view the latest 500 completed app-update results for the current tenant and export the displayed rows to CSV. History is stored locally under `%LOCALAPPDATA%\WinTuner\UpdateHistory\<tenant-id>` and retained across GUI restarts and cache clearing. It contains timestamps, package/version identifiers, outcome and reason code; raw service errors and authentication material are excluded. It is a local operational record, not a server audit log. An interrupted app may have no final history entry; earlier completed items remain recorded. CSV exports neutralize leading spreadsheet formulas in text values.

#### Import package lists (development 0.10.29)

Open **WinGet Apps > Import package list...** after choosing the package folder. Select **Package only** or **Package and upload to Intune**, then load a TXT file with one ID or app name per line, or a CSV file with a `PackageId` column (IDs or names). Comma and semicolon CSV delimiters are supported. Example TXT content:

```text
7zip.7zip
Notepad++.Notepad++
Microsoft.PowerToys
```

The limit is 500 input rows and 1 MB per file. Blank TXT lines and lines beginning with `#` are ignored; duplicate IDs are merged without regard to case. Plus signs in IDs such as `Notepad++.Notepad++` are supported. Resolved apps can be checked individually; unresolved entries cannot be selected. **Start selected** processes only checked apps. The preview fixes the exact versions and normalized package folder. Switching between packaging and packaging with upload preserves the list, versions, results and checkboxes.

Imported names such as `FileZilla` trigger a WinGet search and add matching exact packages unchecked for your explicit selection. Unavailable names remain unresolved. Search results may include tag matches or alternatives; check the displayed name and ID. You can also search by app name or package ID directly in the dialog, without importing a file. A separate **Search results** list shows up to 100 matches with names, exact IDs and versions. Click one result to add only that app to the package list, checked for processing. Each search replaces the search results while preserving the package list, reviewed versions, results and checkboxes. Clicking an existing package does not add a duplicate. Use **Check all** / **Uncheck all** for the package list, which is limited to 500 apps.

**Package only** works without tenant sign-in. To upload, sign in before opening the dialog and check the displayed tenant. Uploads create new Intune apps without assignments. Existing tenant apps are not automatically superseded by this import. Every package is validated against its exact metadata/version/file; existing local artifacts are reused only after that validation. Hash mismatches and unexpected built versions block upload. The upload helper performs the final artifact validation again.

Operations run in a background runspace with per-package results. A failed package does not stop later packages. **Cancel after current** stops before the next package; cancellation during packaging also prevents the pending upload. An already running upload finishes before the dialog closes. Completed uploads are not automatically replayed. Successful apps are unchecked automatically; failed or unprocessed apps remain checked for an explicit retry. To upload previously packaged apps, switch the mode, check the desired rows again and start the selection.

#### Package operation interfaces (development 0.10.29)

Package building, artifact validation and deployment in app updates, Discovery deployment and individual uploads use fixed private functions. These workflow entry points no longer accept `BuildPackage`, `ValidateArtifact` or `DeployPackage` ScriptBlocks. Automated tests substitute those functions with mocks; GUI/package data is passed as arguments. This narrows those interfaces and removes the flagged callback pattern, but does not replace source-integrity checks or constitute a full security audit.

#### WinTuner module updates (development 0.10.29)

Each GUI startup checks the latest stable **WinTuner PowerShell module** in the public PowerShell Gallery before importing it. A missing or newer version is installed for the current Windows user using an exact version; existing versions are retained and newer local versions are not downgraded. Prerelease versions are not requested, repository trust is not changed, and publisher checks are not bypassed. The startup check is separate from the GUI's GitHub update check and the optional app-update scan after login.

If the Gallery cannot be queried, an installed module can be used with an explicit warning that its freshness could not be verified. A failed installation of a known newer version, a failed import, or no installed module while offline stops startup with an error. Start the GUI in a fresh PowerShell 7 process so an older loaded assembly cannot be mixed with a newer module.

#### Installation status (development 0.10.29)

After an upload or update, open **Settings > Installation status...** while signed in and idle. The viewer loads WinTuner/WingetIntune-managed Win32 apps through the verified Graph session, including multiple pages. Choose the exact app by name, version and Intune app ID. **Reload apps** reads the current inventory after an upload/replacement; **Refresh selected status** reads only the selected app report. The first app is queried once after loading the list; there is no continuous polling or automatic report scan for every app. Superseded versions may still appear in the inventory, so select the intended version/ID.

The viewer shows **Installed**, **Pending installation**, **Failed**, **Not installed** and **Not applicable** device counts separately, together with the local retrieval time. These are Intune report values, not predictions from assignments. Upload completion does not confirm device installation, and newly uploaded apps may have no report yet. A complete report containing zeros is displayed as zero with a reporting-delay notice; missing/malformed reports and access/service errors display no counts. Changing apps or starting a new query clears the previous counts and timestamp.

Reads run in a background runspace, verify the tenant before and after requests, and discard results if the GUI session changes. Closing the viewer cancels an active read asynchronously before disposing it. The viewer creates no assignments, starts no deployments and stores no report files. Existing upload/update results are unaffected by report availability.

The viewer uses **getAppStatusOverviewReport**, the replacement for the old installSummary navigation property described in [Microsoft's reporting migration notice](https://techcommunity.microsoft.com/blog/intunecustomersuccess/support-tip-retrieving-intune-apps-reporting-data-from-microsoft-graph-beta-api/3851578). This report uses a **POST to retrieve data**, with an exact ApplicationId filter; it does not change apps or assignments. The dedicated helper accepts only that report action, while general delegated Graph requests remain limited to GET/PATCH. The returned UTF-8 report is mapped by schema column names, including Int64 counts, and its ApplicationId must match the selected app. No new sign-in scopes are requested automatically; access errors are shown explicitly for permission/role review.

Report failures show their actual HTTP status/category instead of assuming a tenant switch. Logs include only the request stage, HTTP number, fixed category, framework exception type and allowlisted Graph error code. Raw error bodies, tokens and URLs are excluded. Refresh is briefly disabled between reads (three seconds after errors, thirty after HTTP 429), and repeated identical failures are logged at most once per thirty seconds per view/app until a successful report resets the failure state.

#### Update rules (since version 0.10.26)

In **Updates**, highlight a result and click **Update rule for selected app...**. Rules apply to the package ID within the signed-in tenant and survive Intune app replacement, GUI restarts and cache clearing.

- **Exclude from Update All** skips that package in bulk updates. A deliberately checked individual update remains possible and its preview shows the exclusion.
- **Pin exact version** uses only that target for both update actions. **Hold installed version** pins the current version and blocks upgrades. No downgrade is initiated. A newer pinned target must exist in WinGet; the preview shows the pinned target rather than silently using the latest release.
- Add an optional reason and local expiry date/time. An unchecked expiry has no time limit. Expired rules are ignored; eligibility refreshes within 30 seconds while idle and is evaluated again at operation time.
- **Remove rule** restores normal behavior. A pin blocks Check All/update eligibility when its target is the installed version or is not newer. Held packages remain visible in scan results.

The worker reads current rules before preview and again before upload. A changed pin, exclusion or expired pin that changes the approved target blocks that update for a new preview. The preview lists skipped packages. Rules only control the **Updates** workflow; they are local preferences, not Intune-enforced policies, and do not restrict manual package uploads or Discovery deployment.

Rules are saved separately from credentials under `%APPDATA%\WinTunerGUI\UpdateRules\<tenant-id>.json`. An unreadable or invalid rule document blocks updates until repaired, so saved restrictions are not silently ignored. No additional Graph permissions are needed.

### 4. Find superseded Intune applications

1. Open **Updates**.
2. Click **Search Superseded Apps**. The tenant query runs in the background so the window remains responsive.
3. Select one result for individual deletion, or review the full result list before using **Delete all Superseded Apps**.

Deletion actions remain disabled until the current tenant search returns valid results. Individual and bulk deletion run in a background runspace against that displayed result set. Successful or already absent apps are removed from the list, while failures remain available for retry.

### 5. Discover Intune applications

1. Open **Discovered Apps**.
2. Optionally enable **Force fresh Graph data** to bypass the detected-app cache, then start Discovery. Graph retrieval, normalization and WinGet matching run in the background; use **Cancel Scan** to stop safely.
3. Intune detected applications are collected.
4. Search terms are generated and matched against WinGet.
5. Review the matched packages and their displayed match confidence.
6. Select applications for packaging and background deployment.

Deployment remains disabled until at least one result is checked. Filtering and sorting preserve the checked objects. Each selected app is built, exactly validated and deployed outside the UI thread. Successful apps leave the candidate list; failed apps remain available for retry. Canceled or failed scans discard partial results, and logging out clears the current tenant's Discovery results.

The Discovery header, status, and log summary indicate whether Graph data was fresh or cached. Cached results include their age so the operator can decide whether to force a fresh request. The status also reports how many WinGet discovery queries came from cache.

---

## ⚙️ Configuration

Settings are stored in:

```text
%APPDATA%\WinTunerGUI\settings.json
```

Typical settings include the package path, automatic update checking, remembered users, WinGet overrides, and Entra authentication configuration. If secure client-secret storage is selected, the settings file contains only a Windows DPAPI CurrentUser-protected value. It can be decrypted only by the same Windows user on the same computer; plaintext secrets are never written to the settings file.

### Tenant profiles (since 0.10.27)

Open **Settings > Tenant profiles...** to save the current authentication configuration under a customer name. Enter the customer's expected **directory/tenant GUID**; when signed in, the verified tenant ID is filled in and cannot be changed in the save dialog. Profiles explicitly retain the interactive username, authentication mode, application/certificate identifiers and default package folder, independently of Remember me. Saving a profile does not switch the current session. Use **Use selected** after logout to activate it; profiles are also restored after restarting the GUI.

Switching requires logout and idle operations. The previous identity and protected secret are cleared before applying another profile. The header shows the profile, authentication mode and expected tenant before login, and the verified actual tenant after login. The selected tenant GUID is checked in the login worker before Intune inventory reads; a mismatch blocks the session. A deleted or damaged selected profile blocks login until another profile or **Manual configuration** is explicitly chosen. Manual configuration clears the previous authentication identity; editing **Authentication...** also detaches the selected profile and returns to manual mode. To change a saved configuration, save it under a new name and delete the old profile when no longer needed.

In development 0.10.29, **Manual sign-in** and **Tenant profiles...** are also available directly below the username while signed out. An interactive profile no longer locks the username: typing or choosing another recent account visibly selects manual sign-in, clears the previous tenant/application credential configuration and keeps the entered text. The saved profile itself remains unchanged and can be selected again. Programmatic profile restoration does not trigger this change. A hint explains the behavior before editing; connected sessions and active operations block sign-in changes. If saving the manual configuration fails, login is blocked and the existing profile remains selected.

Profiles are stored separately in `%APPDATA%\WinTunerGUI\TenantProfiles.json`, using validated, serialized atomic writes. They contain no tokens, plaintext secrets or certificate private keys. The optional checkbox copies an **already DPAPI-protected** client secret into that profile for reuse by the same Windows user on the same computer; leaving it unchecked prompts for the secret at login. Profile deletion removes that profile's protected secret copy; it does not revoke the credential in Entra or remove copies in other profiles/settings. These files are local configuration, not a portable credential vault. Clear All Caches does not delete profiles.

Cache data is stored separately under the current user's local application data directory:

```text
%LOCALAPPDATA%\WinTuner_VersionCache.json
%LOCALAPPDATA%\WinTuner_DiscoveryCache.json
%LOCALAPPDATA%\WinTuner_DetectedAppsCache.json
```

Use **Clear All Caches** in Settings when a completely fresh lookup is required.

---

## 📝 Logging

The primary GUI log is written to:

```text
%LOCALAPPDATA%\WinTuner_GUI.log
```

The application records information about:

- Authentication
- Package creation
- Package reuse
- Deployments
- Update scans
- Discovery summaries
- Cache usage
- Warnings and errors
- Self-update activity

Log rotation prevents the active log from growing indefinitely.

---

## ✅ Recommended Pre-Flight Checks

Confirm PowerShell 7:

```powershell
$PSVersionTable.PSVersion
```

Check the WinTuner module:

```powershell
Get-Module -ListAvailable -Name WinTuner
```

Check Microsoft Graph connectivity:

```powershell
Test-NetConnection graph.microsoft.com -Port 443
```

Check WinGet:

```powershell
winget --version
```

---

## 📸 Screenshots

### WinGet Apps

<img width="946" height="843" alt="image" src="https://github.com/user-attachments/assets/5472167b-a669-4127-8d2f-744e7d54a352" />

### Updates

<img width="946" height="843" alt="image" src="https://github.com/user-attachments/assets/152d089b-ca6b-4c8b-9c6f-afff1f442f8a" />

### Discovered Apps

<img width="946" height="843" alt="image" src="https://github.com/user-attachments/assets/702db6b7-0f8f-4ff8-98e0-752213baa21b" />

### Settings

<img width="946" height="843" alt="image" src="https://github.com/user-attachments/assets/924f05c8-dfaa-4e59-93df-a33ed18f7b59" />

---

## 🔧 Troubleshooting

### PowerShell version error

Run WinTuner GUI with `pwsh.exe`, not Windows PowerShell 5.1:

```powershell
pwsh.exe -File .\WinTuner_GUI.ps1
```

### WinTuner module not found

The application attempts installation automatically.

Manual installation:

```powershell
Install-Module -Name WinTuner -Scope CurrentUser
```

### Login fails

Verify Microsoft Intune permissions, Microsoft Graph connectivity and interactive authentication.

Then review:

```text
%LOCALAPPDATA%\WinTuner_GUI.log
```

### Upload remains disabled

Check that:

- You are logged in
- A package is selected
- The selected version has been built
- `win32LobApp.json` exists
- The `.intunewin` referenced by the metadata exists

If the selected application or version changed, create or reuse the matching package again.

### Discovery is much faster on the second scan

This is expected when Graph or WinGet results can be served from cache.

Enable **Force fresh Graph data** before scanning to bypass only the detected-app cache. Use **Clear All Caches** when the WinGet caches must also be cleared.

### Development checkout reports missing files

A Git checkout intentionally does not download release dependencies over development files.

Restore the missing repository files before starting the GUI again.

---

## 🧪 Development

Active development is performed on the **`Test`** branch.

The **`main`** branch is kept stable.

```text
Test
  ↓
Pull Request
  ↓
main
```

Changes should be tested on `Test` before being merged into `main`.

Run the complete local syntax and Pester suite with:

    pwsh.exe -NoProfile -File ./Tests/Run-Tests.ps1

For an interactive, read-only tenant check, use:

    pwsh.exe -NoProfile -File ./Tests/Run-TenantE2E.ps1 -UserPrincipalName admin@contoso.com

Add `-ForceFreshDiscovery` to validate one uncached detected-app request. Use the two-pass cache check before a release:

    pwsh.exe -NoProfile -File ./Tests/Run-TenantE2E.ps1 -UserPrincipalName admin@contoso.com -ValidateDiscoveryCache

For an app-only client-secret check, keep the secret out of the process command line and invoke the runner in the current PowerShell session:

    $secret = Read-Host 'Client secret' -AsSecureString
    & ./Tests/Run-TenantE2E.ps1 -AuthenticationMode ClientSecret -TenantId '<tenant-id>' -ClientId '<application-id>' -ClientSecret $secret -ValidateDiscoveryCache

For certificate authentication, use:

    pwsh.exe -NoProfile -File ./Tests/Run-TenantE2E.ps1 -AuthenticationMode Certificate -TenantId '<tenant-id>' -ClientId '<application-id>' -CertificateThumbprint '<thumbprint>' -ValidateDiscoveryCache

The app-only runner clears only WinTuner's dedicated client-credential token cache, then checks both required Microsoft Graph Application permissions before reading tenant inventory. The cache check first requests fresh Graph data, then verifies that an immediate second request uses the persistent detected-app cache and returns the same application count. Every mode reads managed and detected application inventories, performs no tenant writes, and disconnects both sessions when finished.

A development checkout intentionally uses its local dependency files and is therefore not a substitute for testing the standalone release bootstrap.

---

## 📝 Changelog

See [CHANGELOG.md](CHANGELOG.md) for the complete version history.

Current stable release: **v0.10.28**.

---

## 🗺️ Planned Improvements

Potential future improvements include:

- Further Discovery and Updates UX improvements
- Expand read-only tenant end-to-end coverage as safe test-tenant scenarios become available
- Add controlled opt-in tenant write end-to-end coverage when a dedicated test application and tenant are available

---

## 🙏 Credits

WinTuner GUI is built on the **WinTuner PowerShell module** created by Stephan van Rooij.

GUI development: **Manuel Höfler**

Special thanks to Julian Hilgenberg for the initial idea, as well as the WinGet, Microsoft Graph and PowerShell communities.

---

## 📄 License

This project is licensed under the [MIT License](LICENSE).

---

## 🤝 Contributing

Contributions are welcome.

Use a development branch and submit a pull request instead of committing experimental changes directly to `main`.

---

## 📞 Support

Use the repository **Issues** area for bugs and feature requests.

When reporting an issue, include relevant WinTuner GUI log entries whenever possible.

---

<div align="center">
  <strong>Made with ❤️ for the Intune community</strong>
  <br>
  <sub>If this tool helped you, consider giving it a ⭐!</sub>
</div>
