# deletion-manager

SPFx **ListViewCommandSet** extension for the SharePoint deletion-management POC. It adds two
command-bar commands to every document library and list view, **mutually exclusive by
selection**:

- **Request deletion** — visible only when exactly one row is selected **and** the signed-in user
  does not already have `DeleteListItems` on that list. Opens a panel showing the selected item's
  details and a required reason field, then creates a record in `DeletionAuditLog` and emails the
  resolved library/list owner (Level 1 approver). It does not delete, move, or modify the selected
  content.
- **My deletion requests** — visible only when nothing is selected. Opens a panel listing the
  signed-in user's own submitted requests and their status.

Both are hidden entirely for anyone who can already delete directly (site admins, normal
Contribute users) — SharePoint's native Delete keeps working for them unchanged. Native
`ListViewCommandSet` commands also render in the per-row "..." context menu automatically (same
registration, same location as the command bar) — no separate code needed for that. Note: which
commands render directly in the bar vs. collapse into SharePoint's own "..." overflow is decided
entirely by the host's command bar (available width vs. native buttons) — SPFx has no API to
force a custom command's position or priority there.

## The approval model: email, not an in-app admin UI

Content is **never hidden, moved, or quarantined**. The flagged file/folder/list item stays
completely normal and visible to everyone from submission until the moment it's actually deleted.
There's no vault, no "To approve" panel in this extension at all — approvals happen entirely by
**clicking Approve/Decline links in the notification emails**:

1. **Submission** emails the resolved library/list owner (Level 1) with Approve/Decline links.
2. **Level 1 Approve** → advances to Level 2, emails the site owner(s) with their own
   Approve/Decline links. **Level 1 Decline** → closes the request (`Rejected`); nothing to
   restore, since nothing was ever touched.
3. **Level 2 Approve** → the content is actually deleted (recycled). **Level 2 Decline** → closes
   the request (`Rejected`).
4. The requester gets a final email either way.

The Level 1 email is sent directly by the SPFx extension (via Microsoft Graph, as the requester).
Everything from Level 1's click onward — since a link click carries no SharePoint identity — runs
in a **Power Automate flow** under an elevated connection. See
[docs/powerautomate-approval-flow.md](docs/powerautomate-approval-flow.md) for the full design to
build in the Power Automate designer (not deployable from this repo).

## Why a ListViewCommandSet (not a site-wide Application Customizer)

The original brief called for a site-wide floating button with its own search/browse UI. That was
superseded mid-build: the native list/library view already gives users search, folder navigation
and selection, so the extension only needs to hook the command bar of whatever view the user is
already in. This removed the need for `LibraryService`, `FolderService`, `ListService` and
`SearchService` abstractions from the original spec — selection comes directly from the list view
the command bar is attached to.

## SharePoint Framework version

![version](https://img.shields.io/badge/version-1.24.1-green.svg)

## Prerequisites

- Node.js 22.14+, 24.x or 26.x (SPFx 1.24.1's supported range). Verified against Node 24.22.3.
- A SharePoint Online Communication Site with:
  - `DeletionAuditLog` — **not created automatically by the extension**; run
    `scripts/Provision-DeletionRequestsList.ps1` (see below). Until it exists, the extension shows
    a "request tracking has not been configured" message instead of failing silently.
  - Three ordinary users on a custom permission level (Contribute minus `Delete Items` /
    `Delete Versions`), and one site administrator. This frontend never checks a user's role; it
    relies entirely on SharePoint's own permission enforcement.
  - A tenant admin must approve the `Mail.Send` Graph permission this package requests (see
    "SharePoint/API permissions required" below), once, after first deploying it.

## Minimal path to awesome

```bash
npm install
npm run start      # heft start --clean — serves locally, loads against a real SharePoint page
npm run build       # heft test --clean --production && heft package-solution --production
```

`npm run start` opens the local workbench proxy; to see the command bar entries you must load the
debug scripts against a real list/library page (`?debug=true&noredir=true&debugManifestsFile=...`,
or use the SPFx "Toggle Debug Scripts" bookmarklet) — ListViewCommandSet does not render in the
classic SPFx local workbench, and debug-URL loading has been observed to require site-owner-level
rights to actually bind the command (not just load its files) — test via a full deploy instead if
that's in your way.

### Deploy to the test site

1. `npm run build` to produce `sharepoint/solution/deletion-manager.sppkg`.
2. Upload the `.sppkg` to the tenant App Catalog as a **new app** (remove any previous version
   first rather than using "Replace" — in testing, an in-place replace did not reliably re-scan
   for new `webApiPermissionRequests`, even after bumping the package version; a clean
   remove-then-upload did).
3. Because `skipFeatureDeployment` is `true`, the admin can deploy it tenant-wide (or to selected
   sites) without a separate site-collection feature activation, via "make available to all
   sites" in the App Catalog, or by adding the app on the target site's **Site contents**.
4. A tenant admin approves the `Mail.Send` API permission request — SharePoint Admin Center >
   Advanced > API access. Confirm it actually appears there (or via
   `Get-SPOTenantServicePrincipalPermissionRequests` from the official
   `Microsoft.Online.SharePoint.PowerShell` module — more reliable than PnP.PowerShell's
   equivalent cmdlet, which has a known "Unknown Error" bug for this specific call) before
   assuming it's pending; if it's missing even after a fresh install, something is wrong beyond
   what this README has diagnosed so far.
5. Once the approval flow (below) exists, set its HTTP-trigger URL as the `approvalFlowBaseUrl`
   property in `sharepoint/assets/elements.xml`'s `ClientSideComponentProperties`, then rebuild
   and redeploy — until then, notification emails send without working action links.
6. Confirm "Request deletion" (1 item selected) and "My deletion requests" (nothing selected)
   appear, mutually exclusively, in the command bar of a document library and of a plain list.

## Provisioning `DeletionAuditLog`

The extension never creates this list itself. Run the idempotent provisioning script once per
site, before testing request submission:

Requires **PowerShell 7+** (`pwsh`) — PnP.PowerShell 2.12+ dropped Windows PowerShell 5.1 support.

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser   # if not already installed

# One-time per tenant: PnP.PowerShell no longer ships a shared app for -Interactive sign-in.
Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP PowerShell Local" -Tenant zkny4.onmicrosoft.com
# -> note the returned client ID (GUID)

./scripts/Provision-DeletionRequestsList.ps1 `
  -SiteUrl https://zkny4.sharepoint.com/sites/DeletionManagementPOC `
  -ClientId <guid-from-above>
```

Creates the list with `ReadSecurity = 2` ("Read items that were created by the user"), so "My
deletion requests" is backed by an actual SharePoint permission, not just a client-side filter.
Safe to re-run — it skips anything that already exists.

## `DeletionAuditLog` schema

| Internal name | Type |
| --- | --- |
| Title | Single line of text |
| RequestId | Single line of text |
| DMContentType | Single line of text ("File" / "Folder" / "ListItem") — named to avoid colliding with SharePoint's reserved built-in `ContentType` field |
| SourceSiteUrl | Single line of text |
| SourceWebId | Single line of text |
| SourceListId | Single line of text |
| SourceItemId | Number |
| SourceUniqueId | Single line of text |
| OriginalPath | Multiple lines of text |
| LibraryUrl | Single line of text — the source list/library's default view URL |
| DeletionReason | Multiple lines of text |
| RequestedByEmail | Single line of text |
| WorkflowStatus | Choice: PendingLevel1, PendingLevel2, Rejected, Deleted, DeletionFailed |
| Level1ApproverEmail | Single line of text — resolved from the source list's `Author` field |
| Level1Status | Choice: Pending, Approved, Declined |
| Level2ApproverEmail | Single line of text — resolved by the approval flow when Level 1 approves |
| Level2Status | Choice: Pending, Approved, Declined |
| SubmittedAt | Date and time |

## SharePoint/API permissions required

| Permission | Reason |
| --- | --- |
| None beyond the signed-in user's normal SharePoint Online permissions, for ordinary REST calls. | `DeletionAuditLog` reads/writes and `effectiveBasePermissions` checks (`PermissionService.ts`) run under the user's own SharePoint session. No AAD app permissions, client secrets, or app-only tokens are used for these. |
| **Microsoft Graph `Mail.Send` (delegated)** — declared in `config/package-solution.json`, needs one-time tenant admin approval after first deploy. | `EmailService.ts` sends the submission notification as `/me/sendMail`, genuinely as the requester — not a shared mailbox or app-only credential. |
| The Power Automate flow's SharePoint connection needs delete rights on every site this runs against. | The flow is the only thing that updates approval status past submission and that actually deletes content — an ordinary connection would 403 on the final step. |

## Assumptions, limitations and deferred items

- **File vs. Folder vs. ListItem detection** is a heuristic based on the `FSObjType` and
  `File_x0020_Type` row fields (see `utils/contentTargetUtils.ts`, marked with a `ponytail:`
  comment). Not validated against every list/library configuration.
- **`canDeleteDirectly` permission gating is list-level, not item-level** (`PermissionService.ts`).
  Matches how the custom permission level is assigned in this POC (uniformly per site/list).
- **The approval flow is a design doc, not working code** — see
  [docs/powerautomate-approval-flow.md](docs/powerautomate-approval-flow.md). Not built or tested
  in the Power Automate designer yet.
- **Email action links carry no per-request secret beyond the HTTP trigger's own signed URL.**
  Anyone with the exact link from a forwarded email could act on it. Acceptable for this POC; a
  production version would want a request-specific token, not just the trigger's built-in
  signature.
- **Same-site-collection assumption.** `recycle()` and the flow's REST calls don't work across
  site collection boundaries. If `SourceSiteUrl` ever differs from the flow connection's own site
  collection, this needs a Microsoft Graph `driveItem`-based approach instead — not built.
- **The App Catalog in-place "Replace" flow did not reliably register a new
  `webApiPermissionRequests` entry during testing**, even after bumping the package version;
  removing the app and uploading fresh did. Documented as an observation, not a definitively
  diagnosed platform behavior.
- Everything else under "Out of scope" in the original spec (site/user/permission provisioning,
  permanent-deletion-after-expiry automation) remains deferred, unchanged.

## Manual acceptance tests

1. Signed in as a **custom-permission test user**: with exactly 1 item selected, only "Request
   deletion" appears (command bar and row "..." menu); with 0 selected, only "My deletion
   requests" appears. With 2+ selected, neither appears.
2. Signed in as the **site administrator** (or any user with native `DeleteListItems`): neither
   command ever appears. Native Delete still works normally.
3. Submitting a request with `DeletionAuditLog` absent shows the "not configured" message, not a
   silent failure or fake success.
4. Submitting a valid request creates one item, shows a success state (button disabled while in
   flight, no duplicate submissions), and emails the resolved library owner.
5. "My deletion requests" shows only the current user's own requests (enforced by list
   permissions — test as two different custom-permission users).
6. No content is deleted, moved or modified by anything in this extension, ever — only by a click
   inside the approval flow's emails.
7. Once the approval flow is built: Level 1 Approve advances the request and emails the site
   owner; Level 1 Decline closes it (`Rejected`) with no content change. Level 2 Approve
   permanently deletes (recycled, so recoverable from the site recycle bin for testing) and emails
   the requester; Level 2 Decline closes it (`Rejected`) with no content change.
8. Re-clicking an already-processed approval link shows "already processed," not a repeat action.
9. No secrets, tokens or credentials appear in `lib/` or the packaged `.sppkg` bundle.

## Project structure

```text
src/extensions/deletionManager/
  DeletionManagerCommandSet.ts       Entry point: command visibility, mounts the React root
  DeletionManagerCommandSet.manifest.json
  components/
    DeletionManagerRoot.tsx          Owns which panel (if any) is open
    DeletionRequestPanel.tsx         Review + reason form + submit
    MyRequestsPanel.tsx              Request history list
    StatusBadge.tsx                  Icon + text status (not color-only)
  services/
    DeletionRequestService.ts        Submission + owner resolution + Level 1 notification email
    PermissionService.ts             effectiveBasePermissions check, gates command visibility
    EmailService.ts                  Microsoft Graph /me/sendMail wrapper + styled action links
  models/
    ContentTarget.ts, DeletionRequest.ts
  hooks/
    useMyRequests.ts
  utils/
    contentTargetUtils.ts            Builds a ContentTarget from a selected list view row
    pathUtils.ts, errorUtils.ts

scripts/
  Provision-DeletionRequestsList.ps1 Idempotent PnP provisioning: the single DeletionAuditLog list

docs/
  powerautomate-approval-flow.md    Design spec for the approval flow (build in Power Automate yourself)
```

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**
