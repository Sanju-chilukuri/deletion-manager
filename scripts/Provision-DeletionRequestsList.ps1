<#
.SYNOPSIS
  Creates the single DeletionAuditLog list on the target site, if it does not already exist.

.DESCRIPTION
  Idempotent: safe to re-run. Skips creation of anything that already exists.
  Requires the PnP.PowerShell module (Install-Module PnP.PowerShell) and PowerShell 7+.

  DeletionAuditLog is the one list this solution uses: every deletion request's full record,
  from submission through both approval levels to the final outcome. Content is never hidden,
  moved or quarantined — it stays visible and untouched until an approver actually deletes it, so
  there's no separate vault list/library to provision.

  Read access is open to all users (ReadSecurity = 1) so the extension can detect a duplicate
  in-progress request on the same item regardless of who submitted it — "My deletion requests"
  still only displays each user's own rows, but that's a client-side filter, not a server-enforced
  one, so ordinary users can see the full details of other people's requests via REST if they go
  looking.

  Ordinary users must be able to create rows but never edit or delete any (including their own) -
  only the Power Automate flow's connection (a site owner) and site admins should ever update a
  row's approval state. SharePoint's list-level WriteSecurity property does NOT reliably enforce
  this in SharePoint Online (it's effectively a no-op outside classic list forms), so this is done
  instead via an actual permission-level override scoped to just this one list: every principal
  (group or individual user) holding -OrdinaryUserRoleName site-wide on this web has that same
  role swapped for a new restricted role (view all + add items only, no edit, no delete) on this
  list specifically. Their permissions everywhere else on the site are untouched. Owners (Full
  Control) and Visitors (Read) are left as-is.

  The list is also set Hidden, so it doesn't appear in Site Contents, Quick Launch, or "New" menus
  for anyone except someone navigating to it directly (e.g. a site admin via List Settings URL).
  Hidden only affects UI chrome — it does not block REST/CSOM access, so this has no effect on the
  SPFx extension's create/read calls or on the Power Automate flow's trigger/actions.

.PARAMETER SiteUrl
  The SharePoint Online site collection URL, e.g. https://contoso.sharepoint.com/sites/DeletionPOC

.PARAMETER ClientId
  Entra ID app registration client ID to sign in with. PnP.PowerShell 2.12+ no longer ships a
  shared default app, so one is required for -Interactive sign-in. Create one ONCE per tenant with:
    Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP PowerShell Local" -Tenant <tenant>.onmicrosoft.com
  then pass the returned client ID here (or set it once via Set-PnPDefaultClientId so you never
  have to pass it again).

.PARAMETER OrdinaryUserRoleName
  The site-wide permission level ordinary (non-admin) users hold on this web, e.g. "Contribute
  Without Delete". Any group or individual user holding this role gets it swapped, on this list
  only, for a new restricted role that can view all requests and add new ones but never edit or
  delete any row.

.EXAMPLE
  ./Provision-DeletionRequestsList.ps1 -SiteUrl https://zkny4.sharepoint.com/sites/DeletionManagementPOC -ClientId <guid>
#>
param(
  [Parameter(Mandatory = $true)]
  [string]$SiteUrl,

  [string]$ClientId,

  [string]$OrdinaryUserRoleName = 'Contribute Without Delete'
)

$ErrorActionPreference = 'Stop'

if ($ClientId) {
  Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId
} else {
  Connect-PnPOnline -Url $SiteUrl -Interactive
}

$listTitle = 'DeletionAuditLog'

$list = Get-PnPList -Identity $listTitle -ErrorAction SilentlyContinue
if (-not $list) {
  Write-Host "Creating list '$listTitle'..."
  $list = New-PnPList -Title $listTitle -Template GenericList -OnQuickLaunch:$false
  Set-PnPList -Identity $listTitle -Description 'Deletion requests: submission through both approval levels to the final outcome.' | Out-Null
} else {
  Write-Host "List '$listTitle' already exists, checking columns..."
}

function Add-FieldIfMissing {
  param([string]$InternalName, [scriptblock]$Create)
  if (-not (Get-PnPField -List $listTitle -Identity $InternalName -ErrorAction SilentlyContinue)) {
    Write-Host "  Adding field $InternalName"
    & $Create
  }
}

Add-FieldIfMissing 'RequestId'        { Add-PnPField -List $listTitle -InternalName 'RequestId' -DisplayName 'Request ID' -Type Text }
# Note: "ContentType" is a reserved SharePoint built-in field name, so this request-specific
# field is named DMContentType to avoid silently colliding with it.
Add-FieldIfMissing 'DMContentType'    { Add-PnPField -List $listTitle -InternalName 'DMContentType' -DisplayName 'Content Type' -Type Text }
Add-FieldIfMissing 'SourceSiteUrl'    { Add-PnPField -List $listTitle -InternalName 'SourceSiteUrl' -DisplayName 'Source Site Url' -Type Text }
Add-FieldIfMissing 'SourceWebId'      { Add-PnPField -List $listTitle -InternalName 'SourceWebId' -DisplayName 'Source Web Id' -Type Text }
Add-FieldIfMissing 'SourceListId'     { Add-PnPField -List $listTitle -InternalName 'SourceListId' -DisplayName 'Source List Id' -Type Text }
Add-FieldIfMissing 'SourceItemId'     { Add-PnPField -List $listTitle -InternalName 'SourceItemId' -DisplayName 'Source Item Id' -Type Number }
Add-FieldIfMissing 'SourceUniqueId'   { Add-PnPField -List $listTitle -InternalName 'SourceUniqueId' -DisplayName 'Source Unique Id' -Type Text }
Add-FieldIfMissing 'OriginalPath'     { Add-PnPField -List $listTitle -InternalName 'OriginalPath' -DisplayName 'Original Path' -Type Note }
Add-FieldIfMissing 'LibraryUrl'       { Add-PnPField -List $listTitle -InternalName 'LibraryUrl' -DisplayName 'Library Url' -Type Text }
Add-FieldIfMissing 'DeletionReason'   { Add-PnPField -List $listTitle -InternalName 'DeletionReason' -DisplayName 'Deletion Reason' -Type Note }
Add-FieldIfMissing 'RequestedByEmail' { Add-PnPField -List $listTitle -InternalName 'RequestedByEmail' -DisplayName 'Requested By Email' -Type Text }
Add-FieldIfMissing 'Level1ApproverEmail' { Add-PnPField -List $listTitle -InternalName 'Level1ApproverEmail' -DisplayName 'Level 1 Approver Email' -Type Text }
Add-FieldIfMissing 'Level2ApproverEmail' { Add-PnPField -List $listTitle -InternalName 'Level2ApproverEmail' -DisplayName 'Level 2 Approver Email' -Type Text }
Add-FieldIfMissing 'SubmittedAt'      { Add-PnPField -List $listTitle -InternalName 'SubmittedAt' -DisplayName 'Submitted At' -Type DateTime }

Add-FieldIfMissing 'Level1Status' {
  Add-PnPFieldFromXml -List $listTitle -FieldXml (
    "<Field Type='Choice' DisplayName='Level 1 Status' Name='Level1Status' Format='Dropdown'>" +
    "<Default>Pending</Default><CHOICES><CHOICE>Pending</CHOICE><CHOICE>Approved</CHOICE><CHOICE>Declined</CHOICE></CHOICES></Field>"
  )
}
Add-FieldIfMissing 'Level2Status' {
  Add-PnPFieldFromXml -List $listTitle -FieldXml (
    "<Field Type='Choice' DisplayName='Level 2 Status' Name='Level2Status' Format='Dropdown'>" +
    "<Default>Pending</Default><CHOICES><CHOICE>Pending</CHOICE><CHOICE>Approved</CHOICE><CHOICE>Declined</CHOICE></CHOICES></Field>"
  )
}
Add-FieldIfMissing 'Level1Comment' { Add-PnPField -List $listTitle -InternalName 'Level1Comment' -DisplayName 'Level 1 Comment' -Type Note }
Add-FieldIfMissing 'Level2Comment' { Add-PnPField -List $listTitle -InternalName 'Level2Comment' -DisplayName 'Level 2 Comment' -Type Note }

Add-FieldIfMissing 'WorkflowStatus' {
  $choices = @('PendingLevel1', 'PendingLevel2', 'Rejected', 'Deleted', 'DeletionFailed')
  Add-PnPFieldFromXml -List $listTitle -FieldXml (
    "<Field Type='Choice' DisplayName='Workflow Status' Name='WorkflowStatus' Format='Dropdown'>" +
    "<Default>PendingLevel1</Default><CHOICES>" +
    (($choices | ForEach-Object { "<CHOICE>$_</CHOICE>" }) -join '') +
    "</CHOICES></Field>"
  )
}

Write-Host "Adding all columns to the default view..."
# Add-PnPField only adds a field to the list's schema, not to any view - without this, every
# column above stays hidden from the default "All Items" view even though it exists on the list.
$fieldNames = @(
  'RequestId', 'DMContentType', 'SourceSiteUrl', 'SourceWebId', 'SourceListId', 'SourceItemId',
  'SourceUniqueId', 'OriginalPath', 'LibraryUrl', 'DeletionReason', 'RequestedByEmail',
  'WorkflowStatus', 'Level1ApproverEmail', 'Level1Status', 'Level1Comment', 'Level2ApproverEmail',
  'Level2Status', 'Level2Comment', 'SubmittedAt'
)
$defaultView = Get-PnPView -List $listTitle | Where-Object { $_.DefaultView }
if ($defaultView) {
  # Set-PnPView -Fields replaces the view's entire field list, so start from what's already
  # there and only append the ones that are missing (there's no "add one field" cmdlet).
  $existingFields = @($defaultView.ViewFields)
  $missingFields = $fieldNames | Where-Object { $existingFields -notcontains $_ }
  if ($missingFields.Count -gt 0) {
    Set-PnPView -List $listTitle -Identity $defaultView.Title -Fields ($existingFields + $missingFields) | Out-Null
  }
}

Write-Host "Setting '$listTitle' to Read All (ReadSecurity = 1) and Hidden..."
# ReadSecurity: 1 = all users read all items, 2 = users read only items they created.
$listObj = Get-PnPList -Identity $listTitle -Includes ReadSecurity, Hidden
$listObj.ReadSecurity = 1
$listObj.Hidden = $true
$listObj.Update()
Invoke-PnPQuery

Write-Host "Restricting ordinary users ('$OrdinaryUserRoleName') on '$listTitle' to view+add only..."
# WriteSecurity cannot be relied on in SharePoint Online to block edits (it's effectively a no-op
# outside classic list forms), so this is enforced with real permission levels scoped to this one
# list instead. Owners (Full Control) and Visitors (Read) are untouched.
$restrictedRoleName = 'Submit Deletion Requests Only'
if (-not (Get-PnPRoleDefinition -Identity $restrictedRoleName -ErrorAction SilentlyContinue)) {
  Add-PnPRoleDefinition -RoleName $restrictedRoleName -Clone 'Read' -Include AddListItems `
    -Description 'Can view all deletion requests and submit new ones; cannot edit or delete any row.' | Out-Null
}

Set-PnPList -Identity $listTitle -BreakRoleInheritance -CopyRoleAssignments:$true -ClearSubscopes:$true | Out-Null

$list = Get-PnPList -Identity $listTitle
Get-PnPProperty -ClientObject $list -Property RoleAssignments | Out-Null
foreach ($ra in $list.RoleAssignments) {
  Get-PnPProperty -ClientObject $ra -Property Member, RoleDefinitionBindings | Out-Null
  $holdsOrdinaryRole = $ra.RoleDefinitionBindings | Where-Object { $_.Name -eq $OrdinaryUserRoleName }
  if (-not $holdsOrdinaryRole) {
    continue
  }

  Write-Host "  Restricting $($ra.Member.Title)..."
  if ($ra.Member.PrincipalType -eq 'SharePointGroup') {
    Set-PnPListPermission -Identity $listTitle -Group $ra.Member.Title -RemoveRole $OrdinaryUserRoleName
    Set-PnPListPermission -Identity $listTitle -Group $ra.Member.Title -AddRole $restrictedRoleName
  } else {
    Set-PnPListPermission -Identity $listTitle -User $ra.Member.LoginName -RemoveRole $OrdinaryUserRoleName
    Set-PnPListPermission -Identity $listTitle -User $ra.Member.LoginName -AddRole $restrictedRoleName
  }
}

Write-Host "Done."
Write-Host "Next steps:"
Write-Host "  1. Verify '$listTitle''s Permissions page shows ordinary users/groups on '$restrictedRoleName', not '$OrdinaryUserRoleName'."
Write-Host "  2. Confirm '$listTitle' no longer appears in Site Contents / Quick Launch for a non-admin test account."
Write-Host "  3. Build the approval flow per docs/powerautomate-approval-flow-v2.md."
