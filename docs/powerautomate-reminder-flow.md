# Power Automate — Daily Pending-Approval Reminder Flow

A separate, independent flow from the two approval flows in
`powerautomate-approval-flow-v2.md`. This one doesn't approve or change
anything — it only reads `DeletionAuditLog` once a day and nudges whoever's
sitting on a pending approval.

## What it does

Every day at 10:00, it:
1. Reads every row in `DeletionAuditLog` still at `PendingLevel1` or `PendingLevel2`.
2. Works out who's responsible for each row right now (`Level1ApproverEmail` for
   `PendingLevel1` rows, `Level2ApproverEmail` for `PendingLevel2` rows).
3. Groups rows by that approver, and sends **one** email per approver listing
   every item they still owe a decision on — not one email per row.

**Note on Level 2 grouping:** `Level2ApproverEmail` is already a semicolon-joined
string of every site owner (set at submission time — see
`DeletionRequestService.ts`), so all `PendingLevel2` rows normally share the
exact same approver string. That means they naturally group into a single
bucket, and the reminder email's "To" field just uses that semicolon-joined
string directly — Outlook accepts multiple addresses separated by `;` in one
"To" field, so this doesn't need splitting. If you'd rather each site owner
get their own individual reminder instead of one shared email, see the
"Optional: one email per individual Level 2 owner" variant at the bottom.

## Before you start

- Make sure the flow's connection (whichever Office 365 account owns this
  flow) has at least Read access to `DeletionAuditLog` and can send mail.
  Using the same site-owner account as the approval flows is simplest.
- This flow is a pure read + notify — it never writes to `DeletionAuditLog`,
  so it doesn't interact with the approval flows' own updates at all.

## Step 1 — Trigger: Recurrence

Add action **Recurrence** (Schedule connector):
- **Interval**: `1`
- **Frequency**: `Day`
- **At these hours**: `10`
- **At these minutes**: `0`
- **Time zone** (under "Show advanced options"): set this explicitly to your
  business time zone (e.g. `India Standard Time`) — without it, Power
  Automate defaults to UTC and the flow will fire at the wrong local time.

## Step 2 — Get items: all pending rows

Add action **Get items** (SharePoint connector):
- **Site Address**: the Deletion Management POC site.
- **List Name**: `DeletionAuditLog`.
- **Filter Query**:
  ```
  WorkflowStatus eq 'PendingLevel1' or WorkflowStatus eq 'PendingLevel2'
  ```
- Leave **Top Count** at its default unless you expect more than a couple
  hundred simultaneously-pending rows; if so, turn on **Pagination** under
  "Settings" and raise the threshold.

## Step 3 — Select: compute each row's current approver

Add action **Select** (Data Operations connector), input = the **value**
output of Get items:
- **From**: `outputs('Get_items')?['body/value']`
- **Map** (switch to "Enter key/value pairs" and add these keys):
  - `Approver` → expression:
    ```
    if(equals(item()?['WorkflowStatus']?['Value'], 'PendingLevel1'), item()?['Level1ApproverEmail'], item()?['Level2ApproverEmail'])
    ```
    `WorkflowStatus` is a Choice field, so the connector returns it as an object
    (`{"Id": 1, "Value": "PendingLevel1"}`), not a plain string — comparing
    `item()?['WorkflowStatus']` directly against `'PendingLevel1'` always
    evaluates false, silently routing every row to `Level2ApproverEmail`
    (empty for `PendingLevel1` rows, so `Approver` comes out `null`). You
    must drill into `?['Value']`.
  - `Title` → `item()?['Title']`
  - `RequestId` → `item()?['RequestId']`
  - `WorkflowStatus` → `item()?['WorkflowStatus']?['Value']` (same reason —
    without `?['Value']` this stores the raw object, which would render as
    JSON text in the reminder email's table instead of `PendingLevel1`/`PendingLevel2`)
  - `DeletionReason` → `item()?['DeletionReason']`
  - `SubmittedAt` → `item()?['SubmittedAt']`

## Step 4 — Build the list of unique approvers

1. **Initialize variable**: name `ApproverList`, type `Array`, value `[]`.
2. **Apply to each** (input = output of Select, i.e. `body('Select')`):
   - **Condition**: `contains(variables('ApproverList'), items('Apply_to_each')?['Approver'])` is equal to `false`
     - **If yes**: **Append to array variable** — Name `ApproverList`,
       Value `items('Apply_to_each')?['Approver']`
     - **If no**: do nothing (leave empty)

After this loop, `ApproverList` holds each distinct approver string exactly once.

## Step 5 — One email per approver

Add **Apply to each** over `variables('ApproverList')` (rename this loop to
something like `Apply_to_each_approver` so its dynamic content is easy to
tell apart from the Step 4 loop):

1. **Filter array**:
   - **From**: `body('Select')`
   - **Condition**: `item()?['Approver']` is equal to `items('Apply_to_each_approver')`

2. **Select** (build HTML table rows from the filtered items):
   - **From**: `body('Filter_array')`
   - **Map**: switch to text mode and enter (one line, inline CSS on every
     cell — email clients, especially Outlook desktop, strip `<style>` blocks
     and only reliably honor inline styles):
     ```
     concat('<tr><td style="padding:8px 12px;border:1px solid #e1dfdd;color:#323130;">', item()?['Title'], '</td><td style="padding:8px 12px;border:1px solid #e1dfdd;color:#323130;">', item()?['RequestId'], '</td><td style="padding:8px 12px;border:1px solid #e1dfdd;"><span style="background-color:#fff4ce;color:#8a6116;padding:2px 10px;border-radius:10px;font-size:12px;">', item()?['WorkflowStatus'], '</span></td><td style="padding:8px 12px;border:1px solid #e1dfdd;color:#323130;">', item()?['SubmittedAt'], '</td><td style="padding:8px 12px;border:1px solid #e1dfdd;color:#323130;">', item()?['DeletionReason'], '</td></tr>')
     ```

3. **Compose** (join the rows into one HTML string) — rename this action to
   `Compose_Rows` so it's easy to tell apart from the next Compose:
   - **Inputs**: `join(body('Select_HTML_Rows'), '')`

4. **Compose** (build the ENTIRE email body as one string) — rename this one
   to `Compose_Email_Body`. Typing raw HTML with an embedded `@{...}` token
   directly into the Send-email action's Body field is unreliable: Power
   Automate's rich-text editor reflows/relocates content around tables and
   dynamic content tokens every time you switch between code view and
   preview, which is exactly what shuffles a row above the header or strips
   the table. Building the whole thing as a single string here avoids that
   entirely, since the Body field will only ever hold one opaque token.
   - **Inputs** (one line, paste this exactly):
     ```
     concat('<div style="font-family:Segoe UI, Arial, sans-serif; max-width:640px; margin:0 auto;"><div style="background-color:#2b579a; color:#ffffff; padding:16px 20px;"><h2 style="margin:0; font-size:18px;">Deletion Request Reminder</h2></div><div style="background-color:#f3f2f1; padding:16px 20px; border:1px solid #e1dfdd; border-top:none;"><p style="font-size:14px; color:#323130; margin-top:0;">The following deletion request(s) are still waiting on your approval:</p><table style="width:100%; border-collapse:collapse; background-color:#ffffff; font-size:13px;" cellpadding="0" cellspacing="0"><tr style="background-color:#2b579a; color:#ffffff; text-align:left;"><th style="padding:10px 12px; border:1px solid #e1dfdd;">Content</th><th style="padding:10px 12px; border:1px solid #e1dfdd;">Request ID</th><th style="padding:10px 12px; border:1px solid #e1dfdd;">Stage</th><th style="padding:10px 12px; border:1px solid #e1dfdd;">Submitted</th><th style="padding:10px 12px; border:1px solid #e1dfdd;">Reason</th></tr>', outputs('Compose_Rows'), '</table><p style="font-size:12px; color:#605e5c; margin-bottom:0;">Please open your Outlook or Teams Approvals to respond. This is an automated reminder only — no action has been taken on your behalf.</p></div></div>')
     ```

5. **Send an email (V2)** (Office 365 Outlook connector):
   - **To**: `items('Apply_to_each_approver')`
   - **Subject**:
     ```
     Reminder: @{length(body('Filter_array'))} deletion request(s) awaiting your approval
     ```
   - **Body**: do NOT type anything here. Click inside the field, open
     **"Add dynamic content"**, and insert `Compose_Email_Body`'s **Outputs**
     from the picker so the field contains nothing but that one token. Leave
     the field in whatever mode it defaults to afterward - don't click into
     code view and re-type/reformat it, that's what breaks it.

## Step 6 — Save and test

- Save the flow, then use **Run now** / **Test** (manual trigger for testing,
  or just wait for 10:00) rather than waiting a full day between iterations.
- With at least one `PendingLevel1` and one `PendingLevel2` row in
  `DeletionAuditLog` pointing at different approvers, confirm:
  - Each approver gets exactly one email.
  - Each email lists only that approver's own pending items.
  - The table renders correctly (no raw `@{...}` text leaking into the body —
    that usually means a dynamic content reference was typed as plain text
    instead of inserted as an expression).

## What to double check

- Exact action names in `outputs('Update_item_2')`-style references change
  depending on what you actually name each action in the designer — always
  verify against your own flow's action names, not copy these literally.
- If `ApproverList` ever ends up containing an empty string (e.g. a row with
  a blank `Level1ApproverEmail`/`Level2ApproverEmail` due to bad data), that
  would try to send a reminder to nobody — the Level 1 auto-skip logic in
  `DeletionRequestService.ts` should mean no `PendingLevel1` row is ever
  missing its approver, but it's worth a sanity check against real data the
  first time this runs.

---

## Optional: one email per individual Level 2 owner

If you'd rather each site owner in `Level2ApproverEmail` get their own
reminder (instead of one shared email to all owners), replace Step 4-5 so
that the Level 2 approver string is split before grouping:

In Step 3's Select, change the `Approver` mapping so Level 2 rows get split
out: build the `Select` output per-recipient instead of per-row by adding an
extra **Apply to each** over
`split(item()?['Level2ApproverEmail'], ';')` before the main grouping loop,
trimming whitespace from each split email with `trim(...)`. This is more
plumbing for comparatively little benefit at this POC's scale — the default
(one shared email to all owners) is the simpler, recommended option.
