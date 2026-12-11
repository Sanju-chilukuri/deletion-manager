# Power Automate approval flow (v2 — native Approvals)

This flow uses Power Automate's built-in **Approvals** connector ("Start and wait for an
approval") instead of custom HTML emails and links. It sends its own actionable email (real
buttons, no HTML needed), a Teams notification, and an Approvals-app entry automatically — for any
real person in your org, no app registration, no signed URLs. It also records the real,
authenticated identity of whoever responds, plus their optional comment.

The SPFx extension's only job is creating the row in `DeletionAuditLog`. This flow does
everything else from there: notifying approvers, waiting for their decision, updating the row,
and (on final approval) deleting the content.

## The shape of the whole flow, before you build anything

```
Trigger: When an item is created (DeletionAuditLog)
        │
        ▼
Condition: Workflow Status = PendingLevel1 ?
        │
   ┌────┴────┐
  YES         NO  (already auto-approved at submission time)
   │           │
   ▼           ▼
Level 1    Send "auto-approved"
approval   email to requester
(28-day       │
 timeout)     │
┌──┴──┬────────────┐
Approve Reject  (no response in 28 days)
 │       │              │
 │       └─ update item, email requester, STOP ──┘
 │                                          │
 └──────────────┬───────────────────────────┘
                 ▼
         Resolve site owners (only if not already set)
                 ▼
         Level 2 approval (28-day timeout)
                 │
          ┌──────┼──────┐
       Approve  Reject  (no response in 28 days)
          │        │           │
   delete content   └─ update item, email requester, STOP
   update item,
   email requester
```

Three things to notice before you build this:
- There are **two separate points** where "Level 2 approval" happens in the actual designer — one
  at the end of the **Level 1 → Approve** path, one at the end of the **Level 1 skipped (No)**
  path. Power Automate has no "merge branches back together" — each branch is its own separate
  column in the designer, so you build the Level 2 block **twice**, once in each branch. This
  doc gives you the full instructions both times, in the order you'll actually click them.
- **Reject stops everything.** Both "Level 1 → Reject" and "Level 2 → Reject" just update the item
  and send one email — don't add anything after them in that branch.
- **28-day timeout = auto-reject.** Both approval actions (Level 1, and each copy of Level 2) have
  a `P28D` timeout and a parallel "has timed out" branch that behaves exactly like a real Reject
  outcome — same `Update item` fields, same style of email, just with an auto-decline comment
  instead of a real reviewer's. Without this, an approval nobody ever responds to just waits
  until Power Automate's own 30-day flow run limit silently kills the whole run with no cleanup.

## Before you start

- Run the latest `scripts/Provision-DeletionRequestsList.ps1` — it added two columns this flow
  needs: `Level1Comment` and `Level2Comment`.
- The account you sign the flow's connections in with (SharePoint, Outlook) must be a site owner
  on `https://zkny4.sharepoint.com/sites/DeletionManagementPOC`.

## Step 1 — Create the flow and its trigger

1. [make.powerautomate.com](https://make.powerautomate.com) → **My flows** → **+ New flow** →
   **Automated cloud flow**. Name it, e.g. `DeletionAuditLog approval chain`.
2. Trigger search box → type `SharePoint` → pick **When an item is created**. Click **Create**.
3. Configure it: **Site Address** = `https://zkny4.sharepoint.com/sites/DeletionManagementPOC`,
   **List Name** = `DeletionAuditLog`.

### Why this is the only trigger — don't also add "when an item is modified"

This single run handles the entire chain — submission, Level 1 wait, Level 2 wait, final
delete — as **one continuous execution** that just pauses at each approval step. It isn't three
separate runs chained by trigger events; it's one run that takes a long time (could be hours or
days, how ever long someone takes to click Approve/Reject).

Partway through, this same run performs **"Update item"** on the row several times (recording
`Level1Status`, `Level2Status`, etc.). If you also had an "When an item is modified" trigger on
this list, each of those updates would fire a brand new run of the flow, which would eventually
update the item again, firing yet another run — an infinite loop that spams the item and never
settles. Using only "When an item is created" means exactly one run starts per request, full stop.

## Step 2 — The Condition that decides if Level 1 is needed

Add a **Condition** action (search "Condition") right after the trigger:
- Left side: dynamic content **Workflow Status** (from the trigger).
- Operator: **is equal to**.
- Right side: type `PendingLevel1` (exact spelling).

This gives you two empty columns, **Yes** and **No**, side by side in the designer. Everything
below happens **inside one of those two columns** — follow "Path A" for Yes, "Path B" for No.
Nothing goes outside/after the Condition shape itself.

---

## Path A — Yes branch (Level 1 approval runs)

Build all of this inside the **Yes** column.

### A1. Start and wait for an approval (Level 1)

1. Add **Start and wait for an approval** (under the Approvals connector).
2. **Approval type**: `Approve/Reject - First to respond`.
3. **Title**: `Deletion request: "@{triggerOutputs()?['body/Title']}"`.
4. **Assigned to**: dynamic content `Level 1 Approver Email`.
5. **Details**:
   ```
   Type: @{triggerOutputs()?['body/DMContentType']}
   Requested by: @{triggerOutputs()?['body/RequestedByEmail']}
   Reason: @{triggerOutputs()?['body/DeletionReason']}

   Approving forwards this to the site admin for final approval. Declining rejects the request
   entirely — nothing has been touched or deleted yet.
   ```
   (The approver's optional comment is captured automatically — no extra setup.)
6. Open this action's **Settings** (click the **...** on the action → **Settings**) and set
   **Timeout** to `P28D` (ISO 8601 duration = 28 days). Without this, an approval nobody ever
   responds to just waits forever until Power Automate's platform-wide 30-day flow run limit
   kills the whole run with no cleanup — `WorkflowStatus` would stay stuck at `PendingLevel1`
   forever with no rejection, no comment, nothing.

### A1b. Auto-reject branch if Level 1 times out

Click the small **+** directly below A1 (not below the Condition in A2) → **Add a parallel
branch**. On the first action you add in this new branch, click **...** → **Configure run
after** and tick **only** "has timed out" (untick "is successful" if it's ticked by default).
This branch now runs exclusively when 28 days pass with zero response — it runs instead of A2,
never alongside it.

In this branch:
1. **Update item**: `Level1Status` = `Declined`,
   `Level1Comment` = `Automatically declined: no response from the approver within 28 days.`,
   `WorkflowStatus` = `Rejected`.
2. **Send an email (V2)** to `RequestedByEmail`: Subject
   `Your deletion request was automatically declined (no response)`, Body
   `<p>Your deletion request for "@{triggerOutputs()?['body/Title']}" was automatically declined because the Level 1 approver did not respond within 28 days. Nothing was deleted.</p>`
3. **Stop here.** Add nothing else in this branch — same as any other Reject outcome.

### A2. Condition on the approval's outcome

Add a **Condition** right after A1: left side = dynamic content `Outcome` (from the approval
step), **is equal to**, right side = `Approve`. This gives you another Yes/No pair, nested inside
Path A's Yes column.

### A2-Yes: Level 1 → Approve

1. **Update item** (SharePoint), Id = dynamic content `ID`:
   - `Level1Status` = `Approved`
   - `Level1Comment` = `first(outputs('Start_and_wait_for_an_approval')?['body/responses'])?['comments']`
   - `WorkflowStatus` = `PendingLevel2`
2. **Send an email (V2)** to `RequestedByEmail`: Subject
   `Your deletion request was approved — forwarded to site admin`, Body
   `<p>Your deletion request for "@{triggerOutputs()?['body/Title']}" was approved and has been forwarded to the site admin for final approval.</p>`
3. **Keep adding actions right here** — go straight to "**Shared Level 2 block**" below and build
   it in this same spot (still nested inside A2-Yes).

### A2-No: Level 1 → Reject

1. **Update item**: `Level1Status` = `Declined`, `Level1Comment` = same expression as above,
   `WorkflowStatus` = `Rejected`.
2. **Send an email (V2)** to `RequestedByEmail`: Subject `Your deletion request was declined`,
   Body `<p>Your deletion request for "@{triggerOutputs()?['body/Title']}" was declined. Nothing was deleted.</p>`
3. **Stop here.** Add nothing else in this branch.

---

## Path B — No branch (Level 1 was already auto-approved at submission)

Build all of this inside the Condition's **No** column (from Step 2) — a sibling to Path A, not
inside it.

1. **Send an email (V2)** to `RequestedByEmail`: Subject
   `Your deletion request for "@{triggerOutputs()?['body/Title']}" was auto-approved at Level 1`,
   Body:
   ```html
   <p>Your deletion request for "@{triggerOutputs()?['body/Title']}" skipped Level 1 approval and has been forwarded to the site admin for final approval.</p>
   <p>Reason: @{triggerOutputs()?['body/Level1Comment']}</p>
   ```
2. **Keep adding actions right here** — go straight to "**Shared Level 2 block**" below and build
   it in this same spot. `Level2ApproverEmail` was already filled in by the extension at
   submission time for this path, so skip the "resolve owners" action (B doesn't need it — A
   does, since it hasn't been resolved yet on that path).

---

## Shared Level 2 block (build this once inside A2-Yes, and again inside Path B)

This is the same set of actions in both places — build it twice, once at the end of each branch
above.

**Only inside Path A (not Path B — B already has this from submission):**

1. **Send an HTTP request to SharePoint**: Method `GET`, Uri:
   `_api/web/associatedownergroup/users?$select=Email`.
2. **Select** action (Data Operations): **From** = that HTTP action's output array (check its raw
   shape first — it's `body('...')?['value']` or, if verbose OData, `body('...')?['d']?['results']`),
   **Map** = `item()?['Email']`.
3. **Update item**: `Level2ApproverEmail` = `join(body('Select'), '; ')`.

**In both Path A and Path B, from here on:**

4. **Start and wait for an approval**:
   - **Approval type**: `Approve/Reject - First to respond`.
   - **Title**: `Final approval needed: "@{triggerOutputs()?['body/Title']}"`.
   - **Assigned to**: dynamic content `Level 2 Approver Email`.
   - **Details**: same style as Level 1, plus "Approving **permanently deletes** this content."
   - Same as Level 1: open **Settings** on this action and set **Timeout** to `P28D`.
5. **Auto-reject branch if Level 2 times out** — click the small **+** directly below this
   approval action → **Add a parallel branch**. On its first action, **...** → **Configure run
   after** → tick only "has timed out". Build this once per copy of this block (so twice total,
   once in Path A's copy and once in Path B's copy):
   1. **Update item**: `Level2Status` = `Declined`,
      `Level2Comment` = `Automatically declined: no response from the approver(s) within 28 days.`,
      `WorkflowStatus` = `Rejected`.
   2. **Send an email (V2)** to `RequestedByEmail`: Subject
      `Your deletion request was automatically declined (no response)`, Body
      `<p>Your deletion request for "@{triggerOutputs()?['body/Title']}" was automatically declined at final (Level 2) review because nobody responded within 28 days. Nothing was deleted.</p>`
   3. **Stop here.**
6. **Condition** on `Outcome` = `Approve`:
   - **Yes (Level 2 → Approve)**:
     1. **Switch** on `DMContentType`, cases `File`/`Folder`/`ListItem`, each doing **Send an HTTP
        request to SharePoint** (`POST`) to the matching `recycle()` endpoint:
        - `File`: `_api/web/GetFileByServerRelativeUrl('@{triggerOutputs()?['body/OriginalPath']}')/recycle()`
        - `Folder`: `_api/web/GetFolderByServerRelativeUrl('@{triggerOutputs()?['body/OriginalPath']}')/recycle()`
        - `ListItem`: `_api/web/getlistbyid('@{triggerOutputs()?['body/SourceListId']}')/items(@{triggerOutputs()?['body/SourceItemId']})/recycle()`
     2. **Configure run after** the switch to split into a success path and a failure path:
        - **Success path** ("Configure run after" = "is successful" on the next actions):
          1. **Update item**: `Level2Status` = `Approved`,
             `Level2Comment` = `first(outputs('<this approval action's exact name>')?['body/responses'])?['comments']`,
             `WorkflowStatus` = `Deleted`.
          2. **Send an email (V2)** to `RequestedByEmail`:
             - **Subject**: `Your deletion request for "@{triggerOutputs()?['body/Title']}" was completed`
             - **Body**:
               ```html
               <p>Your deletion request for "@{triggerOutputs()?['body/Title']}" was approved at both levels, and the content has been permanently deleted.</p>
               <p>Reason given: @{triggerOutputs()?['body/DeletionReason']}</p>
               <p>Approver comment: @{first(outputs('<this approval action's exact name>')?['body/responses'])?['comments']}</p>
               ```
        - **Failure path** (click the small **+** below the switch → **Add a parallel branch** →
          **Configure run after** = "has failed, has timed out" on these next actions):
          1. **Update item**: `WorkflowStatus` = `DeletionFailed` (still set `Level2Comment` the
             same way as above).
          2. **Send an email (V2)** to both `Level1ApproverEmail` and `Level2ApproverEmail`
             (comma- or semicolon-separate both in the **To** field):
             - **Subject**: `Action needed: deletion failed for "@{triggerOutputs()?['body/Title']}"`
             - **Body**:
               ```html
               <p>This deletion request was approved at both levels, but the actual delete operation failed.</p>
               <p>Content: @{triggerOutputs()?['body/Title']} (@{triggerOutputs()?['body/DMContentType']})</p>
               <p>Path: @{triggerOutputs()?['body/OriginalPath']}</p>
               <p>Please check the content's current permissions/location and try the deletion again manually, or re-run the approval process.</p>
               ```
   - **No (Level 2 → Reject)**:
     1. **Update item**: `Level2Status` = `Declined`, `Level2Comment` = same expression pattern,
        `WorkflowStatus` = `Rejected`.
     2. **Send an email (V2)** to `RequestedByEmail`:
        - **Subject**: `Your deletion request for "@{triggerOutputs()?['body/Title']}" was declined`
        - **Body**:
          ```html
          <p>Your deletion request for "@{triggerOutputs()?['body/Title']}" was declined at final (Level 2) review. Nothing was deleted.</p>
          <p>Reviewer comment: @{first(outputs('<this approval action's exact name>')?['body/responses'])?['comments']}</p>
          ```

Note: since Path A and Path B each have their own **separate** "Start and wait for an approval"
action for Level 2 (you built this block twice), Power Automate will name them differently (e.g.
`Start_and_wait_for_an_approval_2` in one branch, `_3` in the other) — always check the actual
name shown in your designer for the `outputs('...')` expression, don't assume it.

## Step — Save and test

1. Click **Save**.
2. Test one path at a time:
   - Submit a request where you're **not** the author → Level 1 runs → decline it first (safest)
     → confirm `Level1Status = Declined`, `Level1Comment` filled in, `WorkflowStatus = Rejected`.
   - Submit another, approve at Level 1 → confirm the Level 2 notification goes out and
     `WorkflowStatus = PendingLevel2`.
   - Decline at Level 2 → confirm `Rejected`, nothing deleted.
   - Submit one more, approve through both levels → confirm the test content lands in the recycle
     bin and `WorkflowStatus = Deleted`.
   - Submit a request where you ARE the author (or on system-created content) → confirm it goes
     straight down Path B, `Level1Status = Approved` already set, no Level 1 approval sent.
   - To test the 28-day timeout branches without actually waiting 28 days: temporarily set the
     approval action's **Timeout** to something short (e.g. `PT2M`, 2 minutes) in a test copy of
     the flow, submit a request, and don't respond to the approval at all — confirm the
     "has timed out" branch fires instead of the normal outcome Condition, with `Level1Status`/
     `Level2Status` = `Declined`, the auto-decline comment, `WorkflowStatus = Rejected`, and the
     requester email going out. Set it back to `P28D` afterward.

## What to double check

- Dynamic content field names must match `DeletionAuditLog`'s actual internal names.
- Each approval action's exact name for `outputs('...')` expressions — don't assume, check the
  designer.
- `recycle()` only works within one site collection.
- Each "Start and wait for an approval" action's **Timeout** is set to `P28D`, and each one has a
  parallel branch configured to run only on "has timed out" — there are three approval actions
  total (Level 1, plus Level 2 built once in Path A and once in Path B), so this needs doing three
  times, easy to miss on one of the two Level 2 copies.
- Nothing here has been run against a live tenant yet — expect small fixes, especially around
  exact expression syntax.
