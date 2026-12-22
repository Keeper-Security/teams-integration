# PAM Workflow – Slack App Implementation Plan

## 1. Context
This plan covers the Slack portion of the SOW item **"PAM Workflow Implementation (Slack, Teams, GChat)"**.

The workflow:
1. Users raise KeeperPAM access requests **in the Keeper Vault**, as they do today. Raising requests from Slack is **out of scope for this phase** (see section 6).
2. A background poller fetches pending requests from Commander on a configurable interval.
3. The poller sends a **DM to each approver configured on the record's PAM workflow**.
4. An approver approves or denies from the DM.
5. The decision goes to Commander, and the requester gets a DM with the result.

Keeper owns all approval logic and policy. The Slack app only relays notifications and decisions.

The whole feature is controlled by the `workflow_approval.enabled` flag (see 3.1).

```
User ── Request Access (Keeper Vault) ──► Keeper PAM Workflow
                                              │
Poller (every N sec) ── pam workflow pending ◄┘
   │
   ├─ pam workflow read <record_uid>  → approver emails (cached)
   └─► DM each approver (Approve / Deny)
            │
            ├─ Approve ──► pam workflow approve <flow_uid> ──► DM requester "Approved"
            └─ Deny    ──► pam workflow deny <flow_uid> -r  ──► DM requester "Denied (+reason)"
            (every approver's copy of the card is updated)
```

**Why requests aren't raised from Slack in this phase:** Commander runs as a service account, so a request raised from Slack would have to name the real user. Keeper's backend can't currently verify that name, so a caller could raise requests as someone else. When users raise requests in the Vault, Keeper records the real requester and nobody can impersonate anyone.

---

## 2. Commander contract

All calls go through the existing Service Mode REST client, `KeeperClient._submit_and_poll()` in `src/keeper_client.py`. Arguments are quoted with `shlex.quote`.

| Operation | Command | Status |
|---|---|---|
| List pending | `pam workflow pending --format json` | Confirmed |
| Read workflow config / approvers | `pam workflow read <record_uid>` | Confirmed; output is text (see below) |
| Approve | `pam workflow approve <flow_uid> --format json` | Confirmed |
| Deny | `pam workflow deny <flow_uid> [-r <reason>] --format json` | Confirmed |

### 2.1 `pam workflow pending --format json` (confirmed sample)
```json
{
  "requests": [
    {
      "flow_uid": "S77Nl0rzH8vxzMA_1RlSZw",
      "requested_by": "kapil@metronlabs.io",
      "record_uid": "z9bOozCU7TZBLaBqyrNOgg",
      "record_name": "PAM WORKFLOW - SLACK - MySQL Database",
      "started_on": null,
      "expires_on": null,
      "escalated": false,
      "duration": null,
      "reason": "as",
      "ticket": null
    }
  ]
}
```
- `flow_uid` is the request ID used throughout the app.
- `requested_by` is the real requester, because the request was raised in the Vault. It is mapped to a Slack user with `users_lookupByEmail`.
- The output has no approver list. Approvers come from `pam workflow read` (2.2).

### 2.2 `pam workflow read <record_uid>`: approvers and access details
```
Workflow Configuration

Record: PAM WORKFLOW - SLACK - MySQL Database
Record UID: z9bOozCU7TZBLaBqyrNOgg

Access Parameters:
  Approvals needed: 1
  Check-in/out required: Yes
  Access duration: 1 day
  Timer starts: On approval

Requirements:
  Reason required: Yes
  Ticket required: No
  MFA required: No

Approvers (1):
  1. User: bisalranjan.padhan+slackapp@metronlabs.com
```
This command's output is plain text. The parser `_parse_pam_workflow_read(text) -> dict` extracts:

| Field | Source line | Used for |
|---|---|---|
| `approvers: [email]` | `N. User: <email>` under `Approvers (N):` | Who gets the DM, and who may click Approve/Deny |
| `approvals_needed: int` | `Approvals needed:` | Requests that need several approvals (see 3.5) |
| `mfa_required` | `MFA required:` | Shown on the card |
| `access_duration`, `checkout_required`, `timer_starts` | Access Parameters | Shown on the card and in the requester's DM |

- The parser will try `--format json` first. If Commander rejects it or returns non-JSON, it falls back to parsing the text.
- Only individual approvers (`User:` lines) are supported in this phase. Any other approver line (e.g. a team) is logged and skipped.
- Results are cached per `record_uid` with a 5-minute TTL, so a 10-second poll does not re-run `read` on every cycle.

### 2.3 Notes
- **Allowlist:** `pam workflow pending`, `read`, `approve` and `deny` must be on the Commander Service Mode allowlist. Otherwise submits return HTTP 403 `command_not_allowed` (see `src/commander_errors.py`).
- **Prerequisite: the service account is an approver.** By default the Commander service account is an approver on every PAM workflow. That is why `pending` returns all requests and why `approve`/`deny` succeed (both confirmed). Admin setup must keep the service account on each record's approver list. If it is removed, that record's requests will not reach Slack.
- **Exclude the service account from DMs:** the service account's own email will appear in the `pam workflow read` approver list. It is filtered out (matched against the Commander login email) so no DM is sent to it, and it is never treated as a human approver.
- **Approver identity:** approve and deny run in Commander as the service account, so Keeper's audit log shows the service account as the approver. The Slack app enforces who may click (only Slack users whose email is in that record's approver list from `pam workflow read`) and logs the real Slack approver for each decision.
- **No approvers:** if `read` returns no approvers, the app logs a warning, sends no DMs, and retries on the next poll.

---

## 3. Implementation

### 3.1 Config and the enabled/disabled gate
Files: `src/config.py`, `src/ksm_utils.py`, `slack_config.example.yaml`

- Add `WorkflowApprovalConfig(enabled=False, polling_interval_in_sec=120)` and a `Config.workflow_approval` property, following the existing `pedm` / `device_approval` pattern.
- YAML (`slack_config.yaml` / `slack_config.example.yaml`):
  ```yaml
  workflow_approval:
    enabled: true
    polling_interval_in_sec: 10
  ```
- KSM keys: `workflow_approval_enabled` and `workflow_approval_polling_interval`, parsed the same way as the PEDM keys (from fields or the notes JSON; default interval 120).
- **When `workflow_approval.enabled: false`:**
  - **Poller:** not started, and no approver DMs are sent.
  - **Approve/Deny buttons on cards already sent:** reply with an ephemeral message and do not call Commander:
    > :no_entry: *PAM workflow approvals are disabled.* Your administrator has turned off PAM workflow approvals for this workspace. Please contact your Keeper administrator.
  - **Logging:** the disabled state is logged at startup.
- The poll interval has a minimum of 10 seconds. Lower values are raised to 10 with a warning, to protect Commander.

### 3.2 Commander client
File: `src/keeper_client.py`

New methods, all built on `_submit_and_poll`:

| Method | Returns |
|---|---|
| `get_pending_pam_workflow_requests()` | `None` on API failure, `[]` when nothing is pending. Reads `data["requests"]`. This is the same contract as `get_pending_pedm_requests`. |
| `get_pam_workflow_config(record_uid)` | Parsed `read` output (2.2), or `None` on failure. Cached with a 5-minute TTL. |
| `approve_pam_workflow_request(flow_uid)` | `{'success', 'error'?, 'already_processed'?}` |
| `deny_pam_workflow_request(flow_uid, reason=None)` | Same as approve. Adds `-r <reason>` when a reason is given. |
| `_normalize_pam_request(raw)` | A normalized dict: `flow_uid, requested_by, record_uid, record_name, reason, ticket, duration, started_on, expires_on, escalated` |

### 3.3 State store (new)
File: `src/pam_workflow_store.py`

- A JSON file at `~/.keeper/pam_workflow_state.json`. Access is guarded by a `threading.Lock`, and writes are atomic (write to a temp file, then `os.replace`).
- One entry per `flow_uid`:
  ```json
  {
    "requester_email": "user@company.com",
    "requester_slack_id": "U…",
    "record_uid": "…", "record_name": "…",
    "reason": "…", "ticket": "…",
    "status": "pending | approved | denied | resolved_elsewhere",
    "approvals_needed": 1,
    "approvals": [{"user_id": "U…", "at": "ISO-8601"}],
    "approver_messages": [{"user_id": "U…", "channel": "D…", "ts": "…"}],
    "decided_by": "U…", "decided_at": "ISO-8601",
    "requester_notified": false
  }
  ```
- API: `get`, `upsert`, `add_message`, `record_approval`, `mark_decided(flow_uid, status, by) -> bool`, `rollback_decision`, `prune(active_ids)`.
  - `mark_decided` is the final-decision guard: it returns `False` if the request was already decided.
  - `prune` removes resolved entries older than 7 days.
- Why persist it:
  1. After a restart the app must not DM approvers again for the same request.
  2. The app must still be able to update the cards it already sent.
  3. It records which Slack user made each decision. Keeper's audit log shows the service account (2.3).

  The existing PEDM and device pollers keep their state in memory only.

### 3.4 Poller
File: `src/background/pam_workflow_poller.py` (new)

- Modelled on `PEDMPoller` (`src/background/pedm_poller.py`): same daemon thread, interval (`workflow_approval.polling_interval_in_sec`), and 3-strike error handling.
- Each cycle calls `get_pending_pam_workflow_requests()`. A `None` result (Commander down) skips the cycle and does not clear state.
- **New requests** are those not in the store, or in the store with no DMs sent yet. For each one:
  1. Get approvers with `get_pam_workflow_config(record_uid)` (cached).
  2. Map `requested_by` to a Slack user with `users_lookupByEmail`, so the requester can be shown on the card and notified later. If there's no match, the card shows the email and the requester isn't notified in Slack.
  3. Look up each approver's Slack ID from their email with `users_lookupByEmail`. Results are cached.
  4. DM each approver with `post_pam_workflow_approval_dm()`.
  5. Record `(user_id, channel, ts)` in the store.
  6. If an approver's lookup or DM fails, log a warning and continue with the rest. If no approver could be reached, log an error.
- **Requests that have dropped off the pending list:**
  - If Slack already recorded the final decision, the poller only cleans up.
  - Otherwise the request was decided outside Slack (e.g. in the Keeper Vault) or cancelled. The poller updates all cards to *"Resolved outside Slack"*, notifies the requester if they haven't been notified yet, and marks the entry `resolved_elsewhere`.
- **Wiring:** in `src/app.py`, inside `KeeperSlackApp.__init__` / `start()`, behind `config.workflow_approval.enabled`, the same way the PEDM poller is wired.

### 3.5 Approver DM card
File: `src/views.py`

- `post_pam_workflow_approval_dm(client, approver_user_id, req, wf_config) -> (channel, ts)` opens the DM with `conversations_open` (like `send_dm` in `src/utils.py`) and **returns the message ts**, so the card can be updated later.
- Card layout:
  ```
  ┌──────────────────────────────────────────────┐
  │ PAM Access Request                           │
  │ Requester:  @kapil                           │
  │ Resource:   PAM WORKFLOW - SLACK - MySQL     │
  │             (z9bOozCU7TZBLaBqyrNOgg)         │
  │ Reason:     …                                │
  │ Ticket:     …                                │
  │ Access:     1 day · timer starts on approval │
  │ Approvals:  0 / 1                            │
  │ Request ID: S77Nl0rzH8vxzMA_1RlSZw           │
  │ Requested:  2026-11-10 10:15                 │
  │ [ Approve ]  [ Deny ]                        │
  └──────────────────────────────────────────────┘
  ```
- Button action IDs are `approve_pam_workflow` and `deny_pam_workflow`. The button value is just `{"flow_uid": ...}`; all other state comes from the store.
- `pam_workflow_status_blocks(original_blocks, status)` removes the action blocks and appends a status line. It reuses the logic of `update_approval_message`.

### 3.6 Approve / Deny handlers
File: `src/handlers/pam_workflow_approvals.py` (new); actions and views registered in `src/app.py`

0. **Gate:** if `workflow_approval.enabled` is false, reply with the ephemeral "disabled" message and stop.
1. **Authorize.** Get the clicker's email with `get_user_email_from_slack`. Reject with an ephemeral message if:
   - the email isn't in the record's approver list from `pam workflow read` (the list is saved in the store when the DMs are sent, so the check is fast enough for Slack's 3-second limit on opening the deny modal), or
   - the email matches `requested_by` (self-approval).
2. **Already decided.** If the request is already decided, reply with the ephemeral message *"Already approved/denied by @X"* and stop.
3. **Deny reason.** Clicking Deny opens a small modal with an optional reason (`pam_workflow_deny_modal_submit`, handled in `src/handlers/modals.py`).
4. **Commander call.** Call `approve_pam_workflow_request` or `deny_pam_workflow_request`.
   - On failure: roll back and show an error banner on the clicker's card.
   - On `already_processed`: show *"Resolved elsewhere"*.
5. **Requests that need more than one approval** (`approvals_needed` > 1):
   - Every Slack approval reaches Keeper as **the same service account**, so Slack can contribute **one** approval. The remaining approvals happen in the Keeper Vault.
   - **Deny is final** straight away.
   - **On the first Slack approve:** the approval is claimed in the store (`claim_approval`, so only one Slack approver can do this) and sent to Commander. All cards then show *"Approved by @X (1/N) · waiting for the remaining approvers in the Keeper Vault"*, without buttons.
   - **Final outcome:** when the request drops off `pending`, the poller finalizes every card and notifies the requester.
6. **Update every copy of the card** on the final decision. `chat_update` each entry in `approver_messages` to *"Approved/Denied by @X · time"*.
7. **Notify the requester by DM.**
   - Approved:
     - *"Your request for <record> has been approved. Access is available according to the applicable PAM policy (duration: 1 day)."*
     - If `Check-in/out required: Yes`, add a note that they must check out the record.
     - Include a vault deep link built with `_get_vault_deep_link`.
   - Denied: *"Your request for <record> has been denied."* Include the reason if one was given.
8. **Audit log.** Write one log line in the style of `format_approval_audit_log`, with the flow_uid, record, requester, Slack approver, decision and reason.

Register `approve_pam_workflow`, `deny_pam_workflow` and the deny modal view in `src/app.py` using the existing `ack(); handler(...)` pattern.

### 3.7 Docs
File: `README.md`

- Document the `workflow_approval` config block and KSM keys, and the enabled/disabled behaviour.
- Document the Service Mode allowlist entries (`pam workflow pending/read/approve/deny`), the service-account-as-approver prerequisite, and how approver DMs work.
- State that requests are raised in the Keeper Vault.
- Fix the stale `polling_interval` key in the README; the code reads `polling_interval_in_sec`.

---

## 4. Files touched

| File | Change |
|---|---|
| `src/config.py` | `WorkflowApprovalConfig` and the `workflow_approval` property |
| `src/ksm_utils.py` | `workflow_approval_enabled` and `workflow_approval_polling_interval` KSM keys |
| `src/keeper_client.py` | PAM workflow Commander methods, plus the `read` parser |
| `src/pam_workflow_store.py` | **New**: persisted state |
| `src/handlers/pam_workflow_approvals.py` | **New**: approve and deny handlers |
| `src/handlers/modals.py` | Deny-reason modal submit handler |
| `src/background/pam_workflow_poller.py` | **New**: poller |
| `src/views.py` | Approver DM card, deny-reason modal, status blocks, requester DMs, disabled message |
| `src/app.py` | Register actions and views; start the poller when enabled |
| `slack_config.example.yaml`, `README.md` | `workflow_approval` block and docs |

No new slash command, so `slack_manifest.yaml` doesn't change.

---

## 5. Edge cases

| Case | Handling |
|---|---|
| `workflow_approval.enabled: false` | The poller isn't started. Approve/Deny on cards already sent replies *"disabled by your administrator"*. |
| App restarts | The persisted store prevents duplicate DMs and keeps the card references. |
| Two approvers click at the same moment | Only the first final decision counts, enforced by the store lock. The other approver gets "already decided". |
| `Approvals needed` > 1 | Approvals are counted. Deny is final straight away. Approval is final when it drops off pending or reaches the count. |
| Requester is also an approver and clicks Approve on their own request | Blocked with an ephemeral message. |
| Slack user not in the approver list | Blocked with an ephemeral message. |
| Service account appears in the approver list | Filtered out. It gets no DM and is not counted as a human approver. |
| Service account removed from a record's approvers | That record's requests stop showing in `pending`. Documented as a setup prerequisite. |
| Approver email has no Slack account | Skipped and logged. Remaining approvers still get the DM. |
| Requester email has no Slack account | The card shows the email; the requester isn't notified in Slack. |
| Record has no approvers | Warning logged, no DMs sent, retried on the next cycle. |
| Request decided or cancelled in the Keeper Vault | On the next poll, cards are updated and the requester is notified. |
| `read` output format changes | The parser logs the unparsed text. No DMs are sent for that request, and an error is logged. |
| Commander returns 401/403 | `notify_commander_unauthorized_or_forbidden` is reused. |
| Commander down or times out | The poller skips the cycle and state is kept. |
| Poll interval below 10s | Raised to 10s with a warning. |

---

## 6. Open items and future phase

### Open items
1. **Service account email.** Implemented both ways: `workflow_approval.service_account_email` in config, or resolved with `whoami` at startup. Confirm that `whoami` is allowed in Service Mode and prints a `User: <email>` line.
2. **`pam workflow read --format json`.** Confirm whether JSON output is supported. It would be more reliable than parsing text.
3. **"Already processed" error text.** The exact text Commander returns when a flow has already been approved or denied, used to detect `already_processed`.
4. **Approval count.** With `Approvals needed` > 1, confirm whether a request stays in `pending` until the last approval, and whether `pending` exposes the current count.
5. **Approver attribution in Keeper.** Keeper's audit log shows the service account as the approver. If Keeper later supports "approved on behalf of", the app can pass the real approver.

### Future phase (out of scope now)
- **Raising requests from Slack** (`/keeper-request-pamworkflow`). This needs a Keeper backend change: a permission-controlled way for an integration's service account to submit a request on behalf of a user, with the requester and source recorded. Until then, users raise requests in the Keeper Vault.
- **Escalate and cancel** (`pam workflow request -e / -c`), e.g. a requester-side *Cancel request* button, or *Escalate* after a timeout.
- **Folders**, if Keeper confirms that PAM workflow supports them.

---

## 7. Verification (manual; the repo has no test suite)
Run these against a Commander Service Mode sandbox:

1. Run `python -m py_compile` on all new and changed files, then start the app with `python run_slack.py`, `workflow_approval.enabled: true` and `polling_interval_in_sec: 10`.
2. Set `enabled: false` and restart. Confirm no poller starts, and that clicking an existing card gets the "disabled" message.
3. Set `enabled: true`. As a regular user, request access to a PAM record in the Keeper Vault. Confirm with `pam workflow pending` that the request is pending.
4. Within about 10 seconds, each approver listed by `pam workflow read` should receive exactly one DM, and the service account should receive none. Restart the app and check that no DM is sent twice.
5. Click Approve as an approver. Every copy of the card should update, the requester should get an approval DM (with duration and check-out note), and Commander should show the request as approved.
6. Raise another request and deny it with a reason. The requester's DM should include the reason.
7. Click as a non-approver, and as the requester (if they're also an approver). Both should get an ephemeral rejection.
8. Approve or cancel a request directly in the Keeper Vault. On the next poll, the cards should show "Resolved outside Slack" and the requester should be notified.
9. On a record with `Approvals needed: 2`, approve once and check the 1/2 state, then approve a second time and check the final state.
