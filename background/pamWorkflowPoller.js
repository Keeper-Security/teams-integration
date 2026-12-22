/**
 * PAM Workflow Poller
 *
 * Polls Commander for pending PAM workflow requests and DMs each approver
 * configured on the record's workflow. Cards are only ever sent by DM.
 */
const keeperClient = require('../services/keeperClient');
const store = require('../services/pamWorkflowStore');
const delivery = require('../services/pamDelivery');
const notify = require('../services/pamWorkflowNotify');
const cards = require('../cards');
const { createLogger } = require('../services');
const { getConfig } = require('../config');

const log = createLogger('PamWorkflowPoller');

class PamWorkflowPoller {
  constructor(teamsApp) {
    this.teamsApp = teamsApp;
    const config = getConfig();
    this.interval = config.workflowApproval.pollingInterval;
    this.enabled = config.workflowApproval.enabled;
    this.timer = null;
    this.running = false;
    this.consecutiveErrors = 0;
    this.maxErrors = 3;
  }

  start() {
    if (!this.enabled) {
      log.info('PAM workflow approvals are disabled in config');
      return;
    }
    log.info(`PAM workflow poller starting with interval: ${this.interval}ms`);
    this.poll();
    this.timer = setInterval(() => this.poll(), this.interval);
  }

  stop() {
    if (this.timer) {
      clearInterval(this.timer);
      this.timer = null;
      log.info('PAM workflow poller stopped');
    }
  }

  async poll() {
    if (this.running) return; // never overlap cycles
    this.running = true;
    try {
      const requests = await keeperClient.getPendingPamWorkflowRequests();
      if (requests === null) {
        log.debug('PAM workflow API failed/timed out, skipping cycle');
        return;
      }

      const currentIds = new Set(requests.map((r) => r.flowUid));
      for (const req of requests) {
        await this.handlePending(req);
      }
      await this.handleDroppedOff(currentIds);
      store.prune(currentIds);
      this.consecutiveErrors = 0;
    } catch (error) {
      this.consecutiveErrors++;
      log.error(`Error during PAM workflow polling (${this.consecutiveErrors}/${this.maxErrors})`, error.message);
      if (this.consecutiveErrors >= this.maxErrors) {
        log.warn('PAM workflow polling stopped due to consecutive errors');
        this.stop();
      }
    } finally {
      this.running = false;
    }
  }

  async handlePending(req) {
    let entry = store.get(req.flowUid);
    if (entry && entry.status !== 'pending') return;

    const wf = await keeperClient.getPamWorkflowConfig(req.recordUid);
    if (!wf) {
      log.error('Could not read PAM workflow config; no DMs sent for request', { flowUid: req.flowUid, recordUid: req.recordUid });
      return;
    }
    const requester = req.requestedBy.toLowerCase();
    const approvers = wf.approvers.filter((e) => e !== requester); // requester can't self-approve
    if (approvers.length === 0) {
      log.warn('No approvers on PAM workflow; will retry next poll', { flowUid: req.flowUid, recordUid: req.recordUid });
      return;
    }

    entry = store.upsert(req.flowUid, {
      requesterEmail: requester,
      recordUid: req.recordUid,
      recordName: req.recordName,
      reason: req.reason,
      ticket: req.ticket,
      approvers: wf.approvers, // full list used for authorization
      approvalsNeeded: wf.approvalsNeeded,
    });

    const delivered = new Set(entry.approverMessages.map((m) => m.email));
    const card = cards.buildPamWorkflowApprovalCard({ req, wf, requesterLabel: req.requestedBy, progress: entry.approvals.length });
    let reached = delivered.size;

    for (const email of approvers) {
      if (delivered.has(email)) continue;
      const sent = await delivery.sendCard(email, card);
      if (sent) {
        store.addMessage(req.flowUid, { email, ...sent });
        reached++;
        log.info('PAM workflow DM sent', { flowUid: req.flowUid, approver: email });
      } else {
        log.warn('Approver unreachable in Teams (has not messaged the bot, and proactive install unavailable); skipping', { flowUid: req.flowUid, approver: email });
      }
    }
    if (reached === 0) log.error('No approver could be reached for PAM workflow request; will retry', { flowUid: req.flowUid });
  }

  /** Requests that left the pending list without a decision made through Teams. */
  async handleDroppedOff(currentIds) {
    for (const [flowUid, e] of store.all()) {
      if (e.status !== 'pending' || currentIds.has(flowUid)) continue;
      const req = notify.reqFromEntry(flowUid, e);
      // A Teams-side approval was claimed and the request left pending: treat as approved.
      const approved = e.approvals.length > 0;
      store.upsert(flowUid, { status: approved ? 'approved' : 'resolved_elsewhere', decidedAt: new Date().toISOString() });
      await notify.updateAllCards(
        flowUid,
        cards.buildPamWorkflowStatusCard({
          req,
          status: approved ? 'approved' : 'resolved_elsewhere',
          actor: approved ? e.approvals[0].by : null,
          note: approved ? 'All required approvals completed.' : 'This request was decided or cancelled in the Keeper Vault.',
        })
      );
      await notify.notifyRequester(flowUid, { approved, outsideTeams: !approved });
      log.info('PAM workflow request finalized by poller', { flowUid, approved });
    }
  }
}

module.exports = PamWorkflowPoller;
