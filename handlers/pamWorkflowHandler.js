/**
 * PAM workflow Approve / Deny handler (Action.Execute from DM cards).
 *
 * Authorization is always derived from the identity Teams reports for the
 * clicker (AAD object id -> Graph email), never from the card's button data.
 */
const keeperClient = require('../services/keeperClient');
const graphService = require('../services/graphService');
const store = require('../services/pamWorkflowStore');
const notify = require('../services/pamWorkflowNotify');
const cards = require('../cards');
const { createLogger } = require('../services/logger');
const { getConfig } = require('../config');

const log = createLogger('PamWorkflowHandler');

const message = (text) => ({ statusCode: 200, type: 'application/vnd.microsoft.activity.message', value: text });
const cardResponse = (card) => ({ statusCode: 200, type: 'application/vnd.microsoft.card.adaptive', value: card });

async function handlePamWorkflowAction(context, data) {
  const action = data.action;
  const isApprove = action === 'approve_pam_workflow';
  const flowUid = data.flowUid;

  // 0. Gate
  if (!getConfig().workflowApproval?.enabled) {
    return cardResponse(cards.buildPamWorkflowDisabledCard());
  }
  if (!flowUid) return message('Missing request ID.');

  // 1. Authorize
  const aadId = context.activity?.from?.aadObjectId;
  const clickerEmail = ((await graphService.getUserEmail(aadId)) || '').toLowerCase();
  if (!clickerEmail) return message('Could not verify your identity. Please try again later.');

  const entry = store.get(flowUid);
  if (!entry) return message('This request is no longer available.');
  if (!entry.approvers.includes(clickerEmail)) {
    log.warn('Rejected PAM workflow action from non-approver', { flowUid, clicker: clickerEmail });
    return message('You are not an approver for this request.');
  }
  if (clickerEmail === entry.requesterEmail) {
    return message('You cannot approve or deny your own request.');
  }

  // 2. Already decided
  const clickerName = context.activity.from?.name || clickerEmail;
  if (entry.status !== 'pending') {
    return message(`Already ${entry.status.replace('_', ' ')}${entry.decidedBy ? ` by ${entry.decidedBy}` : ''}.`);
  }
  if (isApprove && entry.approvals.length > 0) {
    return message(`Already approved by ${entry.approvals[0].by}; waiting for the remaining approvers in the Keeper Vault.`);
  }

  const req = notify.reqFromEntry(flowUid, entry);
  const ownActivityId = context.activity?.replyToId || null;
  const multi = (entry.approvalsNeeded || 1) > 1;
  const reason = isApprove ? null : String(data.denyReason || '').trim() || null;

  // 3. Claim the decision locally, then call Commander
  const claimed = isApprove && multi
    ? store.claimApproval(flowUid, clickerEmail)
    : store.markDecided(flowUid, isApprove ? 'approved' : 'denied', clickerEmail);
  if (!claimed) return message('Another approver already acted on this request.');

  const result = isApprove
    ? await keeperClient.approvePamWorkflowRequest(flowUid)
    : await keeperClient.denyPamWorkflowRequest(flowUid, reason);

  if (!result.success) {
    if (isApprove && multi) store.releaseApproval(flowUid); else store.rollbackDecision(flowUid);
    if (result.already_processed) {
      store.upsert(flowUid, { status: 'resolved_elsewhere' });
      const card = cards.buildPamWorkflowStatusCard({ req, status: 'resolved_elsewhere', note: 'This request was already handled elsewhere.' });
      notify.updateAllCards(flowUid, card, ownActivityId).catch(() => {});
      return cardResponse(card);
    }
    log.error('PAM workflow Commander call failed', { flowUid, error: result.error });
    return message(`Failed to ${isApprove ? 'approve' : 'deny'}: ${result.error || 'unknown error'}`);
  }

  // 4. Audit log (Keeper's own log shows the service account)
  log.info('PAM workflow decision', {
    flowUid, record: entry.recordName, recordUid: entry.recordUid, requester: entry.requesterEmail,
    approver: clickerEmail, teamsUser: clickerName, decision: isApprove ? 'approve' : 'deny', reason: reason || undefined,
  });

  // 5. Update cards / notify
  if (isApprove && multi) {
    const card = cards.buildPamWorkflowStatusCard({
      req, status: 'waiting', actor: clickerName,
      note: `Approved by ${clickerName} (1/${entry.approvalsNeeded}). Waiting for the remaining approvers in the Keeper Vault.`,
    });
    notify.updateAllCards(flowUid, card, ownActivityId).catch((e) => log.warn('Card update failed', e.message));
    return cardResponse(card);
  }

  const card = cards.buildPamWorkflowStatusCard({
    req, status: isApprove ? 'approved' : 'denied', actor: clickerName, reason,
  });
  notify.updateAllCards(flowUid, card, ownActivityId).catch((e) => log.warn('Card update failed', e.message));
  notify.notifyRequester(flowUid, { approved: isApprove, reason }).catch((e) => log.warn('Requester notify failed', e.message));
  return cardResponse(card);
}

module.exports = { handlePamWorkflowAction };
