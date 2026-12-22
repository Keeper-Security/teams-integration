/**
 * Shared helpers for PAM workflow: update every approver's card and notify the requester.
 */
const store = require('./pamWorkflowStore');
const delivery = require('./pamDelivery');
const cards = require('../cards');
const keeperClient = require('./keeperClient');
const { createLogger } = require('./logger');

const log = createLogger('PamWorkflowNotify');

/** Request-shaped object rebuilt from a store entry (for cards). */
function reqFromEntry(flowUid, e) {
  return {
    flowUid,
    requestedBy: e.requesterEmail,
    recordUid: e.recordUid,
    recordName: e.recordName,
    reason: e.reason,
    ticket: e.ticket,
  };
}

async function updateAllCards(flowUid, card, exceptActivityId = null) {
  const e = store.get(flowUid);
  if (!e) return;
  await Promise.all(
    e.approverMessages
      .filter((m) => !exceptActivityId || m.activityId !== exceptActivityId)
      .map((m) => delivery.updateCard(m, card))
  );
}

async function notifyRequester(flowUid, { approved, reason = null, outsideTeams = false }) {
  const e = store.get(flowUid);
  if (!e || e.requesterNotified || !e.requesterEmail) return false;
  const wf = await keeperClient.getPamWorkflowConfig(e.recordUid);
  const card = cards.buildPamWorkflowRequesterCard({ req: reqFromEntry(flowUid, e), approved, wf, reason, outsideTeams });
  const sent = await delivery.sendCard(e.requesterEmail, card);
  if (!sent) {
    log.info('Requester not reachable in Teams; no DM sent', { flowUid });
    return false;
  }
  store.upsert(flowUid, { requesterNotified: true });
  return true;
}

module.exports = { reqFromEntry, updateAllCards, notifyRequester };
