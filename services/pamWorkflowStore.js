/**
 * Persisted state for PAM workflow requests (one entry per flow_uid).
 * Prevents duplicate DMs after restart, keeps card references for updates and
 * records which Teams user made each decision.
 */
const path = require('path');
const { DATA_DIR, loadJson, saveJsonAtomic } = require('./jsonStore');
const { createLogger } = require('./logger');

const log = createLogger('PamWorkflowStore');
const FILE = path.join(DATA_DIR, 'pamWorkflowState.json');
const RESOLVED_TTL_MS = 7 * 24 * 60 * 60 * 1000;

const state = loadJson(FILE);

function persist() {
  try { saveJsonAtomic(FILE, state); } catch (e) { log.error('Failed to persist PAM workflow state', e.message); }
}

const get = (flowUid) => state[flowUid] || null;

function upsert(flowUid, patch) {
  state[flowUid] = {
    status: 'pending',
    approvals: [],
    approverMessages: [],
    approvers: [],
    requesterNotified: false,
    createdAt: new Date().toISOString(),
    ...(state[flowUid] || {}),
    ...patch,
  };
  persist();
  return state[flowUid];
}

function addMessage(flowUid, msg) {
  const e = state[flowUid];
  if (!e) return;
  e.approverMessages.push(msg);
  persist();
}

/**
 * Atomically claim the final decision (JS is single-threaded, so the
 * check-and-set below cannot interleave). Returns false if already decided.
 */
function markDecided(flowUid, status, by) {
  const e = state[flowUid];
  if (!e || e.status !== 'pending') return false;
  e.status = status;
  e.decidedBy = by;
  e.decidedAt = new Date().toISOString();
  persist();
  return true;
}

function rollbackDecision(flowUid) {
  const e = state[flowUid];
  if (!e) return;
  e.status = 'pending';
  delete e.decidedBy;
  delete e.decidedAt;
  persist();
}

/**
 * Claim the single Slack/Teams-side approval for multi-approval flows.
 * Returns false if someone already claimed it.
 */
function claimApproval(flowUid, by) {
  const e = state[flowUid];
  if (!e || e.status !== 'pending' || e.approvals.length > 0) return false;
  e.approvals.push({ by, at: new Date().toISOString() });
  persist();
  return true;
}

function releaseApproval(flowUid) {
  const e = state[flowUid];
  if (!e) return;
  e.approvals = [];
  persist();
}

function prune(activeIds) {
  const active = new Set(activeIds);
  const now = Date.now();
  let changed = false;
  for (const [id, e] of Object.entries(state)) {
    if (e.status === 'pending' && active.has(id)) continue;
    const t = Date.parse(e.decidedAt || e.createdAt || 0);
    if (e.status !== 'pending' && now - t > RESOLVED_TTL_MS) { delete state[id]; changed = true; }
  }
  if (changed) persist();
}

const all = () => Object.entries(state);

module.exports = { get, upsert, addMessage, markDecided, rollbackDecision, claimApproval, releaseApproval, prune, all };
