/**
 * Adaptive Cards for PAM workflow approvals (DM to approvers / requester).
 */
const { formatCardDateTime } = require('../utils/helpers');

const base = (body, extra = {}) => ({
  type: 'AdaptiveCard',
  '$schema': 'http://adaptivecards.io/schemas/adaptive-card.json',
  version: '1.5',
  body,
  ...extra,
});

function accessSummary(wf) {
  if (!wf) return '';
  const parts = [];
  if (wf.accessDuration) parts.push(wf.accessDuration);
  if (wf.timerStarts) parts.push(`timer starts: ${wf.timerStarts.toLowerCase()}`);
  return parts.join(' · ');
}

function buildPamWorkflowApprovalCard({ req, wf, requesterLabel, progress }) {
  const facts = [
    { title: 'Requester', value: requesterLabel || req.requestedBy || 'Unknown' },
    { title: 'Resource', value: `${req.recordName || 'Unknown'} (${req.recordUid})` },
  ];
  if (req.reason) facts.push({ title: 'Reason', value: req.reason });
  if (req.ticket) facts.push({ title: 'Ticket', value: req.ticket });
  const access = accessSummary(wf);
  if (access) facts.push({ title: 'Access', value: access });
  if (wf?.checkoutRequired) facts.push({ title: 'Check-out', value: 'Required' });
  if (wf?.mfaRequired) facts.push({ title: 'MFA', value: 'Required' });
  facts.push({ title: 'Approvals', value: `${progress ?? 0} / ${wf?.approvalsNeeded || 1}` });
  facts.push({ title: 'Request ID', value: req.flowUid });
  facts.push({ title: 'Requested', value: formatCardDateTime(new Date().toISOString()) });

  const data = { flowUid: req.flowUid };
  return base(
    [
      {
        type: 'Container',
        style: 'warning',
        items: [{ type: 'TextBlock', text: 'PAM Access Request', weight: 'Bolder', size: 'Large' }],
      },
      { type: 'FactSet', facts },
      { type: 'Input.Text', id: 'denyReason', placeholder: 'Reason (optional, used if you deny)', isMultiline: false, maxLength: 300 },
    ],
    {
      actions: [
        { type: 'Action.Execute', title: 'Approve', style: 'positive', verb: 'approve_pam_workflow', data: { action: 'approve_pam_workflow', ...data } },
        { type: 'Action.Execute', title: 'Deny', style: 'destructive', verb: 'deny_pam_workflow', data: { action: 'deny_pam_workflow', ...data } },
      ],
    }
  );
}

/** Replaces the approval card once a decision/outcome is known (no buttons). */
function buildPamWorkflowStatusCard({ req, status, actor, reason, note }) {
  const map = {
    approved: { title: 'PAM Access Request Approved', style: 'good' },
    denied: { title: 'PAM Access Request Denied', style: 'attention' },
    waiting: { title: 'PAM Access Request: Awaiting Further Approvals', style: 'warning' },
    resolved_elsewhere: { title: 'PAM Access Request: Resolved Outside Teams', style: 'accent' },
    error: { title: 'PAM Access Request: Error', style: 'attention' },
  };
  const m = map[status] || map.error;
  const facts = [
    { title: 'Requester', value: req.requestedBy || 'Unknown' },
    { title: 'Resource', value: req.recordName || req.recordUid },
  ];
  if (actor) facts.push({ title: status === 'denied' ? 'Denied by' : 'Approved by', value: actor });
  if (reason) facts.push({ title: 'Reason', value: reason });
  facts.push({ title: 'Request ID', value: req.flowUid });
  const body = [
    { type: 'Container', style: m.style, items: [{ type: 'TextBlock', text: m.title, weight: 'Bolder', size: 'Medium', wrap: true }] },
    { type: 'FactSet', facts },
  ];
  if (note) body.push({ type: 'TextBlock', text: note, wrap: true, isSubtle: true });
  return base(body);
}

function buildPamWorkflowRequesterCard({ req, approved, wf, reason, vaultLink, outsideTeams }) {
  if (outsideTeams) {
    return base([
      { type: 'Container', style: 'accent', items: [{ type: 'TextBlock', text: 'Your PAM Access Request Has Been Resolved', weight: 'Bolder', size: 'Large', wrap: true }] },
      { type: 'TextBlock', wrap: true, text: `Your request for **${req.recordName || req.recordUid}** was decided in the Keeper Vault. Check the Keeper Vault for the outcome.` },
      { type: 'TextBlock', size: 'Small', isSubtle: true, text: `Request ID: ${req.flowUid}` },
    ]);
  }
  const body = [
    {
      type: 'Container',
      style: approved ? 'good' : 'attention',
      items: [{
        type: 'TextBlock',
        text: approved ? 'Your PAM Access Request Has Been Approved' : 'Your PAM Access Request Has Been Denied',
        weight: 'Bolder', size: 'Large', wrap: true,
      }],
    },
    {
      type: 'TextBlock',
      wrap: true,
      text: approved
        ? `Your request for **${req.recordName || req.recordUid}** has been approved. Access is available according to the applicable PAM policy${wf?.accessDuration ? ` (duration: ${wf.accessDuration})` : ''}.`
        : `Your request for **${req.recordName || req.recordUid}** has been denied.`,
    },
  ];
  if (approved && wf?.checkoutRequired) {
    body.push({ type: 'TextBlock', wrap: true, text: 'You must check out the record before using it.' });
  }
  if (!approved && reason) body.push({ type: 'TextBlock', wrap: true, text: `**Reason:** ${reason}` });
  body.push({ type: 'TextBlock', size: 'Small', isSubtle: true, text: `Request ID: ${req.flowUid}` });
  const card = base(body);
  if (approved && vaultLink) card.actions = [{ type: 'Action.OpenUrl', title: 'Open in Keeper Vault', url: vaultLink }];
  return card;
}

function buildPamWorkflowDisabledCard() {
  return base([
    { type: 'Container', style: 'attention', items: [{ type: 'TextBlock', text: 'PAM workflow approvals are disabled', weight: 'Bolder', size: 'Medium' }] },
    { type: 'TextBlock', wrap: true, text: 'Your administrator has turned off PAM workflow approvals for this workspace. Please contact your Keeper administrator.' },
  ]);
}

module.exports = {
  buildPamWorkflowApprovalCard,
  buildPamWorkflowStatusCard,
  buildPamWorkflowRequesterCard,
  buildPamWorkflowDisabledCard,
};
