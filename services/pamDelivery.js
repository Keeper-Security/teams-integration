/**
 * DM delivery for PAM workflow cards.
 *
 * Resolution order for an email address:
 *   1. Stored 1:1 chat (user has messaged the bot before)
 *   2. Graph proactive install (only if the extra Graph permissions are granted)
 *   3. Otherwise unreachable -> caller skips and logs. Never posts to a shared channel.
 */
const { getConfig } = require('../config');
const { createLogger } = require('./logger');
const graphService = require('./graphService');
const userDirectory = require('./userDirectory');
const { getChannelService, getConversationReference, getConnectorClient } = require('./channelService');

const log = createLogger('PamDelivery');

const NEGATIVE_TTL_MS = 10 * 60 * 1000;
const negativeCache = new Map(); // email -> expiry
let proactiveBlockedUntil = 0;   // set when Graph says the permission is missing
let catalogIdCache = null;

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function fallbackServiceUrl() {
  return getConversationReference('approvals')?.serviceUrl || null;
}

async function getCatalogId() {
  const cfg = getConfig();
  if (cfg.workflowApproval?.teamsAppCatalogId) return cfg.workflowApproval.teamsAppCatalogId;
  if (catalogIdCache) return catalogIdCache;
  const id = await graphService.findTeamsAppCatalogId(cfg.MicrosoftAppId);
  if (id) catalogIdCache = id;
  return id;
}

async function proactiveResolve(email) {
  const cfg = getConfig();
  if (cfg.workflowApproval?.proactiveInstall === false) return null;
  if (Date.now() < proactiveBlockedUntil) return null;
  if ((negativeCache.get(email) || 0) > Date.now()) return null;

  try {
    const user = await graphService.getUserByEmail(email);
    if (!user?.id) throw new Error('user not found in directory');
    const catalogId = await getCatalogId();
    if (!catalogId) throw new Error('Teams app catalog id not found (set workflow_teams_app_catalog_id)');
    const chatId = await graphService.ensurePersonalChat(user.id, catalogId);
    const serviceUrl = fallbackServiceUrl();
    if (!chatId || !serviceUrl) throw new Error('no chat id or service url');
    const entry = { conversationId: chatId, serviceUrl, aadObjectId: user.id, source: 'proactive' };
    userDirectory.set(email, entry);
    return userDirectory.get(email);
  } catch (error) {
    const status = error.response?.status;
    if (status === 401 || status === 403) {
      // Permission not granted (older app registration): stop trying for a while.
      proactiveBlockedUntil = Date.now() + 30 * 60 * 1000;
      log.warn('Graph proactive install not permitted (missing TeamsAppInstallation / AppCatalog permission); falling back to stored chats only');
    } else {
      log.warn(`Proactive install failed for ${email}: ${error.message}`);
    }
    negativeCache.set(email, Date.now() + NEGATIVE_TTL_MS);
    return null;
  }
}

/** @returns {Promise<{conversationId, serviceUrl}|null>} */
async function resolve(email) {
  const known = userDirectory.get(email);
  if (known?.conversationId) return known;
  return proactiveResolve((email || '').toLowerCase());
}

function activityOf(card, text) {
  const a = { type: 'message', attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: card }] };
  if (text) a.text = text;
  return a;
}

function extractActivityId(response) {
  if (!response) return null;
  if (typeof response === 'string') return response;
  return response.id || response.activityId || null;
}

/**
 * DM a card to the person with this email.
 * @returns {Promise<{conversationId, activityId, serviceUrl}|null>} null if unreachable
 */
async function sendCard(email, card, text = null) {
  const target = await resolve(email);
  if (!target) return null;
  const cs = getChannelService();
  if (!cs?.app) return null;

  const attempt = () => cs.app.send(target.conversationId, activityOf(card, text));
  try {
    let res;
    try { res = await attempt(); }
    catch (e) {
      if (target.source !== 'proactive') throw e;
      await sleep(3000); // freshly installed app may need a moment
      res = await attempt();
    }
    return { conversationId: target.conversationId, serviceUrl: target.serviceUrl, activityId: extractActivityId(res) };
  } catch (error) {
    log.warn(`DM to ${email} failed: ${error.message}`);
    return null;
  }
}

/** Update a previously sent DM card. */
async function updateCard(msg, card) {
  if (!msg?.activityId || !msg.conversationId || !msg.serviceUrl) return false;
  try {
    const client = getConnectorClient(msg.serviceUrl);
    await client.conversations.updateActivity(msg.conversationId, msg.activityId, {
      type: 'message',
      id: msg.activityId,
      conversation: { id: msg.conversationId },
      attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: card }],
    });
    return true;
  } catch (error) {
    log.warn(`Card update failed: ${error.message}`);
    return false;
  }
}

module.exports = { sendCard, updateCard, resolve };
