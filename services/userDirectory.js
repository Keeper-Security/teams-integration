/**
 * User directory: maps a (lowercased) email to the 1:1 chat we can DM them in.
 * Filled when a user messages the bot (captureUserReference) or when a chat is
 * created through Graph proactive install.
 */
const path = require('path');
const { DATA_DIR, loadJson, saveJsonAtomic } = require('./jsonStore');
const { createLogger } = require('./logger');

const log = createLogger('UserDirectory');
const FILE = path.join(DATA_DIR, 'userDirectory.json');
const dir = loadJson(FILE);

const norm = (e) => (e || '').trim().toLowerCase();

function get(email) {
  return dir[norm(email)] || null;
}

function set(email, entry) {
  const key = norm(email);
  if (!key || !entry?.conversationId) return;
  dir[key] = { ...(dir[key] || {}), ...entry, updatedAt: new Date().toISOString() };
  try { saveJsonAtomic(FILE, dir); } catch (e) { log.error('Failed to persist user directory', e.message); }
}

module.exports = { get, set };
