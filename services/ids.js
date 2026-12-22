/**
 * Approval ID generation.
 *
 * Approval IDs identify pending requests in card actions, so they come from the CSPRNG
 * rather than Math.random().
 */

const crypto = require('crypto');

/**
 * @returns {string} 8 random URL-safe characters (48 bits)
 */
function randomId() {
  return crypto.randomBytes(6).toString('base64url');
}

module.exports = { randomId };
