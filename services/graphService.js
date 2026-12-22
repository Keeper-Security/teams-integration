/**
 * Microsoft Graph API Service
 * 
 * Service for fetching user information from Microsoft Graph API
 */

const axios = require('axios');
const { ManagedIdentityCredential, ClientSecretCredential } = require('@azure/identity');
const { getConfig } = require('../config');
const { createLogger } = require('./logger');

const log = createLogger('GraphService');

class GraphService {
  constructor() {
    this.credential = null;
    this.tokenCache = new Map(); // Token cache: cacheKey → { token, expiry }
  }

  /**
   * Get Azure credential for Graph API calls
   * Uses Managed Identity in production, Client Secret in local dev
   * @returns {ManagedIdentityCredential|ClientSecretCredential}
   */
  getCredential() {
    if (!this.credential) {
      // Get current config (with KSM data if initialized)
      const config = getConfig();
      
      // Check if we're in local dev (has CLIENT_PASSWORD or CLIENT_SECRET) or production (Managed Identity)
      // Support both CLIENT_PASSWORD (from config) and CLIENT_SECRET (from env directly)
      const clientSecret = config.MicrosoftAppPassword || process.env.CLIENT_SECRET;
      
      if (clientSecret && config.MicrosoftAppTenantId) {
        // Local development / Docker: Use Client Secret
        log.info('Using ClientSecretCredential for authentication');
        this.credential = new ClientSecretCredential(
          config.MicrosoftAppTenantId,
          config.MicrosoftAppId,
          clientSecret
        );
      } else {
        // Production (Azure): Use Managed Identity
        log.info('Using ManagedIdentityCredential for production');
        this.credential = new ManagedIdentityCredential({
          clientId: config.MicrosoftAppId,
        });
      }
    }
    return this.credential;
  }

  /**
   * Get access token for Microsoft Graph API
   * @param {string} tenantId - Optional tenant ID
   * @returns {Promise<string>} - Access token
   */
  async getAccessToken(tenantId = null) {
    const cacheKey = tenantId || 'default';
    const cached = this.tokenCache.get(cacheKey);
    
    // Return cached token if still valid (with 5 minute buffer)
    if (cached && Date.now() < cached.expiry - 300000) {
      log.debug('Using cached token');
      return cached.token;
    }

    log.debug('Acquiring new access token...');
    try {
      const credential = this.getCredential();
      // Client credentials flow (ClientSecretCredential) MUST use .default scope
      // This will include all Application permissions granted to the app
      const scopes = ['https://graph.microsoft.com/.default'];
      const options = tenantId ? { tenantId } : {};
      
      const tokenResponse = await credential.getToken(scopes, options);

      // Cache the token (tokens typically expire in 1 hour)
      const expiresIn = (tokenResponse.expiresOnTimestamp - Date.now()) || 3600000;
      this.tokenCache.set(cacheKey, {
        token: tokenResponse.token,
        expiry: Date.now() + expiresIn,
      });

      log.debug('Successfully acquired access token');
      return tokenResponse.token;
    } catch (error) {
      log.error('Error getting access token', error.message);
      throw error;
    }
  }

  /**
   * Fetch user information from Microsoft Graph API
   * @param {string} userId - User ID (AAD Object ID or UPN)
   * @param {string} tenantId - Optional tenant ID
   * @returns {Promise<Object>} - User object with email and other properties
   */
  async getUser(userId, tenantId = null) {
    if (!userId) {
      throw new Error('User ID is required');
    }

    const cacheKey = tenantId || 'default';
    let retryCount = 0;
    const maxRetries = 1;

    while (retryCount <= maxRetries) {
      try {
        const token = await this.getAccessToken(tenantId);
        
        // Try to get user by object ID first
        let response;
        try {
          response = await axios.get(
            `https://graph.microsoft.com/v1.0/users/${userId}`,
            {
              headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json',
              },
            }
          );
          return response.data;
        } catch (error) {
          // If we get 403, it might be a stale token - clear cache and retry once
          if (error.response?.status === 403 && retryCount < maxRetries) {
            log.debug('Got 403 (Authorization denied), clearing token cache and retrying...');
            this.tokenCache.delete(cacheKey);
            retryCount++;
            continue; // Retry with fresh token
          }
          
          // If userId is not an object ID, try as UPN
          if (error.response?.status === 404) {
            // If it looks like an email, try it as UPN
            if (userId.includes('@')) {
              response = await axios.get(
                `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(userId)}`,
                {
                  headers: {
                    'Authorization': `Bearer ${token}`,
                    'Content-Type': 'application/json',
                  },
                }
              );
              return response.data;
            } else {
              throw error;
            }
          } else {
            throw error;
          }
        }
      } catch (error) {
        // If we've exhausted retries or it's not a 403, throw the error
        log.error('Error fetching user', error.message);
        if (error.response) {
          log.error('Response status', error.response.status);
          log.error('Response data', error.response.data);
        }
        throw error;
      }
    }
  }

  /**
   * Get user email address from Microsoft Graph API
   * @param {string} userId - User ID (AAD Object ID)
   * @param {string} tenantId - Optional tenant ID
   * @returns {Promise<string|null>} - User email address or null if not found
   */
  async getUserEmail(userId, tenantId = null) {
    if (!userId) {
      return null;
    }

    try {
      const user = await this.getUser(userId, tenantId);
      // Prefer mail over userPrincipalName (mail is the primary email)
      return user.mail || user.userPrincipalName || null;
    } catch (error) {
      log.error('Error getting user email', error.message);
      return null;
    }
  }


  // ==================== Proactive install helpers (PAM workflow) ====================

  async _graphRequest(method, url, data = undefined) {
    const token = await this.getAccessToken();
    const res = await axios({
      method,
      url: url.startsWith('http') ? url : `https://graph.microsoft.com/v1.0${url}`,
      data,
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    });
    return res.data;
  }

  /**
   * Look up an AAD user by email/UPN. Needs User.Read.All (already required).
   * @returns {Promise<{id:string, mail:string}|null>}
   */
  async getUserByEmail(email) {
    if (!email) return null;
    const safe = String(email).replace(/'/g, "''");
    try {
      const data = await this._graphRequest(
        'get',
        `/users?$filter=${encodeURIComponent(`mail eq '${safe}' or userPrincipalName eq '${safe}'`)}&$select=id,mail,userPrincipalName`
      );
      return data?.value?.[0] || null;
    } catch (error) {
      log.warn('getUserByEmail failed', error.response?.status || error.message);
      return null;
    }
  }

  /**
   * Resolve the Teams app catalog ID for this bot (needs AppCatalog.Read.All).
   */
  async findTeamsAppCatalogId(externalId) {
    const data = await this._graphRequest(
      'get',
      `/appCatalogs/teamsApps?$filter=${encodeURIComponent(`externalId eq '${externalId}'`)}`
    );
    return data?.value?.[0]?.id || null;
  }

  /**
   * Make sure the app is installed for the user and return the 1:1 chat id.
   * Needs TeamsAppInstallation.ReadWriteForUser.All (or ReadWriteSelfForUser.All).
   * Throws an error with .response.status (403 = permission not granted).
   */
  async ensurePersonalChat(aadObjectId, catalogAppId) {
    const base = `/users/${aadObjectId}/teamwork/installedApps`;
    let installId = null;
    const existing = await this._graphRequest(
      'get',
      `${base}?$expand=teamsApp&$filter=${encodeURIComponent(`teamsApp/id eq '${catalogAppId}'`)}`
    );
    installId = existing?.value?.[0]?.id || null;
    if (!installId) {
      await this._graphRequest('post', base, {
        'teamsApp@odata.bind': `https://graph.microsoft.com/v1.0/appCatalogs/teamsApps/${catalogAppId}`,
      });
      const after = await this._graphRequest(
        'get',
        `${base}?$expand=teamsApp&$filter=${encodeURIComponent(`teamsApp/id eq '${catalogAppId}'`)}`
      );
      installId = after?.value?.[0]?.id || null;
    }
    if (!installId) throw new Error('App installation not found after install');
    const chat = await this._graphRequest('get', `${base}/${installId}/chat`);
    return chat?.id || null;
  }

  /**
   * Clear the token cache (useful when permissions are updated)
   * @param {string} tenantId - Optional tenant ID
   */
  clearTokenCache(tenantId = null) {
    const cacheKey = tenantId || 'default';
    this.tokenCache.delete(cacheKey);
    log.debug('Token cache cleared for', cacheKey);
  }
}

// Export singleton instance
const graphService = new GraphService();

module.exports = graphService;
