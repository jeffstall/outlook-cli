/**
 * Microsoft Graph subscription manager for webhook notifications.
 *
 * Creates, renews, and deletes Graph API subscriptions that push change
 * notifications to our webhook URL. Handles:
 *
 *   - Creating subscriptions for mail and/or calendar resources
 *   - Auto-renewing before expiry (personal accounts: max 3 days)
 *   - Deleting subscriptions on shutdown (prevents orphaned subscriptions)
 *
 * SUBSCRIPTION LIFECYCLE:
 *   1. POST /v1.0/subscriptions → creates subscription (Graph validates webhook URL)
 *   2. Graph POSTs notifications to our webhook URL when resources change
 *   3. PATCH /v1.0/subscriptions/{id} → extend expirationDateTime before expiry
 *   4. DELETE /v1.0/subscriptions/{id} → clean up on shutdown
 *
 * PERSONAL VS WORK ACCOUNTS:
 *   Both support mail subscriptions. Max subscription lifetime is ~3 days
 *   for mail on both account types (4230 minutes).
 */

// Max subscription duration: 4230 minutes (~2.94 days) for mail messages
const MAX_SUBSCRIPTION_MINUTES = 4230;

// Renew when 2 hours remain
const RENEWAL_BUFFER_MINUTES = 120;

/**
 * Create a Microsoft Graph subscription for a resource.
 *
 * @param {object} client - GraphClient with authenticated request()
 * @param {object} options
 * @param {string} options.resource - Graph resource path (e.g., "me/mailFolders('inbox')/messages")
 * @param {string} options.changeType - Comma-separated change types: "created", "updated", "deleted"
 * @param {string} options.notificationUrl - Public webhook URL
 * @param {string} options.clientState - Secret for notification validation
 * @returns {object} Subscription object from Graph API
 */
export async function createSubscription(client, options) {
  const { resource, changeType, notificationUrl, clientState } = options;

  const expirationDateTime = getExpirationTime();

  const body = {
    changeType,
    notificationUrl,
    resource,
    expirationDateTime,
    clientState,
  };

  const response = await client.request('POST', '/subscriptions', body);
  return response;
}

/**
 * Renew a subscription by extending its expiration time.
 *
 * @param {object} client - GraphClient
 * @param {string} subscriptionId - ID of the subscription to renew
 * @returns {object} Updated subscription object
 */
export async function renewSubscription(client, subscriptionId) {
  const expirationDateTime = getExpirationTime();

  const response = await client.request(
    'PATCH',
    `/subscriptions/${subscriptionId}`,
    { expirationDateTime },
  );
  return response;
}

/**
 * Delete a subscription.
 *
 * @param {object} client - GraphClient
 * @param {string} subscriptionId - ID of the subscription to delete
 */
export async function deleteSubscription(client, subscriptionId) {
  try {
    await client.request('DELETE', `/subscriptions/${subscriptionId}`);
  } catch {
    // Best-effort: subscription may already be expired or deleted
  }
}

/**
 * Start an auto-renewal timer for a subscription.
 * Renews 2 hours before expiration to prevent gaps in notification delivery.
 *
 * @param {object} client - GraphClient
 * @param {object} subscription - Subscription object from createSubscription
 * @param {function} onError - Called if renewal fails
 * @returns {{ stop }} Function to stop the renewal timer
 */
export function startRenewalTimer(client, subscription, onError) {
  let timerId;
  let currentSubscription = subscription;
  let stopped = false;

  const scheduleRenewal = () => {
    if (stopped) return;

    const expiry = new Date(currentSubscription.expirationDateTime);
    const renewAt = new Date(expiry.getTime() - RENEWAL_BUFFER_MINUTES * 60 * 1000);
    const delay = Math.max(0, renewAt.getTime() - Date.now());

    timerId = setTimeout(async () => {
      if (stopped) return;
      try {
        currentSubscription = await renewSubscription(client, currentSubscription.id);
        scheduleRenewal(); // Schedule next renewal
      } catch (err) {
        if (onError) onError(err);
      }
    }, delay);

    // Don't block Node.js from exiting if this is the only pending timer
    if (timerId.unref) timerId.unref();
  };

  scheduleRenewal();

  return {
    stop: () => {
      stopped = true;
      if (timerId) clearTimeout(timerId);
    },
    getSubscription: () => currentSubscription,
  };
}

/**
 * Build the Graph resource path for mail in a specific folder.
 *
 * @param {object} client - GraphClient (for userPath)
 * @param {string} [folder='Inbox'] - Mail folder name
 * @returns {string} Resource path for subscription
 */
export function buildMailResource(client, folder = 'Inbox') {
  const userPath = client.userPath || 'me';
  return `${userPath}/mailFolders('${folder}')/messages`;
}

/**
 * Build the Graph resource path for calendar events.
 *
 * @param {object} client - GraphClient (for userPath)
 * @returns {string} Resource path for subscription
 */
export function buildCalendarResource(client) {
  const userPath = client.userPath || 'me';
  return `${userPath}/events`;
}

function getExpirationTime() {
  const expiry = new Date();
  expiry.setMinutes(expiry.getMinutes() + MAX_SUBSCRIPTION_MINUTES);
  return expiry.toISOString();
}
