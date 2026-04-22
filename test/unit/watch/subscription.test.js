/**
 * PURPOSE: Validates the Microsoft Graph webhook subscription lifecycle —
 *          creation, renewal, deletion, automatic renewal scheduling, and
 *          resource path construction for mail and calendar endpoints.
 *
 * WHAT'S TESTED:
 *   - createSubscription: POSTs to /subscriptions with correct changeType,
 *     notificationUrl, clientState, and expiration clamped to Graph API's
 *     4230-minute maximum for mail resources.
 *   - renewSubscription: PATCHes an existing subscription with a fresh
 *     expiration to keep it alive beyond the original window.
 *   - deleteSubscription: DELETEs a subscription, gracefully swallowing 404s
 *     so teardown never throws on already-removed subscriptions.
 *   - startRenewalTimer: schedules automatic PATCH renewal 2 hours before
 *     expiry, surfaces failures via onError callback, and stops cleanly.
 *   - buildMailResource / buildCalendarResource: construct the correct Graph
 *     API resource paths for own-account (/me) vs delegate (/users/{email})
 *     access, defaulting to Inbox for mail.
 *
 * HOW TO DEBUG:
 *   npx vitest run test/unit/watch/subscription.test.js
 *   npx vitest run -t "should set expiration within valid range"
 *   Fake-timer tests: if renewal timing is wrong, check the 2-hour buffer
 *   constant in subscription.js and the timer math here.
 *
 * RELATED FILES:
 *   - src/node/watch/subscription.js   (module under test)
 *   - src/node/watch/webhook-server.js  (receives notifications from subs)
 *   - src/node/watch/watcher.js         (orchestrates webhook-mode subs)
 */

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import {
  createSubscription,
  renewSubscription,
  deleteSubscription,
  startRenewalTimer,
  buildMailResource,
  buildCalendarResource,
} from '../../../src/node/watch/subscription.js';

describe('subscription', () => {
  let mockClient;

  beforeEach(() => {
    mockClient = {
      userPath: 'me',
      request: vi.fn(),
    };
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  // ── createSubscription ────────────────────────────────────────────────

  describe('createSubscription', () => {
    // WHY: Verifies the happy-path POST payload — changeType, notificationUrl,
    // clientState, and resource must all reach the Graph API exactly as passed,
    // so a typo in field mapping doesn't silently break webhook delivery.
    it('should create a mail subscription', async () => {
      const expectedSub = {
        id: 'sub-123',
        resource: "me/mailFolders('Inbox')/messages",
        expirationDateTime: '2024-12-25T00:00:00.000Z',
      };
      mockClient.request.mockResolvedValue(expectedSub);

      const result = await createSubscription(mockClient, {
        resource: "me/mailFolders('Inbox')/messages",
        changeType: 'created,updated,deleted',
        notificationUrl: 'https://example.trycloudflare.com/webhook',
        clientState: 'secret-123',
      });

      expect(result).toEqual(expectedSub);
      expect(mockClient.request).toHaveBeenCalledWith(
        'POST',
        '/subscriptions',
        expect.objectContaining({
          changeType: 'created,updated,deleted',
          notificationUrl: 'https://example.trycloudflare.com/webhook',
          resource: "me/mailFolders('Inbox')/messages",
          clientState: 'secret-123',
          expirationDateTime: expect.any(String),
        }),
      );
    });

    // WHY: Graph API rejects subscriptions with expirationDateTime beyond
    // 4230 minutes for mail resources.  This proves the module clamps the
    // value to the maximum, preventing 400 errors at runtime.
    it('should set expiration within valid range', async () => {
      mockClient.request.mockImplementation((_method, _path, body) => {
        const expiry = new Date(body.expirationDateTime);
        const now = new Date();
        const diffMinutes = (expiry - now) / (60 * 1000);

        // Should be close to 4230 minutes (max for mail)
        expect(diffMinutes).toBeGreaterThan(4220);
        expect(diffMinutes).toBeLessThanOrEqual(4230);
        return { id: 'sub-123', expirationDateTime: body.expirationDateTime };
      });

      await createSubscription(mockClient, {
        resource: 'me/messages',
        changeType: 'created',
        notificationUrl: 'https://example.com/webhook',
        clientState: 'secret',
      });
    });
  });

  // ── renewSubscription ─────────────────────────────────────────────────

  describe('renewSubscription', () => {
    // WHY: Renewal extends a subscription's lifetime by PATCHing a new
    // expirationDateTime.  Getting the HTTP method or URL wrong would
    // silently create a duplicate subscription instead of extending it.
    it('should PATCH subscription with new expiration', async () => {
      const updatedSub = {
        id: 'sub-123',
        expirationDateTime: '2024-12-28T00:00:00.000Z',
      };
      mockClient.request.mockResolvedValue(updatedSub);

      const result = await renewSubscription(mockClient, 'sub-123');

      expect(result).toEqual(updatedSub);
      expect(mockClient.request).toHaveBeenCalledWith(
        'PATCH',
        '/subscriptions/sub-123',
        expect.objectContaining({
          expirationDateTime: expect.any(String),
        }),
      );
    });
  });

  // ── deleteSubscription ────────────────────────────────────────────────

  describe('deleteSubscription', () => {
    // WHY: Ensures the correct HTTP verb and subscription-specific URL are
    // used; a wrong path would leave orphaned subscriptions consuming the
    // tenant's limited subscription quota.
    it('should DELETE subscription', async () => {
      mockClient.request.mockResolvedValue(undefined);

      await deleteSubscription(mockClient, 'sub-123');

      expect(mockClient.request).toHaveBeenCalledWith(
        'DELETE',
        '/subscriptions/sub-123',
      );
    });

    // WHY: During shutdown a subscription may already be gone (expired or
    // deleted by another process).  Swallowing the error prevents teardown
    // crashes from masking the real reason the watcher stopped.
    it('should not throw on delete failure', async () => {
      mockClient.request.mockRejectedValue(new Error('Not Found'));

      await expect(deleteSubscription(mockClient, 'sub-123')).resolves.toBeUndefined();
    });
  });

  // ── startRenewalTimer ─────────────────────────────────────────────────

  describe('startRenewalTimer', () => {
    // WHY: The 2-hour buffer before expiry gives the renewal request time
    // to complete even under transient failures.  This test proves the
    // timer fires at the right offset, not too early (wasting quota) or
    // too late (letting the subscription lapse).
    it('should schedule renewal before expiry', async () => {
      vi.useFakeTimers();

      const subscription = {
        id: 'sub-123',

        // Expires in 3 hours — renewal should trigger at 1 hour (3h - 2h buffer)
        expirationDateTime: new Date(Date.now() + 3 * 60 * 60 * 1000).toISOString(),
      };

      const renewedSub = {
        id: 'sub-123',
        expirationDateTime: new Date(Date.now() + 6 * 60 * 60 * 1000).toISOString(),
      };
      mockClient.request.mockResolvedValue(renewedSub);

      const onError = vi.fn();
      const timer = startRenewalTimer(mockClient, subscription, onError);

      // Advance past the renewal point (1 hour)
      await vi.advanceTimersByTimeAsync(61 * 60 * 1000);

      expect(mockClient.request).toHaveBeenCalledWith(
        'PATCH',
        '/subscriptions/sub-123',
        expect.objectContaining({
          expirationDateTime: expect.any(String),
        }),
      );
      expect(onError).not.toHaveBeenCalled();

      timer.stop();
      vi.useRealTimers();
    });

    // WHY: If renewal fails silently the watcher would keep running with
    // an expired subscription, missing all new notifications.  The
    // onError callback lets the watcher re-register or alert the user.
    it('should call onError when renewal fails', async () => {
      vi.useFakeTimers();

      const subscription = {
        id: 'sub-123',

        // Expires in 1 hour — renewal should trigger immediately (< 2h buffer)
        expirationDateTime: new Date(Date.now() + 60 * 60 * 1000).toISOString(),
      };

      const renewError = new Error('Network timeout');
      mockClient.request.mockRejectedValue(renewError);

      const onError = vi.fn();
      const timer = startRenewalTimer(mockClient, subscription, onError);

      // Advance past the renewal point
      await vi.advanceTimersByTimeAsync(1000);

      expect(onError).toHaveBeenCalledWith(renewError);

      timer.stop();
      vi.useRealTimers();
    });

    // WHY: On graceful shutdown the timer must release its resources so
    // the process can exit.  This also verifies getSubscription() still
    // returns data after stop — callers may need the subscription id for
    // a final deleteSubscription call.
    it('should stop cleanly', () => {
      const subscription = {
        id: 'sub-123',
        expirationDateTime: new Date(Date.now() + 24 * 60 * 60 * 1000).toISOString(),
      };

      const timer = startRenewalTimer(mockClient, subscription, () => {});
      timer.stop();

      // Should not throw or cause issues
      expect(timer.getSubscription()).toEqual(subscription);
    });
  });

  // ── buildMailResource ─────────────────────────────────────────────────

  describe('buildMailResource', () => {
    // WHY: Own-account (/me) vs delegate (/users/{email}) paths use
    // different Graph API prefixes.  A wrong prefix would subscribe to
    // the wrong mailbox — or fail with 403.
    it('should build resource path for own mailbox', () => {
      const result = buildMailResource(mockClient, 'Inbox');
      expect(result).toBe("me/mailFolders('Inbox')/messages");
    });

    // WHY: Delegate access substitutes a different userPath prefix.  This
    // proves that the resource path builder honours the client's userPath
    // rather than hardcoding /me.
    it('should build resource path for delegate mailbox', () => {
      mockClient.userPath = 'users/delegate@example.com';
      const result = buildMailResource(mockClient, 'Inbox');
      expect(result).toBe("users/delegate@example.com/mailFolders('Inbox')/messages");
    });

    // WHY: Most callers just want Inbox.  Omitting the folder argument
    // must still produce a valid Graph resource path, not an undefined
    // segment that would cause a 400 from the API.
    it('should default to Inbox', () => {
      const result = buildMailResource(mockClient);
      expect(result).toBe("me/mailFolders('Inbox')/messages");
    });
  });

  // ── buildCalendarResource ─────────────────────────────────────────────

  describe('buildCalendarResource', () => {
    // WHY: Calendar events live at /me/events — a simpler path than mail
    // but the same /me vs /users/{email} prefix logic applies.
    it('should build resource path for own calendar', () => {
      const result = buildCalendarResource(mockClient);
      expect(result).toBe('me/events');
    });

    // WHY: Mirrors the delegate-mailbox test for calendar — delegate
    // calendar access is a distinct Graph permission and must use the
    // /users/{email} prefix to reach the right calendar.
    it('should build resource path for delegate calendar', () => {
      mockClient.userPath = 'users/delegate@example.com';
      const result = buildCalendarResource(mockClient);
      expect(result).toBe('users/delegate@example.com/events');
    });
  });
});
