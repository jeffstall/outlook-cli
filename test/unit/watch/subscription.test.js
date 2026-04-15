/**
 * Tests for the Microsoft Graph subscription manager.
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

  describe('createSubscription', () => {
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

  describe('renewSubscription', () => {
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

  describe('deleteSubscription', () => {
    it('should DELETE subscription', async () => {
      mockClient.request.mockResolvedValue(undefined);

      await deleteSubscription(mockClient, 'sub-123');

      expect(mockClient.request).toHaveBeenCalledWith(
        'DELETE',
        '/subscriptions/sub-123',
      );
    });

    it('should not throw on delete failure', async () => {
      mockClient.request.mockRejectedValue(new Error('Not Found'));

      await expect(deleteSubscription(mockClient, 'sub-123')).resolves.toBeUndefined();
    });
  });

  describe('startRenewalTimer', () => {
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

  describe('buildMailResource', () => {
    it('should build resource path for own mailbox', () => {
      const result = buildMailResource(mockClient, 'Inbox');
      expect(result).toBe("me/mailFolders('Inbox')/messages");
    });

    it('should build resource path for delegate mailbox', () => {
      mockClient.userPath = 'users/delegate@example.com';
      const result = buildMailResource(mockClient, 'Inbox');
      expect(result).toBe("users/delegate@example.com/mailFolders('Inbox')/messages");
    });

    it('should default to Inbox', () => {
      const result = buildMailResource(mockClient);
      expect(result).toBe("me/mailFolders('Inbox')/messages");
    });
  });

  describe('buildCalendarResource', () => {
    it('should build resource path for own calendar', () => {
      const result = buildCalendarResource(mockClient);
      expect(result).toBe('me/events');
    });

    it('should build resource path for delegate calendar', () => {
      mockClient.userPath = 'users/delegate@example.com';
      const result = buildCalendarResource(mockClient);
      expect(result).toBe('users/delegate@example.com/events');
    });
  });
});
