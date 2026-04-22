/**
 * Error Classification System Tests
 *
 * PURPOSE:
 *   Validates the typed error hierarchy used throughout outlook-cli.
 *   Each error type carries a machine-readable code, a user-friendly message,
 *   a suggested fix, and optional technical detail. The global error handler
 *   in cli/index.js catches these and formats them for the active output format.
 *
 * WHAT'S TESTED:
 *   - All error classes extend OutlookCliError
 *   - Factory methods produce correct codes and messages
 *   - JSON serialization includes all relevant fields
 *   - formatError() produces human-readable output
 *   - formatError() with verbose flag includes technical details
 *   - GraphApiError.fromResponse() maps HTTP status codes correctly
 */

import { describe, it, expect } from 'vitest';
import {
  OutlookCliError,
  AuthError,
  GraphApiError,
  ConfigError,
  VersionError,
  ThrottleError,
  PermissionError,
  InputError,
  formatError,
  formatErrorJson,
} from '../../src/node/errors.js';

// ── Base class ──────────────────────────────────────────────────────────────

describe('OutlookCliError', () => {
  it('should create with message and defaults', () => {
    const err = new OutlookCliError('Something went wrong');
    expect(err.message).toBe('Something went wrong');
    expect(err.code).toBe('UNKNOWN_ERROR');
    expect(err.suggestedAction).toBe('');
    expect(err.technicalDetail).toBe('');
    expect(err).toBeInstanceOf(Error);
  });

  it('should create with all options', () => {
    const cause = new Error('root cause');
    const err = new OutlookCliError('msg', {
      code: 'CUSTOM_CODE',
      suggestedAction: 'do this',
      technicalDetail: 'detail here',
      cause,
    });
    expect(err.code).toBe('CUSTOM_CODE');
    expect(err.suggestedAction).toBe('do this');
    expect(err.technicalDetail).toBe('detail here');
    expect(err.cause).toBe(cause);
  });

  it('should serialize to JSON', () => {
    const err = new OutlookCliError('msg', {
      code: 'TEST',
      suggestedAction: 'fix it',
      technicalDetail: 'detail',
    });
    const json = err.toJSON();
    expect(json.error).toBe(true);
    expect(json.code).toBe('TEST');
    expect(json.message).toBe('msg');
    expect(json.suggestedAction).toBe('fix it');
  });

  it('should omit empty fields in JSON', () => {
    const err = new OutlookCliError('msg', { code: 'TEST' });
    const json = err.toJSON();
    expect(json.suggestedAction).toBeUndefined();
    expect(json.technicalDetail).toBeUndefined();
  });
});

// ── AuthError ───────────────────────────────────────────────────────────────

describe('AuthError', () => {
  it('tokenExpired creates correct error', () => {
    const err = AuthError.tokenExpired('work');
    expect(err).toBeInstanceOf(AuthError);
    expect(err).toBeInstanceOf(OutlookCliError);
    expect(err.code).toBe('AUTH_TOKEN_EXPIRED');
    expect(err.message).toContain('work');
    expect(err.suggestedAction).toContain('auth login');
  });

  it('cacheCorrupt includes inner error detail', () => {
    const inner = new Error('bad nonce');
    const err = AuthError.cacheCorrupt('personal', inner);
    expect(err.code).toBe('AUTH_CACHE_CORRUPT');
    expect(err.technicalDetail).toContain('bad nonce');
    expect(err.cause).toBe(inner);
  });

  it('noToken creates correct error', () => {
    const err = AuthError.noToken('test');
    expect(err.code).toBe('AUTH_NO_TOKEN');
    expect(err.suggestedAction).toContain('auth login');
  });

  it('noClientId creates correct error', () => {
    const err = AuthError.noClientId();
    expect(err.code).toBe('AUTH_NO_CLIENT_ID');
    expect(err.suggestedAction).toContain('client-id');
  });

  it('deviceCodeExpired creates correct error', () => {
    const err = AuthError.deviceCodeExpired();
    expect(err.code).toBe('AUTH_DEVICE_CODE_EXPIRED');
  });

  it('deviceCodeTimeout creates correct error', () => {
    const err = AuthError.deviceCodeTimeout();
    expect(err.code).toBe('AUTH_DEVICE_CODE_TIMEOUT');
  });

  it('clientNotFound includes client ID', () => {
    const err = AuthError.clientNotFound('abc-123');
    expect(err.code).toBe('AUTH_CLIENT_NOT_FOUND');
    expect(err.technicalDetail).toContain('abc-123');
  });

  it('adminConsentRequired creates correct error', () => {
    const err = AuthError.adminConsentRequired();
    expect(err.code).toBe('AUTH_CONSENT_REQUIRED');
  });
});

// ── GraphApiError ───────────────────────────────────────────────────────────

describe('GraphApiError', () => {
  it('fromResponse maps 401 correctly', () => {
    const err = GraphApiError.fromResponse(401, { error: { code: 'InvalidAuthenticationToken', message: 'Token expired' } }, '/me/messages');
    expect(err.code).toBe('GRAPH_AUTH_FAILED');
    expect(err.statusCode).toBe(401);
    expect(err.message).toContain('expired');
  });

  it('fromResponse maps 403 correctly', () => {
    const err = GraphApiError.fromResponse(403, { error: { code: 'AccessDenied', message: 'Insufficient privileges' } }, '/me/sendMail');
    expect(err.code).toBe('GRAPH_FORBIDDEN');
    expect(err.statusCode).toBe(403);
    expect(err.message).toContain('/me/sendMail');
  });

  it('fromResponse maps 404 correctly', () => {
    const err = GraphApiError.fromResponse(404, { error: { code: 'ResourceNotFound', message: 'Not found' } }, '/me/messages/abc');
    expect(err.code).toBe('GRAPH_NOT_FOUND');
  });

  it('fromResponse maps 429 correctly', () => {
    const err = GraphApiError.fromResponse(429, { error: { code: 'TooManyRequests', message: 'Rate limited' } }, '/me/messages');
    expect(err.code).toBe('GRAPH_THROTTLED');
  });

  it('fromResponse maps 503 correctly', () => {
    const err = GraphApiError.fromResponse(503, { error: { code: 'ServiceUnavailable', message: 'Temporarily down' } }, '/me/messages');
    expect(err.code).toBe('GRAPH_UNAVAILABLE');
  });

  it('fromResponse handles unknown status codes', () => {
    const err = GraphApiError.fromResponse(500, { error: { code: 'InternalError', message: 'Boom' } }, '/me/messages');
    expect(err.code).toBe('GRAPH_API_ERROR');
    expect(err.statusCode).toBe(500);
  });

  it('fromResponse extracts Graph request ID', () => {
    const err = GraphApiError.fromResponse(500, {
      error: {
        code: 'InternalError',
        message: 'Boom',
        innerError: { 'request-id': 'req-123-abc' },
      },
    }, '/me/messages');
    expect(err.graphRequestId).toBe('req-123-abc');
  });

  it('fromResponse handles missing error body', () => {
    const err = GraphApiError.fromResponse(500, {}, '/me/messages');
    expect(err).toBeInstanceOf(GraphApiError);
    expect(err.statusCode).toBe(500);
  });

  it('includes statusCode in JSON', () => {
    const err = GraphApiError.fromResponse(429, { error: {} }, '/me/messages');
    const json = err.toJSON();
    expect(json.statusCode).toBe(429);
  });
});

// ── ConfigError ─────────────────────────────────────────────────────────────

describe('ConfigError', () => {
  it('notFound creates correct error', () => {
    const err = ConfigError.notFound('/home/user/.outlook-cli/accounts.json');
    expect(err.code).toBe('CONFIG_NOT_FOUND');
    expect(err.message).toContain('accounts.json');
  });

  it('parseError includes inner error', () => {
    const inner = new SyntaxError('Unexpected token');
    const err = ConfigError.parseError('accounts.json', inner);
    expect(err.code).toBe('CONFIG_PARSE_ERROR');
    expect(err.technicalDetail).toContain('Unexpected token');
  });

  it('schemaVersionMismatch detects newer config', () => {
    const err = ConfigError.schemaVersionMismatch('accounts.json', 3, 2);
    expect(err.code).toBe('CONFIG_TOO_NEW');
    expect(err.suggestedAction).toContain('upgrade');
  });

  it('schemaVersionMismatch detects older config', () => {
    const err = ConfigError.schemaVersionMismatch('accounts.json', 1, 2);
    expect(err.code).toBe('CONFIG_TOO_OLD');
    expect(err.suggestedAction).toContain('upgrade');
  });

  it('accountNotFound creates correct error', () => {
    const err = ConfigError.accountNotFound('work');
    expect(err.code).toBe('CONFIG_ACCOUNT_NOT_FOUND');
    expect(err.message).toContain('work');
  });

  it('noAccountConfigured creates correct error', () => {
    const err = ConfigError.noAccountConfigured();
    expect(err.code).toBe('CONFIG_NO_ACCOUNT');
  });

  it('missingField creates correct error', () => {
    const err = ConfigError.missingField('clientId', 'account "work"');
    expect(err.code).toBe('CONFIG_MISSING_FIELD');
    expect(err.message).toContain('clientId');
    expect(err.message).toContain('account "work"');
  });
});

// ── VersionError ────────────────────────────────────────────────────────────

describe('VersionError', () => {
  it('binaryStale creates correct error', () => {
    const err = VersionError.binaryStale('1.0.0', '2.0.0');
    expect(err.code).toBe('VERSION_STALE_BINARY');
    expect(err.message).toContain('v1.0.0');
    expect(err.message).toContain('v2.0.0');
  });

  it('configTooNew creates correct error', () => {
    const err = VersionError.configTooNew('accounts.json', '3.0.0', '2.0.0');
    expect(err.code).toBe('VERSION_CONFIG_TOO_NEW');
  });
});

// ── ThrottleError ───────────────────────────────────────────────────────────

describe('ThrottleError', () => {
  it('creates with retry-after seconds', () => {
    const err = new ThrottleError(30);
    expect(err.code).toBe('THROTTLED');
    expect(err.retryAfterSeconds).toBe(30);
    expect(err.message).toContain('30s');
  });
});

// ── PermissionError ─────────────────────────────────────────────────────────

describe('PermissionError', () => {
  it('scopeNotGranted creates correct error', () => {
    const err = PermissionError.scopeNotGranted('Mail.Send', 'work');
    expect(err.code).toBe('PERMISSION_SCOPE_MISSING');
    expect(err.message).toContain('Mail.Send');
  });

  it('scopeForbidden creates correct error', () => {
    const err = PermissionError.scopeForbidden('Mail.ReadWrite.All', 'work');
    expect(err.code).toBe('PERMISSION_SCOPE_FORBIDDEN');
  });

  it('recipientBlocked lists addresses', () => {
    const err = PermissionError.recipientBlocked(['evil@example.com', 'bad@example.com'], 'test');
    expect(err.code).toBe('PERMISSION_RECIPIENT_BLOCKED');
    expect(err.message).toContain('evil@example.com');
    expect(err.message).toContain('bad@example.com');
  });

  it('securityViolation lists scopes', () => {
    const err = PermissionError.securityViolation(['Mail.ReadWrite.All']);
    expect(err.code).toBe('PERMISSION_SECURITY_VIOLATION');
    expect(err.message).toContain('Mail.ReadWrite.All');
  });
});

// ── InputError ──────────────────────────────────────────────────────────────

describe('InputError', () => {
  it('missingArg creates correct error', () => {
    const err = InputError.missingArg('messageId');
    expect(err.code).toBe('INPUT_MISSING_ARG');
    expect(err.message).toContain('messageId');
  });

  it('missingArg with context', () => {
    const err = InputError.missingArg('--to', 'positional arg or "to" in --input JSON');
    expect(err.message).toContain('positional arg');
  });

  it('invalidFormat creates correct error', () => {
    const err = InputError.invalidFormat('not-a-date', 'ISO 8601 date');
    expect(err.code).toBe('INPUT_INVALID_FORMAT');
    expect(err.message).toContain('not-a-date');
  });
});

// ── formatError ─────────────────────────────────────────────────────────────

describe('formatError', () => {
  it('formats OutlookCliError with fix instruction', () => {
    const err = AuthError.tokenExpired('work');
    const output = formatError(err);
    expect(output).toContain('❌');
    expect(output).toContain('Fix:');
    expect(output).toContain('auth login');

    // Should NOT include technical detail without verbose
    expect(output).not.toContain('Details:');
  });

  it('includes technical detail in verbose mode', () => {
    const err = AuthError.cacheCorrupt('work', new Error('bad nonce'));
    const output = formatError(err, { verbose: true });
    expect(output).toContain('Details:');
    expect(output).toContain('bad nonce');
  });

  it('includes Graph request ID in verbose mode', () => {
    const err = GraphApiError.fromResponse(500, {
      error: { code: 'Internal', message: 'Boom', innerError: { 'request-id': 'req-xyz' } },
    }, '/me/messages');
    const output = formatError(err, { verbose: true });
    expect(output).toContain('req-xyz');
  });

  it('formats plain Error', () => {
    const err = new Error('unknown problem');
    const output = formatError(err);
    expect(output).toContain('❌');
    expect(output).toContain('unknown problem');
  });

  it('formats plain Error with stack in verbose', () => {
    const err = new Error('unknown');
    const output = formatError(err, { verbose: true });
    expect(output).toContain('Stack:');
  });

  it('formats string errors', () => {
    const output = formatError('oops');
    expect(output).toContain('❌');
    expect(output).toContain('oops');
  });
});

// ── formatErrorJson ─────────────────────────────────────────────────────────

describe('formatErrorJson', () => {
  it('serializes OutlookCliError', () => {
    const err = AuthError.noToken('work');
    const json = formatErrorJson(err);
    expect(json.error).toBe(true);
    expect(json.code).toBe('AUTH_NO_TOKEN');
    expect(json.message).toContain('work');
  });

  it('serializes plain Error', () => {
    const err = new Error('boom');
    const json = formatErrorJson(err);
    expect(json.error).toBe(true);
    expect(json.code).toBe('UNKNOWN_ERROR');
    expect(json.message).toBe('boom');
  });
});
