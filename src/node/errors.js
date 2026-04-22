/**
 * Typed error classes for outlook-cli.
 *
 * DESIGN PHILOSOPHY: Every error must be actionable. Instead of "something
 * went wrong", each error type provides:
 *   - userMessage: Plain English for end users (the Error.message)
 *   - suggestedAction: What the user should do to fix it (the "Fix:" line)
 *   - technicalDetail: Detailed info for --verbose output
 *   - code: Machine-readable error code for programmatic handling (JSON output)
 *
 * WHY A CLASS HIERARCHY (not error codes alone):
 *   The global error handler in cli/index.js uses `instanceof` checks to
 *   determine formatting and exit codes. This is more reliable than string
 *   comparisons and lets each class define custom serialization (toJSON).
 *   The hierarchy also enables static factory methods (e.g., AuthError.noToken)
 *   which centralize error message wording — every place that throws "no token"
 *   uses the same phrasing and suggested action.
 *
 * ERROR CODE ALIGNMENT: Error codes (e.g., GRAPH_NETWORK_ERROR, GRAPH_TIMEOUT)
 * are shared between the Node.js and C# implementations so that scripts
 * parsing JSON error output work identically regardless of runtime.
 *
 * The global error handler in cli/index.js catches these and formats them
 * appropriately for the output format (text, json, etc.).
 */

/**
 * Base class for all outlook-cli errors.
 * Subclasses set `code` and provide structured error information.
 */
export class OutlookCliError extends Error {
  constructor(userMessage, { code, suggestedAction, technicalDetail, cause } = {}) {
    super(userMessage);
    this.name = 'OutlookCliError';
    this.code = code || 'UNKNOWN_ERROR';
    this.suggestedAction = suggestedAction || '';
    this.technicalDetail = technicalDetail || '';
    if (cause) this.cause = cause;
  }

  /** Format for JSON output. */
  toJSON() {
    return {
      error: true,
      code: this.code,
      message: this.message,
      suggestedAction: this.suggestedAction || undefined,
      technicalDetail: this.technicalDetail || undefined,
    };
  }
}

/**
 * Authentication errors — token expired, cache corrupt, re-login needed.
 *
 * WHY separate from GraphApiError: Auth errors require different user actions
 * (re-login) vs Graph errors (retry, check permissions). The CLI exit code
 * also differs so scripts can distinguish "re-auth needed" from "API failure".
 */
export class AuthError extends OutlookCliError {
  constructor(userMessage, opts = {}) {
    super(userMessage, { code: 'AUTH_ERROR', ...opts });
    this.name = 'AuthError';
  }

  static tokenExpired(account) {
    return new AuthError(
      `Authentication expired for account "${account}".`,
      {
        code: 'AUTH_TOKEN_EXPIRED',
        suggestedAction: `Run \`outlook-cli auth login --account ${account}\` to re-authenticate.`,
        technicalDetail: 'Refresh token has expired or been revoked.',
      }
    );
  }

  static cacheCorrupt(account, innerError) {
    return new AuthError(
      `Could not decrypt token cache for "${account}".`,
      {
        code: 'AUTH_CACHE_CORRUPT',
        suggestedAction: `Run \`outlook-cli auth login --account ${account}\` to re-authenticate.`,
        technicalDetail: innerError?.message || 'Cache decryption failed.',
        cause: innerError,
      }
    );
  }

  static noToken(account) {
    return new AuthError(
      `No valid token for account "${account}".`,
      {
        code: 'AUTH_NO_TOKEN',
        suggestedAction: `Run \`outlook-cli auth login --account ${account}\` to authenticate.`,
      }
    );
  }

  static noClientId() {
    return new AuthError(
      'No client ID configured.',
      {
        code: 'AUTH_NO_CLIENT_ID',
        suggestedAction: 'Provide --client-id, set OUTLOOK_CLI_CLIENT_ID env var, or run `outlook-cli account add`.',
      }
    );
  }

  static deviceCodeExpired() {
    return new AuthError(
      'The device code expired or was already used.',
      {
        code: 'AUTH_DEVICE_CODE_EXPIRED',
        suggestedAction: 'Run `outlook-cli auth login` again — you have ~15 minutes to enter the code.',
      }
    );
  }

  static deviceCodeTimeout() {
    return new AuthError(
      'Login timed out waiting for you to enter the code.',
      {
        code: 'AUTH_DEVICE_CODE_TIMEOUT',
        suggestedAction: 'Run `outlook-cli auth login` again and enter the code promptly.',
      }
    );
  }

  static clientNotFound(clientId) {
    return new AuthError(
      'The client ID was not found in Microsoft Entra ID.',
      {
        code: 'AUTH_CLIENT_NOT_FOUND',
        suggestedAction: 'Verify --client-id matches the Application (client) ID in your App Registration.',
        technicalDetail: `Client ID: ${clientId}`,
      }
    );
  }

  static adminConsentRequired() {
    return new AuthError(
      'Admin consent may be required for the requested permissions.',
      {
        code: 'AUTH_CONSENT_REQUIRED',
        suggestedAction: 'Ask your IT admin to grant consent for the app, or use a personal Microsoft account.',
      }
    );
  }
}

/**
 * Graph API errors — 4xx/5xx from Microsoft Graph.
 *
 * The fromResponse() factory translates HTTP status codes into user-friendly
 * messages with targeted fix instructions. It also extracts the Graph request
 * ID from the error body — this ID is essential for Microsoft support cases.
 */
export class GraphApiError extends OutlookCliError {
  constructor(userMessage, opts = {}) {
    super(userMessage, { code: 'GRAPH_API_ERROR', ...opts });
    this.name = 'GraphApiError';
    this.statusCode = opts.statusCode;
    this.graphRequestId = opts.graphRequestId;
  }

  static fromResponse(statusCode, body, endpoint) {
    const graphError = body?.error || {};
    const graphCode = graphError.code || '';
    const graphMessage = graphError.message || 'Unknown Graph API error';
    const requestId = body?.error?.innerError?.['request-id'] || '';

    const map = {
      401: {
        msg: 'Authentication failed — your token may be expired.',
        action: 'Run `outlook-cli auth login` to re-authenticate.',
        code: 'GRAPH_AUTH_FAILED',
      },
      403: {
        msg: `Permission denied for ${endpoint}.`,
        action: 'Check that your Azure App Registration has the required API permissions.',
        code: 'GRAPH_FORBIDDEN',
      },
      404: {
        msg: `Resource not found: ${endpoint}.`,
        action: 'Verify the message ID or folder name is correct.',
        code: 'GRAPH_NOT_FOUND',
      },
      429: {
        msg: 'Rate limited by Microsoft Graph API.',
        action: 'Wait a moment and try again. The CLI will auto-retry.',
        code: 'GRAPH_THROTTLED',
      },
      503: {
        msg: 'Microsoft Graph API is temporarily unavailable.',
        action: 'Wait a few minutes and try again.',
        code: 'GRAPH_UNAVAILABLE',
      },
    };

    const entry = map[statusCode] || {
      msg: `Graph API error (${statusCode}): ${graphMessage}`,
      action: '',
      code: 'GRAPH_API_ERROR',
    };

    const err = new GraphApiError(entry.msg, {
      code: entry.code,
      statusCode,
      suggestedAction: entry.action,
      technicalDetail: `${graphCode}: ${graphMessage}`,
      graphRequestId: requestId,
    });
    err.graphCode = graphCode;
    return err;
  }

  toJSON() {
    return {
      ...super.toJSON(),
      statusCode: this.statusCode,
      graphRequestId: this.graphRequestId || undefined,
    };
  }
}

/**
 * Configuration errors — invalid config, schema mismatch, missing file.
 */
export class ConfigError extends OutlookCliError {
  constructor(userMessage, opts = {}) {
    super(userMessage, { code: 'CONFIG_ERROR', ...opts });
    this.name = 'ConfigError';
  }

  static notFound(filePath) {
    return new ConfigError(
      `Configuration file not found: ${filePath}`,
      {
        code: 'CONFIG_NOT_FOUND',
        suggestedAction: 'Run `outlook-cli account add` to create initial configuration.',
      }
    );
  }

  static parseError(filePath, innerError) {
    return new ConfigError(
      `Could not parse configuration file: ${filePath}`,
      {
        code: 'CONFIG_PARSE_ERROR',
        suggestedAction: 'Check the file for JSON syntax errors, or delete it and reconfigure.',
        technicalDetail: innerError?.message || 'Invalid JSON',
        cause: innerError,
      }
    );
  }

  static schemaVersionMismatch(filePath, fileVersion, currentVersion) {
    const newer = fileVersion > currentVersion;
    return new ConfigError(
      newer
        ? `${filePath} has schema version ${fileVersion} but this binary only supports up to ${currentVersion}.`
        : `${filePath} has outdated schema version ${fileVersion} (current: ${currentVersion}).`,
      {
        code: newer ? 'CONFIG_TOO_NEW' : 'CONFIG_TOO_OLD',
        suggestedAction: newer
          ? 'Please upgrade your outlook-cli binary to the latest version.'
          : 'Run `outlook-cli upgrade` to migrate your configuration files.',
      }
    );
  }

  static accountNotFound(alias) {
    return new ConfigError(
      `Account "${alias}" not found.`,
      {
        code: 'CONFIG_ACCOUNT_NOT_FOUND',
        suggestedAction: 'Run `outlook-cli account list` to see available accounts, or `outlook-cli account add` to create one.',
      }
    );
  }

  static noAccountConfigured() {
    return new ConfigError(
      'No account configured.',
      {
        code: 'CONFIG_NO_ACCOUNT',
        suggestedAction: 'Run `outlook-cli account add <alias> --client-id <id>` to set up your first account.',
      }
    );
  }

  static missingField(fieldName, context) {
    return new ConfigError(
      `Missing required field: ${fieldName}${context ? ` in ${context}` : ''}.`,
      {
        code: 'CONFIG_MISSING_FIELD',
        suggestedAction: `Add "${fieldName}" to your configuration.`,
      }
    );
  }
}

/**
 * Version mismatch errors — binary/config version incompatibility.
 */
export class VersionError extends OutlookCliError {
  constructor(userMessage, opts = {}) {
    super(userMessage, { code: 'VERSION_ERROR', ...opts });
    this.name = 'VersionError';
  }

  static binaryStale(currentVersion, lastSeenVersion) {
    return new VersionError(
      `This binary is v${currentVersion} but v${lastSeenVersion} was used previously.`,
      {
        code: 'VERSION_STALE_BINARY',
        suggestedAction: 'Rebuild or republish your binary, or run `npm install` to update Node.js.',
      }
    );
  }

  static configTooNew(filePath, fileVersion, maxVersion) {
    return new VersionError(
      `${filePath} requires version ${fileVersion}+ but this binary is ${maxVersion}.`,
      {
        code: 'VERSION_CONFIG_TOO_NEW',
        suggestedAction: 'Upgrade your outlook-cli binary to the latest version.',
      }
    );
  }
}

/**
 * Throttle errors — rate limited by Graph API.
 * WHY separate from GraphApiError: ThrottleError carries retryAfterSeconds
 * so callers can implement automatic retry with the exact delay. The Graph
 * client (client.js) handles 429s internally, but this error surfaces when
 * max retries are exhausted.
 */
export class ThrottleError extends OutlookCliError {
  constructor(retryAfterSeconds, opts = {}) {
    super(`Rate limited by Microsoft Graph. Retry after ${retryAfterSeconds}s.`, {
      code: 'THROTTLED',
      suggestedAction: 'The CLI will retry automatically. For sustained use, reduce request frequency.',
      ...opts,
    });
    this.name = 'ThrottleError';
    this.retryAfterSeconds = retryAfterSeconds;
  }
}

/**
 * Permission errors — scope not granted or send_to whitelist violation.
 *
 * These are thrown BEFORE making Graph API calls, based on local config
 * checks (permissions.js, write-guard.js). This prevents wasted API calls
 * and gives clearer error messages than the generic 403 from Graph.
 * The securityViolation() factory is the last line of defense — it fires
 * when token-validator.js detects forbidden scopes (e.g., Mail.ReadWrite.All).
 */
export class PermissionError extends OutlookCliError {
  constructor(userMessage, opts = {}) {
    super(userMessage, { code: 'PERMISSION_ERROR', ...opts });
    this.name = 'PermissionError';
  }

  static scopeNotGranted(scope, account) {
    return new PermissionError(
      `The "${scope}" permission is not granted for account "${account}".`,
      {
        code: 'PERMISSION_SCOPE_MISSING',
        suggestedAction: `Add "${scope}" to the Azure App Registration, then run \`outlook-cli auth login --account ${account}\`.`,
      }
    );
  }

  static scopeForbidden(scope, account) {
    return new PermissionError(
      `The "${scope}" permission is forbidden for account "${account}".`,
      {
        code: 'PERMISSION_SCOPE_FORBIDDEN',
        suggestedAction: `Update permissions in accounts.json to allow "${scope}" for this account.`,
      }
    );
  }

  static recipientBlocked(blockedAddresses, account) {
    const list = blockedAddresses.join(', ');
    return new PermissionError(
      `Cannot send to: ${list} — not in the send_to whitelist for account "${account}".`,
      {
        code: 'PERMISSION_RECIPIENT_BLOCKED',
        suggestedAction: 'Add the recipient to the "send_to" list in accounts.json, or remove the whitelist to allow all recipients.',
      }
    );
  }

  static securityViolation(scopes) {
    return new PermissionError(
      `SECURITY: Token contains dangerous scope(s): ${scopes.join(', ')}`,
      {
        code: 'PERMISSION_SECURITY_VIOLATION',
        suggestedAction: 'These scopes are forbidden. Revoke the token and reconfigure your Azure App Registration.',
      }
    );
  }
}

/**
 * Network errors — DNS failure, connection refused, timeout.
 *
 * WHY separate from GraphApiError: Network errors are transient and retryable,
 * while Graph API errors may require user action. The connectionFailed()
 * factory inspects Node.js system error codes (ENOTFOUND, ECONNREFUSED, etc.)
 * to provide targeted diagnostic messages (e.g., "DNS resolution failed").
 * Codes aligned with C# implementation (GRAPH_NETWORK_ERROR, GRAPH_TIMEOUT).
 */
export class NetworkError extends OutlookCliError {
  constructor(userMessage, opts = {}) {
    super(userMessage, { code: 'NETWORK_ERROR', ...opts });
    this.name = 'NetworkError';
  }

  static connectionFailed(service, innerError) {
    const detail = innerError?.message || '';
    let action = 'Check your internet connection and try again.';

    if (detail.includes('ENOTFOUND')) {
      action = 'DNS resolution failed — check your internet connection.';
    } else if (detail.includes('ECONNREFUSED')) {
      action = 'Connection refused — check your network or firewall settings.';
    } else if (detail.includes('ETIMEDOUT') || detail.includes('ENETUNREACH')) {
      action = 'Network unreachable — check your internet connection.';
    } else if (detail.includes('CERT_') || detail.includes('certificate') || detail.includes('SSL')) {
      action = 'TLS/SSL error — check your system clock and proxy settings.';
    }

    return new NetworkError(
      `Cannot reach ${service} — network error.`,
      {
        code: 'GRAPH_NETWORK_ERROR',
        suggestedAction: action,
        technicalDetail: detail,
        cause: innerError,
      }
    );
  }

  static timeout(operation) {
    return new NetworkError(
      `${operation} timed out.`,
      {
        code: 'GRAPH_TIMEOUT',
        suggestedAction: 'Check your internet connection and try again.',
      }
    );
  }

  static authNetworkError(account, innerError) {
    return new NetworkError(
      `Network error while refreshing token for "${account}".`,
      {
        code: 'AUTH_NETWORK_ERROR',
        suggestedAction: 'Check your internet connection and try again. Your login is still valid — this is a network issue, not an auth issue.',
        technicalDetail: innerError?.message || '',
        cause: innerError,
      }
    );
  }
}

/**
 * Input validation errors — missing args, invalid formats.
 */
export class InputError extends OutlookCliError {
  constructor(userMessage, opts = {}) {
    super(userMessage, { code: 'INPUT_ERROR', ...opts });
    this.name = 'InputError';
  }

  static missingArg(argName, context) {
    return new InputError(
      `${argName} is required${context ? ` (${context})` : ''}.`,
      {
        code: 'INPUT_MISSING_ARG',
        suggestedAction: `Provide ${argName} as a positional argument or in --input JSON file.`,
      }
    );
  }

  static invalidFormat(value, expectedFormat) {
    return new InputError(
      `Invalid value: "${value}". Expected ${expectedFormat}.`,
      {
        code: 'INPUT_INVALID_FORMAT',
      }
    );
  }
}

/**
 * Format an OutlookCliError for terminal display.
 *
 * @param {OutlookCliError} error - The typed error
 * @param {object} opts - { verbose: boolean }
 * @returns {string} Formatted error string for stderr
 */
export function formatError(error, { verbose = false } = {}) {
  const lines = [];

  if (error instanceof OutlookCliError) {
    lines.push(`❌ ${error.message}`);
    if (error.suggestedAction) {
      lines.push(`   Fix: ${error.suggestedAction}`);
    }
    if (error.technicalDetail && verbose) {
      lines.push(`   Details: ${error.technicalDetail}`);
    }
    if (error.graphRequestId && verbose) {
      lines.push(`   Graph Request ID: ${error.graphRequestId}`);
    }
    if (error.cause && verbose) {
      lines.push(`   Cause: ${error.cause.message || error.cause}`);
    }
  } else if (error instanceof Error) {
    lines.push(`❌ ${error.message}`);
    if (verbose && error.stack) {
      lines.push(`   Stack: ${error.stack}`);
    }
  } else {
    lines.push(`❌ ${String(error)}`);
  }

  return lines.join('\n');
}

/**
 * Format an error for JSON output.
 */
export function formatErrorJson(error) {
  if (error instanceof OutlookCliError) {
    return error.toJSON();
  }
  return {
    error: true,
    code: 'UNKNOWN_ERROR',
    message: error?.message || String(error),
  };
}
