/**
 * Authentication flows for Microsoft identity platform.
 *
 * Two flows are supported, chosen at login time:
 *
 * 1. INTERACTIVE (PKCE) — Default on machines with a browser.
 *    - Starts a localhost HTTP server on port 53847
 *    - Opens browser → Microsoft login page (handles 2FA on their end)
 *    - Microsoft redirects back to localhost with an auth code
 *    - Code is exchanged for tokens using PKCE verifier (no client secret needed)
 *
 * 2. DEVICE CODE — For headless VMs without a browser (--device-code flag).
 *    - Requests a one-time code from Microsoft
 *    - User enters code at https://microsoft.com/devicelogin on any device
 *    - CLI polls Microsoft until the user completes authentication
 *
 * Both flows end with MSAL caching an access token + refresh token in the encrypted
 * cache (token-cache.js → crypto.js).
 *
 * IMPORTANT: MSAL v5 has a bug where the device code callback receives undefined values
 * when the server returns an error instead of a device code. The pre-flight check
 * (preflightDeviceCodeCheck) works around this by hitting the endpoint directly first to
 * get actionable error messages.
 */
import { createServer } from 'http';
import { URL } from 'url';
import { getScopes, getRedirectUri, getRedirectPort } from './msal-client.js';
import * as msal from '@azure/msal-node';

/**
 * Interactive login using PKCE with a localhost callback server.
 *
 * Flow order:
 *   1. Generate PKCE challenge/verifier pair (proves we're the same client)
 *   2. Build Microsoft login URL with challenge + requested scopes
 *   3. Start localhost HTTP server to catch the redirect
 *   4. Open browser to the login URL
 *   5. User authenticates (including 2FA) on Microsoft's page
 *   6. Microsoft redirects to localhost with an authorization code
 *   7. Exchange code + verifier for access/refresh tokens
 *   8. MSAL caches tokens via the cache plugin
 */
export async function interactiveLogin(msalClient, options = {}) {
  const scopes = options.scopes || getScopes();
  const redirectUri = getRedirectUri();
  const port = getRedirectPort();

  // Step 1: Generate PKCE codes — this is the "proof" that the client requesting the token
  // exchange is the same one that started the flow. Prevents auth code interception attacks
  // (RFC 7636).
  const cryptoProvider = new msal.CryptoProvider();
  const { verifier, challenge } = await cryptoProvider.generatePkceCodes();

  const authCodeUrlParameters = {
    scopes,
    redirectUri,
    codeChallenge: challenge,
    codeChallengeMethod: 'S256', // SHA-256 hash of the verifier
  };

  // Step 2: MSAL builds the full authorization URL including client_id, scopes,
  // challenge, response_type=code, etc.
  const authUrl = await msalClient.getAuthCodeUrl(authCodeUrlParameters);

  // Steps 3-7: Start server, open browser, wait for callback, exchange code
  return new Promise((resolve, reject) => {
    let authTimeout;

    const server = createServer(async (req, res) => {
      try {
        const url = new URL(req.url, `http://localhost:${port}`);

        if (url.pathname === '/callback') {
          const code = url.searchParams.get('code');
          const error = url.searchParams.get('error');

          if (error) {
            const errorDescription = url.searchParams.get('error_description') || error;
            res.writeHead(400, { 'Content-Type': 'text/html' });
            res.end(`<html><body><h2>Authentication failed</h2><p>${errorDescription}</p><p>You can close this window.</p></body></html>`);
            clearTimeout(authTimeout);
            closeServer(server);
            reject(new Error(errorDescription));
            return;
          }

          if (!code) {
            res.writeHead(400, { 'Content-Type': 'text/html' });
            res.end('<html><body><h2>No authorization code received</h2><p>You can close this window.</p></body></html>');
            clearTimeout(authTimeout);
            closeServer(server);
            reject(new Error('No authorization code in callback'));
            return;
          }

          // Step 7: Exchange the auth code for tokens. The verifier proves we're
          // the same client that generated the challenge.
          const tokenRequest = {
            code,
            scopes,
            redirectUri,
            codeVerifier: verifier,
          };

          const response = await msalClient.acquireTokenByCode(tokenRequest);

          res.writeHead(200, { 'Content-Type': 'text/html' });
          res.end('<html><body><h2>✓ Authentication successful!</h2><p>You can close this window and return to the terminal.</p></body></html>');
          clearTimeout(authTimeout);
          closeServer(server);
          resolve(response);
        } else {
          res.writeHead(404);
          res.end('Not found');
        }
      } catch (err) {
        res.writeHead(500, { 'Content-Type': 'text/html' });
        res.end(`<html><body><h2>Error</h2><p>${err.message}</p></body></html>`);
        clearTimeout(authTimeout);
        closeServer(server);
        reject(err);
      }
    });

    // Bind to 127.0.0.1 (loopback only) — never expose auth callback to the network
    server.listen(port, '127.0.0.1', () => {
      console.log(`\nOpening browser for Microsoft login...`);
      console.log(`If the browser doesn't open, go to:\n${authUrl}\n`);
      openBrowser(authUrl);
    });

    server.on('error', (err) => {
      clearTimeout(authTimeout);
      if (err.code === 'EADDRINUSE') {
        reject(new Error(`Port ${port} is in use. Close the other application or use --device-code instead.`));
      } else {
        reject(err);
      }
    });

    // Safety timeout — if user doesn't complete auth in 5 minutes, clean up
    authTimeout = setTimeout(() => {
      closeServer(server);
      reject(new Error('Authentication timed out after 5 minutes. Try again or use --device-code.'));
    }, 5 * 60 * 1000);
  });
}

/**
 * Device code login — for headless environments (VMs without a browser).
 *
 * Flow order:
 *   1. Pre-flight: Hit device code endpoint directly to catch config errors (MSAL v5
 *      swallows these errors — see preflightDeviceCodeCheck comments)
 *   2. If pre-flight detects authority mismatch, throw with correctTenant so the caller
 *      (auth.js) can retry with the right tenant
 *   3. Call MSAL acquireTokenByDeviceCode with our callback
 *   4. Callback displays the code + URL for the user
 *   5. User goes to microsoft.com/devicelogin on ANY device and enters the code
 *   6. MSAL polls Microsoft until auth completes
 *   7. Tokens are cached via the cache plugin
 *
 * @param {object} options - Options from CLI (verbose flag, etc.)
 */
export async function deviceCodeLogin(msalClient, options = {}) {
  const scopes = options.scopes || getScopes();

  // STEP 1: Pre-flight diagnostic. Why we do this: MSAL v5 has a bug where
  // `deviceCodeCallback` is called with { userCode: undefined, message: undefined, ... } when
  // the server returns an error response. MSAL destructures the error JSON looking for device
  // code fields and gets undefined for all of them. Our pre-flight catches the actual error.
  const clientId = msalClient.config.auth.clientId;
  const authority = msalClient.config.auth.authority
    || 'https://login.microsoftonline.com/common';
  const preflightResult = await preflightDeviceCodeCheck(clientId, authority, scopes, options);

  // STEP 2: If the pre-flight detected the wrong authority (e.g., personal account
  // app using /common instead of /consumers), signal the caller to retry.
  if (preflightResult?.correctTenant) {
    const err = new Error(`Authority mismatch — retrying with /${preflightResult.correctTenant}`);
    err.correctTenant = preflightResult.correctTenant;
    throw err;
  }

  // STEP 3: Proceed with MSAL device code flow.
  // We use a cancel flag instead of throwing in the callback because throwing
  // inside deviceCodeCallback causes a Node.js UV_HANDLE_CLOSING assertion crash.
  let deviceCodeFailed = false;

  const deviceCodeRequest = {
    scopes,
    cancel: false,
    deviceCodeCallback: (response) => {
      // If the callback receives undefined values, the device code request failed.
      // Set cancel flag to abort polling gracefully.
      if (!response.userCode && !response.message) {
        console.error('\n❌ Failed to obtain a device code from Microsoft.');
        console.error('   Run with --verbose for details.\n');
        deviceCodeFailed = true;
        deviceCodeRequest.cancel = true;
        return;
      }

      // Display the device code to the user
      console.log('\n' + '─'.repeat(50));
      console.log('📱 Device Code Authentication');
      console.log('─'.repeat(50));

      if (response.message) {
        // MSAL provides a pre-formatted message with code + URL
        console.log(response.message);
      } else {
        // Fallback: construct message manually
        const uri = response.verificationUri || 'https://microsoft.com/devicelogin';
        console.log(`To sign in, open a browser and go to: ${uri}`);
        console.log(`Enter the code: ${response.userCode}`);
      }

      console.log('─'.repeat(50) + '\n');
    },
  };

  try {
    return await msalClient.acquireTokenByDeviceCode(deviceCodeRequest);
  } catch (err) {
    if (deviceCodeFailed) {
      throw new Error(
        'Device code request failed — no code was returned by Microsoft. ' +
        'Verify your App Registration configuration (see docs/AZURE-SETUP.md).'
      );
    }
    throw err;
  }
}

/**
 * Pre-flight check: hit the device code endpoint directly via raw HTTP.
 *
 * Why this exists:
 *   MSAL v5's DeviceCodeClient.executePostRequestToDeviceCodeEndpoint() destructures the
 *   server response looking for { user_code, device_code, verification_uri, ... }. If the
 *   server returns an error response like { error: "invalid_request", ... }, all those fields
 *   are undefined. MSAL then calls deviceCodeCallback with undefined values and the user sees
 *   "undefined" instead of an actionable error message.
 *
 *   By hitting the endpoint directly first, we can:
 *   1. Show the actual AADSTS error code and description
 *   2. Auto-detect authority mismatches and correct them
 *   3. Provide targeted fix instructions for common misconfigurations
 *
 * Returns:
 *   - { correctTenant: 'consumers'|'organizations' } if authority auto-correction needed
 *   - undefined if the pre-flight passed (endpoint returned a valid device code)
 *   - Throws on non-recoverable errors
 */
async function preflightDeviceCodeCheck(clientId, authority, scopes, options) {
  const deviceCodeEndpoint = `${authority.replace(/\/$/, '')}/oauth2/v2.0/devicecode`;

  const body = new URLSearchParams({
    client_id: clientId,
    scope: scopes.join(' '),
  }).toString();

  try {
    const res = await fetch(deviceCodeEndpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body,
    });

    if (!res.ok) {
      const errBody = await res.json().catch(() => ({}));
      const desc = errBody.error_description || errBody.error || `HTTP ${res.status}`;
      const firstLine = desc.split(/\r?\n/)[0];

      // AUTHORITY AUTO-CORRECTION
      // AADSTS9002346: App is for personal accounts only → use /consumers
      // AADSTS50194: App is for org accounts only → use /organizations
      // The caller catches the correctTenant and retries with the right authority.
      if (desc.includes('AADSTS9002346') || desc.includes('/consumers')) {
        console.log('ℹ  App is configured for personal accounts — switching to /consumers endpoint.');
        return { correctTenant: 'consumers' };
      }
      if (desc.includes('AADSTS50194') || desc.includes('/organizations')) {
        console.log('ℹ  App is configured for organization accounts — switching to /organizations endpoint.');
        return { correctTenant: 'organizations' };
      }

      // NON-RECOVERABLE ERRORS — show guidance for common misconfigurations
      console.error(`\n❌ Microsoft rejected the device code request:`);
      console.error(`   ${firstLine}`);

      if (desc.includes('AADSTS700016') || desc.includes('not found in the directory')) {
        console.error('\n   Fix: The Application (client) ID was not found.');
        console.error('   Verify --client-id matches the value on your App Registration overview page.');
      } else if (desc.includes('AADSTS700038') || desc.includes('not a valid application')) {
        console.error('\n   Fix: The client ID is not a valid application identifier.');
        console.error('   Copy the exact Application (client) ID from App registrations → Overview.');
      } else if (desc.includes('AADSTS7000218') || errBody.error === 'unauthorized_client') {
        console.error('\n   Fix: In Microsoft Entra ID → App registrations → Authentication:');
        console.error('   Set "Allow public client flows" to Yes, then click Save.');
      } else if (errBody.error === 'invalid_client') {
        console.error('\n   Fix: Verify the --client-id matches the Application (client) ID');
        console.error('   in your App Registration overview page.');
      } else if (errBody.error === 'invalid_scope') {
        console.error('\n   Fix: Add the required API permissions (Mail.Read, Mail.ReadWrite,');
        console.error('   Calendars.Read, Calendars.ReadWrite, User.Read) under API permissions.');
      }
      if (options.verbose) {
        console.error('\n   Full error response:', JSON.stringify(errBody, null, 2));
      }
      console.error('');
      throw new Error(`Device code request failed: ${errBody.error || 'unknown'} — ${firstLine}`);
    }

    // If we get here, the endpoint returned 200 with a valid device code.
    // We discard it — MSAL will request its own. We just wanted to verify
    // the endpoint works before handing off to MSAL.
  } catch (err) {
    if (err.message.startsWith('Device code request failed:') || err.correctTenant) {
      throw err; // Re-throw our own errors
    }

    // Network error (DNS failure, timeout, etc.) — let MSAL try anyway.
    // The pre-flight is a best-effort diagnostic, not a gate.
    if (options.verbose) {
      console.error('Pre-flight check failed (non-fatal):', err.message);
    }
  }
  return undefined;
}

/**
 * Force-close an HTTP server and all its connections. server.close() alone only stops
 * accepting new connections — existing keep-alive connections keep the event loop alive
 * indefinitely.
 */
function closeServer(server) {
  if (server.closeAllConnections) {
    // Node.js 18.2+ — force-destroy all active sockets
    server.closeAllConnections();
  }
  server.close();
}

/**
 * Open a URL in the default browser (cross-platform).
 * Non-fatal if it fails — the URL is also printed to the console.
 */
async function openBrowser(url) {
  const { exec } = await import('child_process');
  const platform = process.platform;

  // Each OS has a different command for opening URLs
  let command;
  if (platform === 'darwin') {
    command = `open "${url}"`;
  } else if (platform === 'win32') {
    command = `start "" "${url}"`; // empty title required for start with quoted URL
  } else {
    command = `xdg-open "${url}"`; // Linux — requires xdg-utils
  }

  exec(command, (err) => {
    if (err) {
      // Non-fatal — user can manually navigate to the URL printed above
    }
  });
}
