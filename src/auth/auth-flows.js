import { createServer } from 'http';
import { URL } from 'url';
import { getScopes, getRedirectUri, getRedirectPort } from './msal-client.js';
import * as msal from '@azure/msal-node';

/**
 * Interactive login using PKCE with a localhost callback server.
 * Opens the browser for Microsoft login (handles 2FA on their page).
 */
export async function interactiveLogin(msalClient) {
  const scopes = getScopes();
  const redirectUri = getRedirectUri();
  const port = getRedirectPort();

  // Generate PKCE codes
  const cryptoProvider = new msal.CryptoProvider();
  const { verifier, challenge } = await cryptoProvider.generatePkceCodes();

  const authCodeUrlParameters = {
    scopes,
    redirectUri,
    codeChallenge: challenge,
    codeChallengeMethod: 'S256',
  };

  const authUrl = await msalClient.getAuthCodeUrl(authCodeUrlParameters);

  // Start localhost server to receive the callback
  return new Promise((resolve, reject) => {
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
            server.close();
            reject(new Error(errorDescription));
            return;
          }

          if (!code) {
            res.writeHead(400, { 'Content-Type': 'text/html' });
            res.end('<html><body><h2>No authorization code received</h2><p>You can close this window.</p></body></html>');
            server.close();
            reject(new Error('No authorization code in callback'));
            return;
          }

          // Exchange code for tokens
          const tokenRequest = {
            code,
            scopes,
            redirectUri,
            codeVerifier: verifier,
          };

          const response = await msalClient.acquireTokenByCode(tokenRequest);

          res.writeHead(200, { 'Content-Type': 'text/html' });
          res.end('<html><body><h2>✓ Authentication successful!</h2><p>You can close this window and return to the terminal.</p></body></html>');
          server.close();
          resolve(response);
        } else {
          res.writeHead(404);
          res.end('Not found');
        }
      } catch (err) {
        res.writeHead(500, { 'Content-Type': 'text/html' });
        res.end(`<html><body><h2>Error</h2><p>${err.message}</p></body></html>`);
        server.close();
        reject(err);
      }
    });

    server.listen(port, '127.0.0.1', () => {
      console.log(`\nOpening browser for Microsoft login...`);
      console.log(`If the browser doesn't open, go to:\n${authUrl}\n`);
      openBrowser(authUrl);
    });

    server.on('error', (err) => {
      if (err.code === 'EADDRINUSE') {
        reject(new Error(`Port ${port} is in use. Close the other application or use --device-code instead.`));
      } else {
        reject(err);
      }
    });

    // Timeout after 5 minutes
    setTimeout(() => {
      server.close();
      reject(new Error('Authentication timed out after 5 minutes. Try again or use --device-code.'));
    }, 5 * 60 * 1000);
  });
}

/**
 * Device code login — for headless environments (VMs without browser).
 * User goes to https://microsoft.com/devicelogin on any device and enters the code.
 */
export async function deviceCodeLogin(msalClient, options = {}) {
  const scopes = getScopes();

  // Pre-flight: test the device code endpoint directly to get actionable
  // error messages if the App Registration is misconfigured. MSAL swallows
  // the server error and calls the callback with undefined values instead.
  const clientId = msalClient.config.auth.clientId;
  const authority = msalClient.config.auth.authority
    || 'https://login.microsoftonline.com/common';
  const preflightResult = await preflightDeviceCodeCheck(clientId, authority, scopes, options);

  // If pre-flight detected the wrong authority, signal the caller to retry
  // with the correct tenant.
  if (preflightResult?.correctTenant) {
    const err = new Error(`Authority mismatch — retrying with /${preflightResult.correctTenant}`);
    err.correctTenant = preflightResult.correctTenant;
    throw err;
  }

  // Proceed with MSAL device code flow
  let deviceCodeFailed = false;

  const deviceCodeRequest = {
    scopes,
    cancel: false,
    deviceCodeCallback: (response) => {
      if (!response.userCode && !response.message) {
        console.error('\n❌ Failed to obtain a device code from Microsoft.');
        console.error('   Run with --verbose for details.\n');
        deviceCodeFailed = true;
        deviceCodeRequest.cancel = true;
        return;
      }

      console.log('\n' + '─'.repeat(50));
      console.log('📱 Device Code Authentication');
      console.log('─'.repeat(50));

      if (response.message) {
        console.log(response.message);
      } else {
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
 * Pre-flight check: hit the device code endpoint directly to catch
 * configuration errors before MSAL swallows them.
 *
 * Returns { correctTenant } if authority auto-correction is needed,
 * or undefined if the pre-flight passed.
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

      // Auto-correct authority for personal vs. org account mismatch
      if (desc.includes('AADSTS9002346') || desc.includes('/consumers')) {
        console.log('ℹ  App is configured for personal accounts — switching to /consumers endpoint.');
        return { correctTenant: 'consumers' };
      }
      if (desc.includes('AADSTS50194') || desc.includes('/organizations')) {
        console.log('ℹ  App is configured for organization accounts — switching to /organizations endpoint.');
        return { correctTenant: 'organizations' };
      }

      // Non-recoverable errors — show guidance and throw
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
  } catch (err) {
    if (err.message.startsWith('Device code request failed:') || err.correctTenant) {
      throw err;
    }
    // Network error — let MSAL try anyway
    if (options.verbose) {
      console.error('Pre-flight check failed (non-fatal):', err.message);
    }
  }
  return undefined;
}

/**
 * Open URL in the default browser (cross-platform).
 */
async function openBrowser(url) {
  const { exec } = await import('child_process');
  const platform = process.platform;

  let command;
  if (platform === 'darwin') {
    command = `open "${url}"`;
  } else if (platform === 'win32') {
    command = `start "" "${url}"`;
  } else {
    command = `xdg-open "${url}"`;
  }

  exec(command, (err) => {
    if (err) {
      // Non-fatal — user can manually navigate to the URL
    }
  });
}
