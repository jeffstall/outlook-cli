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
export async function deviceCodeLogin(msalClient) {
  const scopes = getScopes();

  const deviceCodeRequest = {
    scopes,
    deviceCodeCallback: (response) => {
      console.log('\n' + '─'.repeat(50));
      console.log('📱 Device Code Authentication');
      console.log('─'.repeat(50));
      console.log(response.message);
      console.log('─'.repeat(50) + '\n');
    },
  };

  return msalClient.acquireTokenByDeviceCode(deviceCodeRequest);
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
