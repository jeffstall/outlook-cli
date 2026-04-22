/**
 * Tunnel manager — exposes a local port to the internet for webhook delivery.
 *
 * Microsoft Graph webhooks require a publicly-reachable HTTPS URL. This module
 * abstracts over multiple tunnel providers to expose the local webhook server:
 *
 *   - cloudflared (default): Cloudflare's free tunnel. No signup needed for
 *     quick tunnels. Provides *.trycloudflare.com URLs.
 *
 *   - localtunnel: NPM package, zero config. `npx localtunnel` under the hood.
 *     Provides *.loca.lt URLs.
 *
 *   - ngrok: Popular tunneling tool. Requires installation and optional signup
 *     for longer sessions.
 *
 * The tunnel is started as a child process. The public URL is parsed from stdout.
 * On shutdown, the child process is killed.
 */

import { spawn } from 'node:child_process';

/**
 * Start a tunnel to expose a local port.
 *
 * @param {object} options
 * @param {number} options.port - Local port to expose
 * @param {string} [options.type='cloudflared'] - Tunnel type: cloudflared, localtunnel, ngrok
 * @returns {{ url, close }} Public URL and shutdown function
 */
export async function startTunnel(options) {
  const { port, type = 'cloudflared' } = options;

  switch (type) {
    case 'cloudflared':
      return startCloudflared(port);
    case 'localtunnel':
      return startLocaltunnel(port);
    case 'ngrok':
      return startNgrok(port);
    default:
      throw new Error(`Unknown tunnel type: "${type}". Use: cloudflared, localtunnel, ngrok`);
  }
}

/**
 * Start a cloudflared quick tunnel.
 * Requires `cloudflared` to be installed and on PATH.
 * Quick tunnels don't require authentication — they provide a random
 * *.trycloudflare.com subdomain.
 */
async function startCloudflared(port) {
  const child = spawn('cloudflared', ['tunnel', '--url', `http://127.0.0.1:${port}`], {
    stdio: ['ignore', 'pipe', 'pipe'],
    windowsHide: true,
  });

  const url = await waitForUrl(child, /https:\/\/[^\s]+\.trycloudflare\.com/, 'cloudflared');

  return {
    url,
    close: () => killProcess(child),
  };
}

/**
 * Start a localtunnel tunnel.
 * Uses npx to run localtunnel — no global install needed.
 */
async function startLocaltunnel(port) {
  const child = spawn('npx', ['localtunnel', '--port', String(port)], {
    stdio: ['ignore', 'pipe', 'pipe'],
    shell: true,
    windowsHide: true,
  });

  const url = await waitForUrl(child, /https:\/\/[^\s]+\.loca\.lt/, 'localtunnel');

  return {
    url,
    close: () => killProcess(child),
  };
}

/**
 * Start an ngrok tunnel.
 * Requires `ngrok` to be installed and on PATH.
 */
async function startNgrok(port) {
  const child = spawn('ngrok', ['http', String(port), '--log', 'stdout'], {
    stdio: ['ignore', 'pipe', 'pipe'],
    windowsHide: true,
  });

  const url = await waitForUrl(child, /https:\/\/[^\s]+\.ngrok[^\s]*/, 'ngrok');

  return {
    url,
    close: () => killProcess(child),
  };
}

/**
 * Wait for the tunnel process to print a public URL.
 * Times out after 30 seconds if no URL is found.
 */
function waitForUrl(child, urlPattern, tunnelName) {
  return new Promise((resolve, reject) => {
    let output = '';
    const timeout = setTimeout(() => {
      killProcess(child);
      reject(new Error(
        `Timed out waiting for ${tunnelName} to start.\n` +
        `Make sure '${tunnelName}' is installed and available on PATH.\n` +
        `Output so far: ${output.substring(0, 500)}`
      ));
    }, 30000);

    const onData = (data) => {
      output += data.toString();
      const match = output.match(urlPattern);
      if (match) {
        clearTimeout(timeout);
        child.stdout.removeListener('data', onData);
        child.stderr.removeListener('data', onData);
        resolve(match[0]);
      }
    };

    child.stdout.on('data', onData);
    child.stderr.on('data', onData);

    child.on('error', (err) => {
      clearTimeout(timeout);
      if (err.code === 'ENOENT') {
        reject(new Error(
          `'${tunnelName}' is not installed or not on PATH.\n` +
          tunnelInstallHelp(tunnelName)
        ));
      } else {
        reject(new Error(`Failed to start ${tunnelName}: ${err.message}`));
      }
    });

    child.on('exit', (code) => {
      clearTimeout(timeout);
      if (code !== null && code !== 0) {
        reject(new Error(
          `${tunnelName} exited with code ${code}.\n` +
          `Output: ${output.substring(0, 500)}`
        ));
      }
    });
  });
}

function killProcess(child) {
  try {
    if (!child.killed) {
      child.kill('SIGTERM');

      // Force kill after 5 seconds if it doesn't exit
      setTimeout(() => {
        if (!child.killed) child.kill('SIGKILL');
      }, 5000).unref();
    }
  } catch {
    // Process may already be dead
  }
}

function tunnelInstallHelp(name) {
  switch (name) {
    case 'cloudflared':
      return 'Install cloudflared:\n' +
        '  Windows: winget install --id Cloudflare.cloudflared\n' +
        '  macOS:   brew install cloudflare/cloudflare/cloudflared\n' +
        '  Linux:   https://developers.cloudflare.com/cloudflare-one/connections/connect-apps/install-and-setup/installation/';
    case 'ngrok':
      return 'Install ngrok:\n' +
        '  Windows: winget install --id Ngrok.Ngrok\n' +
        '  macOS:   brew install ngrok\n' +
        '  Linux:   https://ngrok.com/download';
    case 'localtunnel':
      return 'localtunnel is installed automatically via npx.\n' +
        'Make sure Node.js and npm/npx are available on PATH.';
    default:
      return '';
  }
}
