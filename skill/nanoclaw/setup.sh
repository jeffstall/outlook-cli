#!/usr/bin/env bash
#
# Setup outlook-cli for NanoClaw container integration.
#
# Usage:
#   ./setup.sh --client-id YOUR_CLIENT_ID [--bin /path/to/outlook-cli] [options]
#
# Options:
#   --client-id ID       Azure App Registration client ID (required)
#   --bin PATH           Path to outlook-cli binary (auto-detected if omitted)
#   --account ALIAS      Account alias (default: nanoclaw)
#   --tenant TENANT      Azure tenant (default: common)
#   --passphrase PASS    Token cache passphrase (recommended for containers)
#
# This script is designed to run inside a NanoClaw container during setup.
# It uses device code flow since containers typically don't have a browser.
#
set -euo pipefail

CLIENT_ID=""
BIN=""
ACCOUNT="nanoclaw"
TENANT="common"
PASSPHRASE=""

while [[ $# -gt 0 ]]; do
    case $1 in
        --client-id) CLIENT_ID="$2"; shift 2 ;;
        --bin) BIN="$2"; shift 2 ;;
        --account) ACCOUNT="$2"; shift 2 ;;
        --tenant) TENANT="$2"; shift 2 ;;
        --passphrase) PASSPHRASE="$2"; shift 2 ;;
        *) echo "Unknown option: $1" >&2; exit 1 ;;
    esac
done

if [[ -z "$CLIENT_ID" ]]; then
    CLIENT_ID="${OUTLOOK_CLI_CLIENT_ID:-}"
fi

if [[ -z "$CLIENT_ID" ]]; then
    echo "Error: --client-id or OUTLOOK_CLI_CLIENT_ID is required" >&2
    exit 1
fi

# Set passphrase for consistent encryption in containers
if [[ -n "$PASSPHRASE" ]]; then
    export OUTLOOK_CLI_PASSPHRASE="$PASSPHRASE"
elif [[ -z "${OUTLOOK_CLI_PASSPHRASE:-}" ]]; then
    echo "⚠ Warning: OUTLOOK_CLI_PASSPHRASE not set. Token cache encryption will use" >&2
    echo "  a machine-derived key that may change across container restarts." >&2
    echo "  Set --passphrase or OUTLOOK_CLI_PASSPHRASE for reliable persistence." >&2
fi

# ── Resolve outlook-cli binary ──────────────────────────────────────────────

find_outlook_cli() {
    if [[ -n "$BIN" ]]; then
        if [[ -x "$BIN" ]] || [[ -f "$BIN" ]]; then echo "$BIN"; return; fi
        echo "Error: outlook-cli not found at: $BIN" >&2; exit 1
    fi
    if command -v outlook-cli &>/dev/null; then command -v outlook-cli; return; fi
    if [[ -n "${OUTLOOK_CLI_BIN:-}" ]] && [[ -f "$OUTLOOK_CLI_BIN" ]]; then echo "$OUTLOOK_CLI_BIN"; return; fi

    local script_dir="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
    for c in "/usr/local/bin/outlook-cli" "/opt/outlook-cli/bin/outlook-cli.js" "$script_dir/../../publish/linux-x64/outlook-cli" "$script_dir/../../bin/outlook-cli.js"; do
        if [[ -f "$c" ]]; then echo "$c"; return; fi
    done
    echo "Error: outlook-cli not found. Set --bin or OUTLOOK_CLI_BIN." >&2; exit 1
}

CLI=$(find_outlook_cli)

run_cli() {
    if [[ "$CLI" == *.js ]]; then node "$CLI" "$@"; else "$CLI" "$@"; fi
}

echo ""
echo "╔══════════════════════════════════════════════════╗"
echo "║   outlook-cli — NanoClaw Container Setup         ║"
echo "╚══════════════════════════════════════════════════╝"
echo ""
echo "Binary: $CLI"
echo ""

# ── Step 1: Verify ──────────────────────────────────────────────────────────

echo "Step 1/3: Verifying outlook-cli..."
VERSION=$(run_cli --version 2>&1) || { echo "Error: outlook-cli failed to run"; exit 1; }
echo "  ✓ outlook-cli $VERSION"

# ── Step 2: Configure account ───────────────────────────────────────────────

echo "Step 2/3: Configuring account '$ACCOUNT'..."
run_cli account add "$ACCOUNT" --client-id "$CLIENT_ID" --tenant "$TENANT" 2>&1 || true
echo "  ✓ Account '$ACCOUNT' configured"

# ── Step 3: Authenticate (device code — containers have no browser) ────────

echo "Step 3/3: Authenticating via device code..."
echo "  Follow the instructions below to complete authentication:"
echo ""

run_cli auth login --account "$ACCOUNT" --device-code || {
    echo "Error: Authentication failed" >&2
    exit 1
}
echo "  ✓ Authenticated"

# ── Done ────────────────────────────────────────────────────────────────────

echo ""
echo "═══════════════════════════════════════════════════"
echo "  Setup complete!"
echo "═══════════════════════════════════════════════════"
echo ""
echo "Start the NanoClaw email channel:"
echo "  ./skill/nanoclaw/gateway.sh --bin \"$CLI\""
echo ""
echo "Or add to your NanoClaw container config:"
echo "  channels:"
echo "    - name: outlook"
echo "      type: process"
echo "      command: /opt/outlook-cli/skill/nanoclaw/gateway.sh"
echo "      format: jsonl"
echo ""
