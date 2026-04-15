#!/usr/bin/env bash
#
# Setup outlook-cli for OpenClaw gateway integration.
#
# Usage:
#   ./setup.sh --client-id YOUR_CLIENT_ID [--bin /path/to/outlook-cli] [options]
#
# Options:
#   --client-id ID       Azure App Registration client ID (required)
#   --bin PATH           Path to outlook-cli binary (auto-detected if omitted)
#   --account ALIAS      Account alias (default: openclaw)
#   --tenant TENANT      Azure tenant (default: common)
#   --device-code        Use device code flow (for headless servers)
#   --skip-tunnel        Skip cloudflared check
#
set -euo pipefail

CLIENT_ID=""
BIN=""
ACCOUNT="openclaw"
TENANT="common"
DEVICE_CODE=false
SKIP_TUNNEL=false

while [[ $# -gt 0 ]]; do
    case $1 in
        --client-id) CLIENT_ID="$2"; shift 2 ;;
        --bin) BIN="$2"; shift 2 ;;
        --account) ACCOUNT="$2"; shift 2 ;;
        --tenant) TENANT="$2"; shift 2 ;;
        --device-code) DEVICE_CODE=true; shift ;;
        --skip-tunnel) SKIP_TUNNEL=true; shift ;;
        *) echo "Unknown option: $1" >&2; exit 1 ;;
    esac
done

if [[ -z "$CLIENT_ID" ]]; then
    echo "Error: --client-id is required" >&2
    echo "Usage: ./setup.sh --client-id YOUR_CLIENT_ID [--bin /path/to/outlook-cli]" >&2
    exit 1
fi

# ── Resolve outlook-cli binary ──────────────────────────────────────────────

find_outlook_cli() {
    if [[ -n "$BIN" ]]; then
        if [[ -x "$BIN" ]] || [[ -f "$BIN" ]]; then
            echo "$BIN"
            return
        fi
        echo "Error: outlook-cli not found at: $BIN" >&2
        exit 1
    fi

    # Check PATH
    if command -v outlook-cli &>/dev/null; then
        command -v outlook-cli
        return
    fi

    # Check OUTLOOK_CLI_BIN env var
    if [[ -n "${OUTLOOK_CLI_BIN:-}" ]] && [[ -f "$OUTLOOK_CLI_BIN" ]]; then
        echo "$OUTLOOK_CLI_BIN"
        return
    fi

    # Check relative to this script
    local script_dir="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
    local candidates=(
        "$script_dir/../../publish/linux-x64/outlook-cli"
        "$script_dir/../../publish/osx-arm64/outlook-cli"
        "$script_dir/../../bin/outlook-cli.js"
    )
    for c in "${candidates[@]}"; do
        if [[ -f "$c" ]]; then
            echo "$(cd "$(dirname "$c")" && pwd)/$(basename "$c")"
            return
        fi
    done

    echo "Error: outlook-cli not found." >&2
    echo "  Provide the path with --bin /path/to/outlook-cli" >&2
    echo "  Or set OUTLOOK_CLI_BIN environment variable" >&2
    exit 1
}

CLI=$(find_outlook_cli)

# Determine if Node.js entry point
run_cli() {
    if [[ "$CLI" == *.js ]]; then
        node "$CLI" "$@"
    else
        "$CLI" "$@"
    fi
}

echo ""
echo "╔══════════════════════════════════════════════════╗"
echo "║   outlook-cli — OpenClaw Gateway Setup           ║"
echo "╚══════════════════════════════════════════════════╝"
echo ""
echo "Binary: $CLI"
echo ""

# ── Step 1: Verify ──────────────────────────────────────────────────────────

echo "Step 1/4: Verifying outlook-cli..."
VERSION=$(run_cli --version 2>&1) || { echo "Error: outlook-cli failed to run"; exit 1; }
echo "  ✓ outlook-cli $VERSION"

# ── Step 2: Configure account ───────────────────────────────────────────────

echo "Step 2/4: Configuring account '$ACCOUNT'..."
run_cli account add "$ACCOUNT" --client-id "$CLIENT_ID" --tenant "$TENANT" 2>&1 || true
echo "  ✓ Account '$ACCOUNT' configured"

# ── Step 3: Authenticate ───────────────────────────────────────────────────

echo "Step 3/4: Authenticating..."
AUTH_ARGS=(auth login --account "$ACCOUNT")
if $DEVICE_CODE; then
    AUTH_ARGS+=(--device-code)
    echo "  Using device code flow:"
fi

run_cli "${AUTH_ARGS[@]}" || { echo "Error: Authentication failed"; exit 1; }
echo "  ✓ Authenticated"

# ── Step 4: Verify ──────────────────────────────────────────────────────────

echo "Step 4/4: Verifying Microsoft Graph access..."
run_cli auth status --account "$ACCOUNT" --json >/dev/null 2>&1 || { echo "Error: Graph access check failed"; exit 1; }
echo "  ✓ Microsoft Graph access confirmed"

# ── Check for cloudflared ──────────────────────────────────────────────────

if ! $SKIP_TUNNEL; then
    echo ""
    echo "Checking for cloudflared (needed for webhook mode)..."
    if command -v cloudflared &>/dev/null; then
        echo "  ✓ cloudflared found: $(command -v cloudflared)"
        echo "  Gateway will use webhook mode (near-instant notifications)"
    else
        echo "  ⚠ cloudflared not found"
        echo "  Gateway will use fast-poll mode (5-second adaptive polling)"
        echo ""
        echo "  To enable webhook mode (recommended for production):"
        if [[ "$(uname)" == "Darwin" ]]; then
            echo "    brew install cloudflare/cloudflare/cloudflared"
        else
            echo "    See: https://developers.cloudflare.com/cloudflare-one/connections/connect-apps/install-and-setup/"
        fi
    fi
fi

# ── Done ────────────────────────────────────────────────────────────────────

echo ""
echo "═══════════════════════════════════════════════════"
echo "  Setup complete!"
echo "═══════════════════════════════════════════════════"
echo ""
echo "Start the OpenClaw email gateway:"
echo "  ./skill/openclaw/gateway.sh --bin \"$CLI\""
echo ""
