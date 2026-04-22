#!/usr/bin/env bash
#
# Start the outlook-cli email and calendar channel for NanoClaw.
#
# Outputs JSONL events to stdout for NanoClaw to consume as a channel.
# Uses webhook mode for near-instant delivery, or fast-poll as fallback.
#
# Usage:
#   ./gateway.sh [--bin /path/to/outlook-cli] [options]
#
# Options:
#   --bin PATH           Path to outlook-cli binary (auto-detected if omitted)
#   --account ALIAS      Account alias (default: nanoclaw)
#   --folder FOLDER      Mail folder to watch (default: Inbox)
#   --mode MODE          Watch mode: webhook, fast-poll, or auto (default: auto)
#   --tunnel TYPE        Tunnel type: cloudflared, localtunnel, ngrok (default: cloudflared)
#   --no-calendar        Exclude calendar events (email-only mode)
#
# NanoClaw container config:
#   channels:
#     - name: outlook
#       type: process
#       command: /opt/outlook-cli/skill/nanoclaw/gateway.sh
#       format: jsonl
#
set -euo pipefail

BIN=""
ACCOUNT="nanoclaw"
FOLDER="Inbox"
MODE="auto"
TUNNEL="cloudflared"
NO_CALENDAR=false

while [[ $# -gt 0 ]]; do
    case $1 in
        --bin) BIN="$2"; shift 2 ;;
        --account) ACCOUNT="$2"; shift 2 ;;
        --folder) FOLDER="$2"; shift 2 ;;
        --mode) MODE="$2"; shift 2 ;;
        --tunnel) TUNNEL="$2"; shift 2 ;;
        --no-calendar) NO_CALENDAR=true; shift ;;
        *) echo "Unknown option: $1" >&2; exit 1 ;;
    esac
done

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

# ── Determine watch mode ───────────────────────────────────────────────────

if [[ "$MODE" == "auto" ]]; then
    if command -v "$TUNNEL" &>/dev/null; then
        MODE="webhook"
    else
        MODE="fast-poll"
        echo "⚠ $TUNNEL not found — using fast-poll mode (5s adaptive)" >&2
    fi
fi

# ── Build command arguments ────────────────────────────────────────────────

WATCH_ARGS=(
    watch
    --mode "$MODE"
    --jsonl
    --folder "$FOLDER"
    --account "$ACCOUNT"
    --heartbeat
)

if [[ "$NO_CALENDAR" == "true" ]]; then
    WATCH_ARGS+=(--no-calendar)
fi

if [[ "$MODE" == "webhook" ]]; then
    WATCH_ARGS+=(--tunnel "$TUNNEL")
elif [[ "$MODE" == "fast-poll" ]]; then
    WATCH_ARGS+=(--interval 10)
fi

# ── Start (all output to stdout as JSONL, status to stderr) ────────────────

echo "outlook-cli channel starting..." >&2
echo "  Binary:  $CLI" >&2
echo "  Mode:    $MODE" >&2
echo "  Account: $ACCOUNT" >&2
echo "  Folder:  $FOLDER" >&2

exec run_cli "${WATCH_ARGS[@]}"
