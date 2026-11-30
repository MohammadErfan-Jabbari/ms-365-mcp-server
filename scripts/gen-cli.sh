#!/usr/bin/env bash
# Generates the read-only command-line client for ms-365-mcp-server via mcporter.
#
# Why: Callers and agent skills can invoke a plain one-shot CLI with JSON output
# rather than speaking MCP directly. Checking in cli/ms365.ts makes tool-surface
# changes visible in code review while keeping the bundled bin/ms365.mjs reproducible.
#
# What: Starts scripts/ms365-mcp-stdio against an empty temporary token cache from
# `/` (so no host or worktree path is embedded) and has pinned mcporter (in
# cli/package.json) generate cli/ms365.ts and bin/ms365.mjs.
#
# How it can fail: Exits non-zero if dist/index.js is not built, cli/node_modules
# is missing (`npm ci --prefix cli`), scripts/ms365-mcp-stdio is not executable,
# or mcporter fails to inspect the stdio server.
set -euo pipefail

repo=$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)
mcporter="$repo/cli/node_modules/.bin/mcporter"
stdio="$repo/scripts/ms365-mcp-stdio"

if [[ ! -f "$repo/dist/index.js" ]]; then
  echo "gen-cli: $repo/dist/index.js not found; run npm run generate && npm run build" >&2
  exit 1
fi
if [[ ! -x "$mcporter" ]]; then
  echo "gen-cli: $mcporter not found; run npm ci --prefix cli" >&2
  exit 1
fi
if [[ ! -x "$stdio" ]]; then
  echo "gen-cli: $stdio not executable" >&2
  exit 1
fi

default_scopes="User.Read Mail.Read MailboxSettings.Read Calendars.Read OnlineMeetings.Read Chat.Read ChatMember.Read Team.ReadBasic.All Channel.ReadBasic.All ChannelMessage.Read.All Files.Read Tasks.Read Notes.Read Contacts.Read People.Read"
scopes="${MS365_MCP_ALLOWED_SCOPES:-$default_scopes}"

tmp_state=$(mktemp -d)
trap 'rm -rf "$tmp_state"' EXIT

mkdir -p "$repo/bin" "$repo/cli"

# Run from `/` so mcporter never embeds a developer or worktree directory in cli/ms365.ts.
(
  cd /
  unset HTTPS_PROXY HTTP_PROXY https_proxy http_proxy ALL_PROXY all_proxy
  unset MS365_MCP_OAUTH_TOKEN MS365_MCP_EXPECTED_USERNAME MS365_MCP_EXPECTED_HOME_ACCOUNT_ID
  PATH="$repo/scripts:$PATH" \
  MS365_MCP_USE_KEYTAR=0 \
  MS365_MCP_TOKEN_CACHE_PATH="$tmp_state/token-cache.json" \
  MS365_MCP_SELECTED_ACCOUNT_PATH="$tmp_state/selected-account.json" \
  MS365_MCP_ALLOWED_SCOPES="$scopes" \
  "$mcporter" generate-cli \
    --server '{"name":"ms365","command":{"kind":"stdio","command":"ms365-mcp-stdio","args":[]}}' \
    --runtime node \
    --output "$repo/cli/ms365.ts" \
    --bundle "$repo/bin/ms365.mjs"
)
