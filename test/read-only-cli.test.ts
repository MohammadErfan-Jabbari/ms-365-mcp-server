/**
 * Tests for the generated read-only mcporter CLI client (`cli/ms365.ts`, `bin/ms365.mjs`)
 * and its stdio launcher (`scripts/ms365-mcp-stdio`).
 *
 * Why: Guarantees the read-only CLI ships zero write/send/delete tools, zero hardcoded
 * host paths, and works end to end against a local mock Graph server over stdio.
 */
import { execFile } from 'node:child_process';
import { existsSync, readFileSync, mkdtempSync, rmSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import { describe, expect, it } from 'vitest';

const execFileAsync = promisify(execFile);
const REPO_ROOT = path.resolve(import.meta.dirname, '..');
const GEN_SCRIPT = path.join(REPO_ROOT, 'scripts', 'gen-cli.sh');
const STDIO_SCRIPT = path.join(REPO_ROOT, 'scripts', 'ms365-mcp-stdio');
const CLI_SOURCE = path.join(REPO_ROOT, 'cli', 'ms365.ts');
const CLI_BUNDLE = path.join(REPO_ROOT, 'bin', 'ms365.mjs');

const DEFAULT_READ_ONLY_SCOPES = [
  'User.Read',
  'Mail.Read',
  'MailboxSettings.Read',
  'Calendars.Read',
  'OnlineMeetings.Read',
  'Chat.Read',
  'ChatMember.Read',
  'Team.ReadBasic.All',
  'Channel.ReadBasic.All',
  'ChannelMessage.Read.All',
  'Files.Read',
  'Tasks.Read',
  'Notes.Read',
  'Contacts.Read',
  'People.Read',
].join(' ');

function buildCleanEnv(
  stateDir: string,
  extra: Record<string, string> = {}
): Record<string, string | undefined> {
  const env: Record<string, string | undefined> = {
    ...process.env,
    PATH: `${path.join(REPO_ROOT, 'scripts')}:${process.env.PATH ?? ''}`,
    MS365_MCP_USE_KEYTAR: '0',
    MS365_MCP_TOKEN_CACHE_PATH: path.join(stateDir, 'token-cache.json'),
    MS365_MCP_SELECTED_ACCOUNT_PATH: path.join(stateDir, 'selected-account.json'),
    MS365_MCP_ALLOWED_SCOPES: DEFAULT_READ_ONLY_SCOPES,
    ...extra,
  };
  for (const key of [
    'HTTP_PROXY',
    'HTTPS_PROXY',
    'http_proxy',
    'https_proxy',
    'ALL_PROXY',
    'all_proxy',
    'MS365_MCP_EXPECTED_USERNAME',
    'MS365_MCP_EXPECTED_HOME_ACCOUNT_ID',
  ]) {
    delete env[key];
  }
  if (!('MS365_MCP_OAUTH_TOKEN' in extra)) {
    delete env.MS365_MCP_OAUTH_TOKEN;
  }
  return env;
}

describe('read-only mcporter CLI', () => {
  it('ships gen-cli.sh, ms365-mcp-stdio, and portable generated cli/ms365.ts', () => {
    expect(existsSync(GEN_SCRIPT)).toBe(true);
    expect(existsSync(STDIO_SCRIPT)).toBe(true);
    expect(existsSync(CLI_SOURCE)).toBe(true);

    const src = readFileSync(CLI_SOURCE, 'utf8');
    // Must never embed developer home directories or worktree paths in embeddedServer
    const embeddedMatch = src.match(/const embeddedServer = (\{[\s\S]*?\}) as const;/);
    expect(embeddedMatch).not.toBeNull();
    expect(embeddedMatch![1]).not.toMatch(/\/(home|Users)\/[a-zA-Z0-9._-]+\//);
    expect(embeddedMatch![1]).toContain('"command": "ms365-mcp-stdio"');
    expect(embeddedMatch![1]).toContain('"cwd": "/"');

    // Parse all generated tool names and assert core read tools exist and zero write tools exist
    const toolsMatch = src.match(/const generatorTools = (\[[\s\S]*?\]) as const;/);
    expect(toolsMatch).not.toBeNull();
    const tools = JSON.parse(toolsMatch![1]) as Array<{ name: string }>;
    const names = tools.map((t) => t.name);

    for (const required of [
      'list-mail-messages',
      'get-calendar-view',
      'list-chats',
      'list-chat-messages',
      'list-joined-teams',
      'list-channel-messages',
    ]) {
      expect(names).toContain(required);
    }

    const writePattern =
      /^(send|create|delete|update|move|reply|forward|remove|patch|post|upload|set|add|archive|mark)-/;
    const mutatingTools = names.filter((n) => writePattern.test(n));
    expect(mutatingTools).toEqual([]);
  });

  it('returns JSON from verify-login and rejects write commands on the bundled CLI', async () => {
    expect(existsSync(CLI_BUNDLE)).toBe(true);
    const stateDir = mkdtempSync(path.join(tmpdir(), 'ms365-cli-test-'));
    try {
      const env = buildCleanEnv(stateDir);
      const { stdout } = await execFileAsync('node', [CLI_BUNDLE, 'verify-login', '-o', 'json'], {
        env,
        timeout: 20_000,
      });
      const parsed = JSON.parse(stdout);
      expect(parsed).toMatchObject({ success: false });

      await expect(
        execFileAsync('node', [CLI_BUNDLE, 'send-mail', '-o', 'json'], {
          env,
          timeout: 20_000,
        })
      ).rejects.toThrow();
    } finally {
      rmSync(stateDir, { recursive: true, force: true });
    }
  }, 30_000);

  it('reads mocked Graph messages end to end through the bundled CLI', async () => {
    expect(existsSync(CLI_BUNDLE)).toBe(true);
    const stateDir = mkdtempSync(path.join(tmpdir(), 'ms365-cli-mock-'));
    const server = createServer((req, res) => {
      if (req.url?.startsWith('/v1.0/me/messages')) {
        res.writeHead(200, { 'content-type': 'application/json' });
        res.end(
          JSON.stringify({
            value: [
              {
                id: 'msg-1',
                subject: 'Test seminar reminder',
                from: { emailAddress: { name: 'Seminar Bot', address: 'seminar@example.test' } },
                receivedDateTime: '2026-11-30T10:00:00Z',
              },
            ],
          })
        );
        return;
      }
      if (req.url?.startsWith('/v1.0/me/chats')) {
        res.writeHead(200, { 'content-type': 'application/json' });
        res.end(
          JSON.stringify({
            value: [
              {
                id: 'chat-1',
                chatType: 'oneOnOne',
                lastUpdatedDateTime: '2026-11-30T10:00:00Z',
              },
            ],
          })
        );
        return;
      }
      res.writeHead(404, { 'content-type': 'application/json' });
      res.end(JSON.stringify({ error: { code: 'NotFound', message: req.url } }));
    });

    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
    const address = server.address();
    const port = typeof address === 'object' && address ? address.port : 0;

    try {
      const env = buildCleanEnv(stateDir, {
        MS365_MCP_GRAPH_BASE_URL: `http://127.0.0.1:${port}`,
        MS365_MCP_OAUTH_TOKEN: 'fake-test-token',
      });

      const { stdout } = await execFileAsync(
        'node',
        [CLI_BUNDLE, 'list-mail-messages', '--top', '2', '-o', 'json'],
        { env, timeout: 20_000 }
      );
      const parsed = JSON.parse(stdout);
      expect(parsed.value).toHaveLength(1);
      expect(parsed.value[0].subject).toBe('Test seminar reminder');

      const chatsRes = await execFileAsync(
        'node',
        [CLI_BUNDLE, 'list-chats', '--top', '5', '-o', 'json'],
        { env, timeout: 20_000 }
      );
      const chatsParsed = JSON.parse(chatsRes.stdout);
      expect(chatsParsed.value).toHaveLength(1);
      expect(chatsParsed.value[0].id).toBe('chat-1');
    } finally {
      server.close();
      rmSync(stateDir, { recursive: true, force: true });
    }
  }, 30_000);
});
