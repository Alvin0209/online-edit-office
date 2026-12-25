import { spawn } from 'node:child_process';
import assert from 'node:assert/strict';
import { once } from 'node:events';

const requests = [
  '{bad',
  '[]',
  JSON.stringify({ jsonrpc: '1.0', id: 2, method: 'ping' }),
  JSON.stringify({ jsonrpc: '2.0', id: { bad: true }, method: 'ping' }),
  JSON.stringify({ jsonrpc: '2.0', id: 3, method: 'ping' }),
];

const child = spawn(process.execPath, ['apps/mcp/dist/index.js'], {
  cwd: new URL('..', import.meta.url),
  env: { ...process.env, OFFICE_API_TOKEN: '', OFFICE_USER_ID: '', MCP_READ_ONLY: '1' },
  stdio: ['pipe', 'pipe', 'ignore'],
});
let stdout = '';
child.stdout.setEncoding('utf8');
child.stdout.on('data', (chunk) => {
  stdout += chunk;
});
child.stdin.end(`${requests.join('\n')}\n`);
const [code] = await once(child, 'close');
assert.equal(code, 0);
const replies = stdout.trim().split(/\r?\n/).map((line) => JSON.parse(line));
assert.equal(replies.length, requests.length);
assert.equal(replies[0].error.code, -32700);
assert.equal(replies[1].error.code, -32600);
assert.equal(replies[2].error.code, -32600);
assert.equal(replies[3].error.code, -32600);
assert.equal(replies[4].error.code, -32603);
assert.match(replies[4].error.message, /认证失败/);
console.log(`MCP stdio smoke passed (${replies.length} fail-closed validation cases)`);
