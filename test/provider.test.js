import assert from 'node:assert/strict';
import { once } from 'node:events';
import { mkdtemp, mkdir, rm, symlink, writeFile } from 'node:fs/promises';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { createStudioServer } from '../server.mjs';
import { renderManifest } from '../manifest.mjs';

const owner = 'synthetic-studio-key-for-tests-only';
const upstreamKey = 'synthetic-upstream-key-for-tests-only';

async function listen(t, server) {
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise((resolve) => {
    server.close(resolve);
    server.closeAllConnections();
  }));
  return `http://127.0.0.1:${server.address().port}`;
}

function generate(origin, data, headers = {}, options = {}) {
  return fetch(`${origin}/api/generate`, {
    method: 'POST', headers: { 'Content-Type': 'application/json', ...headers },
    body: JSON.stringify(data), ...options,
  });
}

async function bodyOf(req) {
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  return JSON.parse(Buffer.concat(chunks).toString('utf8'));
}

function openWebUIEnv(origin) {
  return {
    STUDIO_PROVIDER: 'open-webui', STUDIO_KEY: owner,
    OPEN_WEBUI_BASE_URL: origin, OPEN_WEBUI_MODEL: 'excel-studio', OPEN_WEBUI_API_KEY: upstreamKey,
  };
}

test('generation defaults off and public demo overrides valid provider settings', async (t) => {
  let calls = 0;
  const upstream = await listen(t, createServer((req, res) => { calls++; res.end(); }));
  for (const env of [{}, { ...openWebUIEnv(upstream), STUDIO_MODE: 'preview' },
    { ...openWebUIEnv(upstream), STUDIO_KEY: upstreamKey }, { ...openWebUIEnv(upstream), OPEN_WEBUI_API_KEY: '' },
    { ...openWebUIEnv(upstream), OPEN_WEBUI_API_KEY: `${owner}\n` },
    { STUDIO_PROVIDER: 'ollama', OLLAMA_BASE_URL: 'https://remote.example', STUDIO_KEY: owner }]) {
    const origin = await listen(t, await createStudioServer({ env }));
    const status = await (await fetch(`${origin}/api/status`)).json();
    assert.equal(status.enabled, false);
    assert.equal(status.provider, null);
    assert.equal((await generate(origin, { prompt: 'hello' }, { 'x-studio-key': owner })).status, 503);
  }
  assert.equal(calls, 0);
});

test('Open WebUI accepts only an owner-authenticated prompt and streams plain content', { timeout: 5_000 }, async (t) => {
  const upstream = createServer(async (req, res) => {
    const payload = await bodyOf(req);
    upstream.emit('capture', req.url, req.headers, payload);
    res.writeHead(200, { 'Content-Type': 'text/event-stream' });
    res.write(': comment\r\n\r\ndata: {"choices":[{"delta":{"role":"assistant","reasoning_content":"secret reasoning"}}]}\r\n\r\n');
    const chunk = Buffer.from('data: {"choices":[{"delta":{"content":"café"}}]}\r\n\r\n');
    const split = chunk.indexOf(0xc3) + 1;
    res.write(chunk.subarray(0, split));
    res.write(chunk.subarray(split));
    upstream.once('continue', () => res.end('data: {"choices":[{"delta":{"tool_calls":[{"id":"ignored"}]}}]}\n\ndata: {"choices":[{"delta":{"content":" 🍎"},"finish_reason":null}]}\n\ndata: [DONE]\n\n'));
  });
  const endpoint = await listen(t, upstream);
  const origin = await listen(t, await createStudioServer({ env: openWebUIEnv(endpoint) }));
  const status = await (await fetch(`${origin}/api/status`)).json();
  assert.equal(status.enabled, true);
  assert.equal(status.requiresKey, true);
  assert.doesNotMatch(JSON.stringify(status), /synthetic|127\.0\.0\.1/);
  assert.equal((await generate(origin, { prompt: 'hello' })).status, 401);
  assert.equal((await generate(origin, { prompt: 'hello' }, { 'x-studio-key': upstreamKey })).status, 401);
  assert.equal((await generate(origin, { prompt: 'hello', model: 'wrong' }, { 'x-studio-key': owner })).status, 400);
  const captured = once(upstream, 'capture');
  const response = await generate(origin, { prompt: 'hello' }, { 'x-studio-key': owner, 'X-Arbitrary': 'ignored' });
  const [path, headers, payload] = await captured;
  assert.equal(path, '/api/chat/completions');
  assert.equal(headers.authorization, `Bearer ${upstreamKey}`);
  assert.equal(headers['x-studio-key'], undefined);
  assert.equal(headers['x-arbitrary'], undefined);
  assert.equal(payload.model, 'excel-studio');
  assert.equal(payload.stream, true);
  assert.ok(payload.max_tokens > 0);
  assert.deepEqual(payload.tools, []);
  assert.equal(payload.files, undefined);
  assert.equal(payload.session_id, undefined);
  assert.equal(payload.messages.length, 2);
  assert.equal(payload.messages[0].role, 'system');
  assert.ok(payload.messages[0].content?.trim());
  assert.deepEqual(payload.messages[1], { role: 'user', content: 'hello' });
  assert.equal(response.status, 200);
  assert.match(response.headers.get('content-type'), /^text\/plain; charset=utf-8$/i);
  const reader = response.body.getReader();
  assert.equal(Buffer.from((await reader.read()).value).toString('utf8'), 'café');
  assert.equal((await generate(origin, { prompt: 'second' }, { 'x-studio-key': owner })).status, 429);
  upstream.emit('continue');
  assert.equal(Buffer.from((await reader.read()).value).toString('utf8'), ' 🍎');
  assert.equal((await reader.read()).done, true);
});

test('manifest uses only the configured HTTPS origin with Excel commands', async (t) => {
  const env = { APP_ORIGIN: 'https://excel.example.test:8443' };
  const origin = await listen(t, await createStudioServer({ env }));
  const manifest = await fetch(`${origin}/manifest.xml`, { headers: { 'X-Forwarded-Host': 'wrong.example' } });
  assert.equal(manifest.status, 200);
  assert.match(manifest.headers.get('content-type'), /xml/);
  const xml = await manifest.text();
  assert.equal(xml, renderManifest(env.APP_ORIGIN));
  assert.match(xml, /<Host Name="Workbook"/);
  assert.match(xml, /<Permissions>ReadWriteDocument<\/Permissions>/);
  assert.match(xml, /xsi:type="ShowTaskpane"/);
  assert.match(xml, /https:\/\/excel.example.test:8443\/icon-32\.png/);
  assert.doesNotMatch(xml, /wrong\.example|127\.0\.0\.1/);
  assert.throws(() => renderManifest('https://user:pass@host/path'));
  assert.throws(() => renderManifest('http://example.test'));
  const unconfigured = await listen(t, await createStudioServer({ env: {} }));
  assert.equal((await fetch(`${unconfigured}/manifest.xml`, { headers: { 'X-Forwarded-Host': 'wrong.example' } })).status, 503);
});

test('local Ollama uses only /api/chat with no credentials and streams assistant text', async (t) => {
  const upstream = createServer(async (req, res) => {
    upstream.emit('capture', req.url, req.headers, await bodyOf(req));
    res.writeHead(200, { 'Content-Type': 'application/x-ndjson' });
    res.end([
      { message: { role: 'assistant', thinking: 'invisible' } },
      { message: { role: 'assistant', content: '<thi' } },
      { message: { role: 'assistant', content: 'nk>invisible</th' } },
      { message: { role: 'assistant', content: 'ink>one\n' } },
      { message: { role: 'tool', content: 'invisible' } },
      { message: { role: 'assistant', content: 'two' }, done: true, done_reason: 'stop' },
    ].map(JSON.stringify).join('\n'));
  });
  const endpoint = await listen(t, upstream);
  const origin = await listen(t, await createStudioServer({ env: {
    STUDIO_PROVIDER: 'ollama', STUDIO_KEY: owner, OLLAMA_BASE_URL: endpoint,
  } }));
  const request = once(upstream, 'capture');
  const response = await generate(origin, { prompt: 'hello' }, { Authorization: `Bearer ${owner}` });
  const [path, headers, payload] = await request;
  assert.equal(path, '/api/chat');
  assert.equal(headers.authorization, undefined);
  assert.equal(payload.model, 'qwen3.5:0.8b');
  assert.equal(payload.think, false);
  assert.equal(payload.tools, undefined);
  assert.equal(response.status, 200);
  assert.equal(await response.text(), 'one\ntwo');
});

test('rejects invalid types and inputs before attempting a provider call', async (t) => {
  let calls = 0;
  const endpoint = await listen(t, createServer((req, res) => { calls++; res.end(); }));
  const origin = await listen(t, await createStudioServer({ env: openWebUIEnv(endpoint) }));
  const key = { 'x-studio-key': owner };
  assert.equal((await generate(origin, { prompt: 'hello' }, { ...key, 'Content-Type': 'text/plain' })).status, 415);
  assert.equal((await generate(origin, { prompt: '  ' }, key)).status, 400);
  assert.equal((await generate(origin, { prompt: '🙂'.repeat(1025) }, key)).status, 413);
  assert.equal((await generate(origin, { prompt: 'x'.repeat(25000) }, key)).status, 413);
  assert.equal((await generate(origin, { prompt: 'hello' }, key, { body: '{' })).status, 400);
  assert.equal((await generate(origin, { prompt: 'hello' }, { ...key, Authorization: `Bearer ${owner}` })).status, 401);
  assert.equal(calls, 0);
});

test('provider errors, over-limit frames and redirects never expose upstream bodies', async (t) => {
  let redirects = 0;
  const endpoint = await listen(t, createServer(async (req, res) => {
    if (req.url === '/other') { redirects++; return res.end(); }
    const { messages: [, { content }] } = await bodyOf(req);
    if (content === 'redirect') return res.writeHead(307, { Location: '/other' }).end();
    if (content === 'denied') return res.writeHead(401).end('private upstream error');
    res.writeHead(200, { 'Content-Type': 'text/event-stream' });
    if (content === 'no answer') return res.end('data: {"choices":[{"delta":{"content":" ","reasoning_content":"private"}}]}\n\ndata: [DONE]\n\n');
    if (content === 'large text') return res.end(`data: ${JSON.stringify({ choices: [{ delta: { content: 'x'.repeat(33000) } }] })}\n\n`);
    res.end(`data: ${'x'.repeat(131073)}\n\n`);
  }));
  const origin = await listen(t, await createStudioServer({ env: openWebUIEnv(endpoint) }));
  for (const prompt of ['redirect', 'denied', 'no answer', 'large text', 'large frame']) {
    const response = await generate(origin, { prompt }, { 'x-studio-key': owner });
    assert.equal(response.status, 502, prompt);
    assert.doesNotMatch(await response.text(), /private|xxxx/);
  }
  assert.equal(redirects, 0);
});

test('disconnect cancels upstream and releases the single admission slot', { timeout: 5_000 }, async (t) => {
  const upstream = createServer(async (req, res) => {
    const { messages: [, { content }] } = await bodyOf(req);
    res.writeHead(200, { 'Content-Type': 'text/event-stream' });
    res.write('data: {"choices":[{"delta":{"content":"start"}}]}\n\n');
    if (content === 'hold') res.once('close', () => upstream.emit('cancelled'));
    else res.end('data: [DONE]\n\n');
  });
  const endpoint = await listen(t, upstream);
  const origin = await listen(t, await createStudioServer({ env: openWebUIEnv(endpoint) }));
  const key = { 'x-studio-key': owner };
  const controller = new AbortController();
  const cancelled = once(upstream, 'cancelled');
  const response = await generate(origin, { prompt: 'hold' }, key, { signal: controller.signal });
  assert.equal(response.status, 200);
  controller.abort();
  await cancelled;
  const after = await generate(origin, { prompt: 'next' }, key);
  assert.equal(after.status, 200);
  assert.equal(await after.text(), 'start');
});

test('a failed stream never appends an error to delivered model text', { timeout: 5_000 }, async (t) => {
  const upstream = createServer(async (req, res) => {
    await bodyOf(req);
    res.writeHead(200, { 'Content-Type': 'text/event-stream' });
    res.write('data: {"choices":[{"delta":{"content":"start"}}]}\n\n');
    upstream.once('fail', () => res.end('data: {"error":"not assistant content"}\n\n'));
  });
  const endpoint = await listen(t, upstream);
  const origin = await listen(t, await createStudioServer({ env: openWebUIEnv(endpoint) }));
  const response = await generate(origin, { prompt: 'hello' }, { 'x-studio-key': owner });
  const reader = response.body.getReader();
  assert.equal(Buffer.from((await reader.read()).value).toString(), 'start');
  upstream.emit('fail');
  await assert.rejects(reader.read());
});

test('the provider deadline returns 504 before text and cancels upstream', { timeout: 5_000 }, async (t) => {
  const upstream = createServer(async (req, res) => {
    await bodyOf(req);
    res.once('close', () => upstream.emit('cancelled'));
  });
  const endpoint = await listen(t, upstream);
  const origin = await listen(t, await createStudioServer({ env: openWebUIEnv(endpoint), timeoutMs: 200 }));
  const cancelled = once(upstream, 'cancelled');
  const response = await generate(origin, { prompt: 'wait' }, { 'x-studio-key': owner });
  assert.equal(response.status, 504);
  await cancelled;
});

test('static routes serve only the index, hashed assets and allowlisted icons', async (t) => {
  const scratch = await mkdtemp(join(tmpdir(), 'studio-static-'));
  t.after(() => rm(scratch, { recursive: true, force: true }));
  const distDir = join(scratch, 'dist');
  const assets = join(distDir, 'assets');
  await mkdir(assets, { recursive: true });
  await writeFile(join(distDir, 'index.html'), '<h1>Studio</h1>');
  await writeFile(join(assets, 'test-Ba01_z8a.js'), 'void 0;');
  await writeFile(join(assets, 'test-Ba01_z8a.js.map'), '{}');
  await writeFile(join(assets, 'plain.js'), 'void 0;');
  await writeFile(join(scratch, 'private.txt'), 'not public');
  await symlink(join(scratch, 'private.txt'), join(assets, 'link-Ba01_z8a.js'));
  const origin = await listen(t, await createStudioServer({ env: {}, distDir }));
  const page = await fetch(`${origin}/`);
  assert.equal(await page.text(), '<h1>Studio</h1>');
  assert.match(page.headers.get('content-type'), /text\/html/);
  assert.match(page.headers.get('content-security-policy'), /frame-ancestors [^;]*\*\.officeapps\.live\.com/);
  assert.match(page.headers.get('content-security-policy'), /script-src [^;]*officeapis\.public\.onecdn\.static\.microsoft/);
  assert.equal(page.headers.get('x-frame-options'), null);
  const asset = await fetch(`${origin}/assets/test-Ba01_z8a.js`);
  assert.equal(await asset.text(), 'void 0;');
  assert.match(asset.headers.get('content-type'), /javascript/);
  assert.match(asset.headers.get('cache-control'), /immutable/);
  const icon = await fetch(`${origin}/icon-80.png`, { method: 'HEAD' });
  assert.equal(icon.status, 200);
  assert.equal(icon.headers.get('content-type'), 'image/png');
  assert.equal(await icon.text(), '');
  for (const path of ['docs/OPEN-WEBUI.md', 'open-webui/prompt.txt', 'assets/test-Ba01_z8a.js.map', 'assets/plain.js', 'assets/link-Ba01_z8a.js']) {
    assert.equal((await fetch(`${origin}/${path}`)).status, 404, path);
  }
});
