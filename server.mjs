import { createHash, timingSafeEqual } from 'node:crypto';
import { once } from 'node:events';
import { open, readFile, realpath } from 'node:fs/promises';
import { createServer } from 'node:http';
import { extname, join, sep } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { renderManifest } from './manifest.mjs';

const DIST = fileURLToPath(new URL('./dist', import.meta.url));
const MAX_REQUEST = 24 * 1024;
const MAX_PROMPT = 4 * 1024;
const MAX_OUTPUT = 32 * 1024;
const MAX_FRAME = 128 * 1024;
const MAX_WIRE = 1024 * 1024;
const MAX_TOKENS = 2048;
const BODY_TIMEOUT = 10_000;
const TEXT = 'text/plain; charset=utf-8';
const NO_CACHE = 'no-store, no-transform';
const ICONS = new Set(['/icon-16.png', '/icon-32.png', '/icon-64.png', '/icon-80.png']);
const ASSET = /^\/assets\/([a-zA-Z0-9_-]+-[a-zA-Z0-9_-]{8,}\.[a-z0-9]+)$/;
const MIME = new Map(Object.entries({
  '.js': 'text/javascript; charset=utf-8', '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8', '.png': 'image/png', '.webp': 'image/webp',
  '.jpg': 'image/jpeg', '.svg': 'image/svg+xml', '.woff': 'font/woff', '.woff2': 'font/woff2',
}));
const OFFICE_CDN = 'https://officeapis.public.onecdn.static.microsoft https://appsforoffice.microsoft.com';
const CSP = [
  "default-src 'none'", "base-uri 'none'", "object-src 'none'", "form-action 'none'",
  `script-src 'self' ${OFFICE_CDN}`,
  "style-src 'self' 'unsafe-inline'", "img-src 'self' data:", "font-src 'self'",
  `connect-src 'self' ${OFFICE_CDN}`, "frame-src 'self'",
  "frame-ancestors 'self' https://office.com https://*.office.com https://*.office365.com https://*.officeapps.live.com https://*.sharepoint.com https://microsoft365.com https://*.microsoft365.com https://cloud.microsoft https://*.cloud.microsoft",
].join('; ');

class HttpError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

const providerError = () => new HttpError(502, 'The model provider did not return a complete text response.');
const isLoopback = (hostname) => ['localhost', '127.0.0.1', '[::1]'].includes(hostname);
const digest = (value) => createHash('sha256').update(value).digest();
const validBearer = (value) => typeof value === 'string' && value.length <= 4096 &&
  value === value.trim() && /^[A-Za-z0-9._~+\/-]+=*$/.test(value);

function providerEndpoint(value, kind) {
  const url = URL.parse(value);
  if (!url || !/^https?:\/\/[^/?#@\\\s]+\/?$/i.test(value) ||
      (url.protocol !== 'https:' && !isLoopback(url.hostname)) ||
      (kind === 'ollama' && !isLoopback(url.hostname))) return null;
  // Do not rely on DNS for the local-only provider.
  if (kind === 'ollama' && url.hostname === 'localhost') url.hostname = '127.0.0.1';
  url.pathname = kind === 'ollama' ? '/api/chat' : '/api/chat/completions';
  return url.href;
}

async function loadProvider(env) {
  // Only private mode may enable a provider. A typo in the mode fails closed.
  if ((env.STUDIO_MODE ?? 'private') !== 'private') return null;
  const kind = env.STUDIO_PROVIDER;
  if (kind !== 'open-webui' && kind !== 'ollama') return null;
  const owner = env.STUDIO_KEY;
  const upstreamKey = kind === 'open-webui' ? env.OPEN_WEBUI_API_KEY : undefined;
  if (!validBearer(owner) || owner.length < 32 ||
      (kind === 'open-webui' && (!validBearer(upstreamKey) || owner === upstreamKey))) return null;
  const model = kind === 'ollama' ? (env.OLLAMA_MODEL ?? 'qwen3.5:0.8b') : env.OPEN_WEBUI_MODEL;
  if (typeof model !== 'string' || !model.trim() || model.length > 256 || /[\x00-\x1f\x7f]/.test(model)) return null;
  // Prevent Ollama's explicitly cloud-qualified/remote model references.
  if (kind === 'ollama' && !/^[a-z0-9_.-]+(?::[a-z0-9_.-]+)?$/i.test(model)) return null;
  if (kind === 'ollama' && /(?:^|[-:])cloud(?:$|-)/i.test(model)) return null;
  const endpoint = providerEndpoint(kind === 'ollama' ? (env.OLLAMA_BASE_URL ?? 'http://127.0.0.1:11434') :
    (env.OPEN_WEBUI_BASE_URL ?? 'http://127.0.0.1:8877'), kind);
  if (!endpoint) return null;
  let system;
  try {
    system = await readFile(new URL('./open-webui/prompt.txt', import.meta.url), 'utf8');
  } catch {
    return null;
  }
  return system.trim() ? { kind, model, endpoint, ownerHash: digest(owner), upstreamKey, system,
    ollamaThroughWebUI: kind === 'open-webui' && env.OPEN_WEBUI_OLLAMA === '1' } : null;
}

function authorized(req, provider) {
  const custom = req.headersDistinct['x-studio-key'];
  const auth = req.headersDistinct.authorization;
  if ((custom && auth) || custom?.length > 1 || auth?.length > 1) return false;
  const token = custom?.[0] ?? /^Bearer ([^\s]+)$/i.exec(auth?.[0] ?? '')?.[1];
  return validBearer(token) && timingSafeEqual(provider.ownerHash, digest(token));
}

function send(req, res, status, type, payload) {
  res.writeHead(status, { 'Content-Type': type, 'Content-Length': Buffer.byteLength(payload) });
  res.end(req.method === 'HEAD' ? undefined : payload);
}

function reject(req, res, status, message) {
  // Do not keep a connection with an unconsumed body eligible for reuse.
  if (!req.complete) res.setHeader('Connection', 'close');
  send(req, res, status, TEXT, message);
}

function getPrompt(req, signal, kind) {
  if (req.headers['content-type']?.split(';', 1)[0].trim().toLowerCase() !== 'application/json' ||
      (req.headers['content-encoding'] && req.headers['content-encoding'] !== 'identity')) {
    throw new HttpError(415, 'Send an uncompressed application/json request.');
  }
  if (Number(req.headers['content-length']) > MAX_REQUEST) throw new HttpError(413, 'The request is too large.');
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    const cleanup = () => {
      clearTimeout(timer);
      signal.removeEventListener('abort', abort);
      req.off('data', data).off('end', end).off('close', closed);
    };
    const fail = (error) => {
      req.pause();
      cleanup();
      reject(error);
    };
    const abort = () => fail(signal.reason);
    const closed = () => fail(new HttpError(400, 'The request ended early.'));
    const data = (chunk) => {
      size += chunk.length;
      if (size > MAX_REQUEST) return fail(new HttpError(413, 'The request is too large.'));
      chunks.push(chunk);
    };
    const end = () => {
      cleanup();
      try {
        const value = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(Buffer.concat(chunks, size)));
        if (!value || typeof value !== 'object' || Object.keys(value).length !== 1 ||
            !Object.hasOwn(value, 'prompt') || typeof value.prompt !== 'string' || !value.prompt.trim()) {
          throw new HttpError(400, 'Expected a JSON object with a single non-empty prompt string.');
        }
        if (Buffer.byteLength(value.prompt) > MAX_PROMPT) throw new HttpError(413, 'The prompt is too long.');
        // Open WebUI resolves skill mentions even when its tools are explicitly disabled.
        if (kind === 'open-webui' && (/<\$|<\/[^>]*\|/.test(value.prompt) || /^\s*\/skills:create\b/i.test(value.prompt))) {
          throw new HttpError(400, 'Open WebUI skill directives are not accepted.');
        }
        resolve(value.prompt);
      } catch (error) {
        reject(error instanceof HttpError ? error : new HttpError(400, 'Invalid UTF-8 JSON request.'));
      }
    };
    const timer = setTimeout(() => fail(new HttpError(408, 'Timed out reading the prompt.')), BODY_TIMEOUT);
    if (signal.aborted) return abort();
    signal.addEventListener('abort', abort, { once: true });
    req.on('data', data).once('end', end).once('close', closed);
  });
}

// Decode incrementally: provider frames, newlines, and UTF-8 characters can cross chunks.
async function* readLines(body) {
  const decoder = new TextDecoder('utf-8', { fatal: true });
  const reader = body.getReader();
  let buffer = '';
  let skipLF = false;
  let total = 0;
  try {
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      total += value.byteLength;
      if (total > MAX_WIRE) throw providerError();
      const text = decoder.decode(value, { stream: true });
      if (!text) continue;
      buffer += skipLF && text.startsWith('\n') ? text.slice(1) : text;
      skipLF = false;
      const breaks = /\r\n|[\r\n]/g;
      let position = 0;
      for (const match of buffer.matchAll(breaks)) {
        if (match.index - position > MAX_FRAME) throw providerError();
        yield buffer.slice(position, match.index);
        position = match.index + match[0].length;
        skipLF = match[0] === '\r' && position === buffer.length;
      }
      buffer = buffer.slice(position);
      if (buffer.length > MAX_FRAME) throw providerError();
    }
    buffer += decoder.decode();
    if (buffer) yield buffer;
  } finally {
    reader.releaseLock();
  }
}

async function* readEvents(body, sse) {
  let data = '';
  let errorEvent = false;
  for await (const line of readLines(body)) {
    if (!sse) {
      if (line.trim()) yield line;
    } else if (!line) {
      if (errorEvent) throw providerError();
      if (data) yield data.slice(0, -1);
      data = '';
      errorEvent = false;
    } else if (line === 'event: error' || line === 'event:error') {
      errorEvent = true;
    } else if (line.startsWith('data:') || line === 'data') {
      data += `${line.slice(5).replace(/^ /, '')}\n`;
      if (data.length > MAX_FRAME) throw providerError();
    }
  }
  if (errorEvent || data) throw providerError(); // SSE events must end with a blank line.
}

// Some reasoning models send inline <think> blocks rather than a separate field.
// Retain only a possible partial marker, never the reasoning body.
function contentFilter() {
  const tagsToClose = new Map([
    ...['think', 'thinking', 'analysis', 'reason', 'reasoning', 'thought']
      .map((tag) => [`<${tag}>`, `</${tag}>`]),
    ['<|begin_of_thought|>', '<|end_of_thought|>'], ['◁think▷', '◁/think▷'],
  ]);
  const opening = [...tagsToClose.keys()];
  let endTag;
  let pending = '';
  return {
    push(text) {
      pending += text;
      let output = '';
      while (pending) {
        const tags = endTag ? [endTag] : opening;
        // ASCII-only folding keeps marker offsets aligned with the original text.
        const lower = pending.replace(/[A-Z]/g, (letter) => letter.toLowerCase());
        const hits = tags.map((tag) => [tag, lower.indexOf(tag)]).filter(([, i]) => i >= 0);
        hits.sort(([, a], [, b]) => a - b);
        if (hits.length) {
          const [tag, index] = hits[0];
          if (!endTag) output += pending.slice(0, index);
          pending = pending.slice(index + tag.length);
          endTag = endTag ? undefined : tagsToClose.get(tag);
          continue;
        }
        let keep = Math.min(lower.length, Math.max(...tags.map((tag) => tag.length - 1)));
        while (keep && !tags.some((tag) => tag.startsWith(lower.slice(-keep)))) keep--;
        if (!endTag) output += pending.slice(0, pending.length - keep);
        pending = pending.slice(pending.length - keep);
        break;
      }
      return output;
    },
    end() {
      if (endTag) throw providerError();
      return pending;
    },
  };
}

async function streamCompletion(res, provider, prompt, signal) {
  const sse = provider.kind === 'open-webui';
  const messages = [{ role: 'system', content: provider.system }, { role: 'user', content: prompt }];
  const body = sse ? { model: provider.model, messages, stream: true, max_tokens: MAX_TOKENS, tools: [], features: {},
    ...(provider.ollamaThroughWebUI ? { options: { think: false, temperature: 0, num_predict: MAX_TOKENS } } : {}) } :
    { model: provider.model, messages, stream: true, think: false, options: { num_predict: MAX_TOKENS } };
  const expectedType = sse ? 'text/event-stream' : 'application/x-ndjson';
  const headers = { 'Content-Type': 'application/json', Accept: expectedType };
  if (sse) headers.Authorization = `Bearer ${provider.upstreamKey}`;
  const upstream = await fetch(provider.endpoint, {
    method: 'POST', headers, body: JSON.stringify(body), redirect: 'error', signal,
  });
  if (!upstream.ok || upstream.headers.get('content-type')?.split(';', 1)[0].trim().toLowerCase() !== expectedType || !upstream.body) {
    throw providerError();
  }
  let bytes = 0;
  let leadingWhitespace = '';
  let completed = false;
  const filter = contentFilter();
  const write = async (text) => {
    if (!text) return;
    signal.throwIfAborted();
    bytes += Buffer.byteLength(text);
    if (bytes > MAX_OUTPUT) throw providerError();
    if (!res.headersSent) {
      if (!text.trim()) {
        leadingWhitespace += text;
        return;
      }
      text = leadingWhitespace + text;
      leadingWhitespace = '';
      res.writeHead(200, { 'Content-Type': TEXT, 'X-Accel-Buffering': 'no' });
    }
    if (!res.write(text)) await once(res, 'drain', { signal });
  };
  for await (const raw of readEvents(upstream.body, sse)) {
    if (sse && raw.trim() === '[DONE]') { completed = true; break; }
    const event = JSON.parse(raw);
    if (!event || typeof event !== 'object' || event.error) throw providerError();
    if (sse) {
      const choice = event.choices?.[0];
      const delta = choice?.delta;
      if (typeof delta?.content === 'string' && (!delta.role || delta.role === 'assistant')) await write(filter.push(delta.content));
      if (choice?.finish_reason != null) {
        if (choice.finish_reason !== 'stop') throw providerError();
        completed = true;
      }
    } else {
      const message = event.message;
      if (typeof message?.content === 'string' && (!message.role || message.role === 'assistant')) await write(filter.push(message.content));
      if (event.done === true) {
        if (event.done_reason && event.done_reason !== 'stop') throw providerError();
        completed = true;
        break;
      }
    }
  }
  if (!completed) throw providerError();
  await write(filter.end());
  if (!res.headersSent) throw providerError();
  res.end();
}

async function serveFile(req, res, file, type, caching, within) {
  try {
    let path = file;
    if (within) {
      const parent = await realpath(within);
      path = await realpath(file);
      if (!path.startsWith(`${parent}${sep}`)) return false;
    }
    const handle = await open(path, 'r');
    try {
      const stat = await handle.stat();
      if (!stat.isFile()) return false;
      const body = req.method === 'HEAD' ? undefined : await handle.readFile();
      res.writeHead(200, { 'Content-Type': type, 'Content-Length': body?.byteLength ?? stat.size, 'Cache-Control': caching });
      res.end(body);
      return true;
    } finally {
      await handle.close();
    }
  } catch (error) {
    if (error.code === 'ENOENT' || error.code === 'ENOTDIR') return false;
    throw error;
  }
}

export async function createStudioServer({ env = process.env, distDir = DIST, timeoutMs = 120_000 } = {}) {
  const provider = await loadProvider(env);
  const manifest = env.APP_ORIGIN ? renderManifest(env.APP_ORIGIN) : null;
  const status = JSON.stringify({
    enabled: Boolean(provider), provider: provider?.kind ?? null, requiresKey: Boolean(provider),
    mode: (env.STUDIO_MODE ?? 'private') === 'private' ? 'private' : 'preview',
  });
  let busy = false;

  const server = createServer({ maxHeaderSize: 8 * 1024, requestTimeout: 15_000, headersTimeout: 10_000, connectionsCheckingInterval: 1_000 }, (req, res) => {
    // A client may reset while an authorized POST body is still being read.
    req.on('error', () => {});
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Referrer-Policy', 'no-referrer');
    res.setHeader('Cache-Control', NO_CACHE);
    res.setHeader('Content-Security-Policy', CSP);
    handle(req, res).catch(() => {
      if (res.destroyed) return;
      if (res.headersSent) res.destroy();
      else reject(req, res, 500, 'The Studio server could not handle the request.');
    });
  });

  async function handle(req, res) {
    const path = req.url.split('?', 1)[0]; // Exact routes; never decode or normalize an arbitrary file path.
    const asset = ASSET.exec(path);
    const icon = ICONS.has(path);
    const gen = path === '/api/generate';
    if (!gen && path !== '/' && path !== '/manifest.xml' && path !== '/api/status' && !icon && !asset) {
      return reject(req, res, 404, 'Not found.');
    }
    if (gen ? req.method !== 'POST' : req.method !== 'GET' && req.method !== 'HEAD') {
      res.setHeader('Allow', gen ? 'POST' : 'GET, HEAD');
      return reject(req, res, 405, 'Method not allowed.');
    }
    if (path === '/api/status') return send(req, res, 200, 'application/json; charset=utf-8', status);
    if (path === '/manifest.xml') return manifest ? send(req, res, 200, 'application/xml; charset=utf-8', manifest) :
      reject(req, res, 503, 'Set APP_ORIGIN to the HTTPS origin Excel will load.');
    if (path === '/') {
      if (!(await serveFile(req, res, join(distDir, 'index.html'), 'text/html; charset=utf-8', 'no-cache', distDir))) {
        reject(req, res, 503, 'Build the task pane with npm run build first.');
      }
      return;
    }
    if (icon) {
      if (!(await serveFile(req, res, new URL(`./public${path}`, import.meta.url), 'image/png', 'public, max-age=3600'))) {
        reject(req, res, 404, 'Not found.');
      }
      return;
    }
    if (asset) {
      const dir = join(distDir, 'assets');
      const type = MIME.get(extname(asset[1]));
      if (!type || !(await serveFile(req, res, join(dir, asset[1]), type, 'public, max-age=31536000, immutable', distDir))) {
        reject(req, res, 404, 'Not found.');
      }
      return;
    }
    if (!provider) return reject(req, res, 503, 'Live generation is disabled.');
    if (!authorized(req, provider)) {
      res.setHeader('WWW-Authenticate', 'Bearer realm="OpenUI Excel Studio"');
      return reject(req, res, 401, 'The Studio owner key is required.');
    }
    if (busy) {
      res.setHeader('Retry-After', '1');
      return reject(req, res, 429, 'A generation is already running.');
    }

    busy = true;
    const controller = new AbortController();
    const timeout = new HttpError(504, 'The model request timed out.');
    const timer = setTimeout(() => controller.abort(timeout), timeoutMs);
    const onClose = () => controller.abort();
    res.once('close', onClose);
    try {
      const prompt = await getPrompt(req, controller.signal, provider.kind);
      await streamCompletion(res, provider, prompt, controller.signal);
    } catch (error) {
      if (res.destroyed) return;
      if (res.headersSent) return res.destroy(); // Never append an error string to model content.
      const safe = controller.signal.reason === timeout ? timeout : error instanceof HttpError ? error : providerError();
      reject(req, res, safe.status, safe.message);
    } finally {
      clearTimeout(timer);
      controller.abort();
      res.off('close', onClose);
      busy = false;
    }
  }

  return server;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  try {
    const server = await createStudioServer();
    const host = process.env.HOST ?? '127.0.0.1';
    const port = Number(process.env.PORT ?? 4173);
    if (!Number.isInteger(port) || port < 1 || port > 65535) throw new Error('PORT must be between 1 and 65535.');
    server.listen(port, host);
    await once(server, 'listening');
    console.log(`OpenUI Excel Studio listening on ${host}:${port}`);
  } catch (error) {
    console.error(error.message);
    process.exitCode = 1;
  }
}
