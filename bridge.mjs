import { randomBytes, timingSafeEqual } from 'node:crypto';
import { chmodSync, closeSync, constants, fstatSync, lstatSync, openSync, readFileSync, readSync, unlinkSync } from 'node:fs';
import http from 'node:http';
import https from 'node:https';
import { isAbsolute, join } from 'node:path';
import { createInterface } from 'node:readline';
import { setTimeout as delay } from 'node:timers/promises';
import { documentTools, maxStagedImageBytes, validateDocumentArguments, validImageBytes } from './document-tools.mjs';

const root = import.meta.dirname;
const version = '1.5.0';
const port = 38473;
const host = 'localhost:' + port;
const origin = 'https://' + host;
const socketPath = join(root, 'run', 'bridge.sock');
const maxBytes = 262144;
const maxCharacters = 8192;
const writeTool = 'word_write_selection';
const writeErrors = {
  emptySelection: 'Select text in Word before replacing it.',
  selectionChanged: 'The selected text did not match expected_text. Nothing was changed.',
  unavailable: 'The Word host could not start the replacement.',
};
const isText = (value) => typeof value === 'string' && Array.from(value).length <= maxCharacters;
const secret = () => randomBytes(24).toString('hex');
const isSecret = (value) => typeof value === 'string' && /^[0-9a-f]{48}$/.test(value);
const matches = (value, expected) => isSecret(value) && isSecret(expected)
  && timingSafeEqual(Buffer.from(value, 'hex'), Buffer.from(expected, 'hex'));
const tools = [
  {
    name: 'word_document_identity',
    description: 'Read the identity and mode of the one explicitly paired Word document.',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
    annotations: { readOnlyHint: true, openWorldHint: false },
  },
  {
    name: 'word_read_selection',
    description: 'Read the current plain-text selection of the paired Word document. Returns only the Unicode character count unless include_text is true.',
    inputSchema: {
      type: 'object',
      properties: { include_text: { type: 'boolean', default: false } },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, openWorldHint: false },
  },
  {
    name: writeTool,
    description: 'Replace the highlighted text with plain text in the paired editable Word document. Requires a write-enabled pairing. Optionally require an exact match with expected_text.',
    inputSchema: {
      type: 'object',
      properties: { text: { type: 'string', maxLength: maxCharacters }, expected_text: { type: 'string', maxLength: maxCharacters } },
      required: ['text'],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  ...documentTools,
];
const object = (value) => value !== null && typeof value === 'object' && !Array.isArray(value);
const normalizeName = (name) => name.normalize('NFC').replace(/\.docx$/i, '').trim();
const validName = (name) => typeof name === 'string' && name.length <= 256 && normalizeName(name).length > 0;

class BridgeError extends Error {
  constructor(message, status = 400) {
    super(message);
    this.status = status;
  }
}

async function readJson(stream, limit = maxBytes) {
  const chunks = [];
  let bytes = 0;
  for await (const chunk of stream) {
    bytes += chunk.length;
    if (bytes > limit) throw new BridgeError('Request too large.', 413);
    chunks.push(chunk);
  }
  try {
    const parsed = JSON.parse(Buffer.concat(chunks).toString('utf8'));
    if (object(parsed)) return parsed;
  } catch {
    // Return the same error for malformed JSON and an unexpected payload type.
  }
  throw new BridgeError('Expected a JSON object.');
}

function send(response, status, data, type = 'application/json; charset=utf-8') {
  if (response.destroyed) return;
  response.writeHead(status, {
    'Content-Type': type,
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
    'Referrer-Policy': 'no-referrer',
  });
  response.end(type.startsWith('application/json') ? JSON.stringify(data) : data);
}

function handle(handler) {
  return (request, response) => {
    handler(request, response).catch((error) => {
      send(response, error instanceof BridgeError ? error.status : 500, {
        error: error instanceof BridgeError ? error.message : 'Local bridge error.',
      });
    });
  };
}

function runServer() {
  let offer;
  let paired;
  let pending;
  let stagedImage;

  function revoke() {
    paired = undefined;
    stagedImage = undefined;
    pending?.finish({ error: pending.writeStarted
      ? 'The pairing ended during a write. Check the document before trying again.'
      : 'No Word document is paired.' });
  }

  function expire() {
    const now = Date.now();
    if (offer?.expires <= now) offer = undefined;
    if (paired && (paired.expires <= now || Math.max(paired.lastSeen + 20000, pending?.expiresAt ?? 0) <= now)) revoke();
  }

  function runTool(name, args) {
    const definition = tools.find((tool) => tool.name === name);
    if (!definition) throw new BridgeError('Unknown tool.');
    const keys = Object.keys(args);
    const readsSelection = name === 'word_read_selection';
    const wholeDocument = documentTools.includes(definition);
    if (wholeDocument) {
      const error = validateDocumentArguments(definition, args);
      if (error) throw new BridgeError(error);
    } else if (name === writeTool) {
      if (!isText(args.text) || !keys.every((key) => key === 'text' || key === 'expected_text')
          || (Object.hasOwn(args, 'expected_text') && !isText(args.expected_text))) {
        throw new BridgeError('Provide replacement text and, optionally, expected_text. Each is limited to 8,192 characters.');
      }
    } else if (keys.length && (!readsSelection || keys.length !== 1 || typeof args.include_text !== 'boolean')) {
      throw new BridgeError('Unexpected tool arguments.');
    }
    if (!paired) return { error: 'No Word document is paired.' };
    if ((name === writeTool || wholeDocument) && !paired.identity.writeEnabled) {
      return { error: 'Document-wide access and writes require the write add-in and --allow-write pairing.' };
    }
    if (pending) return { error: 'A Word operation is already in progress.' };
    const { image_id: imageId, ...operationArgs } = args;
    if (imageId !== undefined) {
      if (!matches(imageId, stagedImage?.id)) {
        return { error: 'This staged image is unavailable in the current pairing. Stage it again.' };
      }
      operationArgs.base64 = stagedImage.base64;
    }
    const duration = wholeDocument ? 25000 : 9000;
    return new Promise((resolve) => {
      const job = {
        id: secret(),
        tool: name,
        includeText: readsSelection && args.include_text === true,
        ...(name === writeTool && { text: args.text, expectedText: args.expected_text }),
        ...(wholeDocument && { args: operationArgs }),
        imageId,
        wholeDocument,
        writes: !definition.annotations.readOnlyHint,
        expiresAt: Date.now() + duration,
        delivered: false,
        writeStarted: false,
        finish(value) {
          clearTimeout(timer);
          pending = undefined;
          resolve(value);
        },
      };
      const timer = setTimeout(() => job.finish({ error: job.writeStarted
        ? 'Word did not confirm the write. Check the document before trying again.'
        : 'Word did not answer in time.' }), duration);
      pending = job;
    });
  }

  const ipc = http.createServer(handle(async (request, response) => {
    if (request.method !== 'POST' || request.url !== '/ipc') throw new BridgeError('Unknown IPC request.', 404);
    const { action, name, readOnly, allowWrite = false, tool, args, base64 } = await readJson(request, 12 * 1024 * 1024);
    expire();
    if (action === 'call') {
      if (!object(args)) throw new BridgeError('Invalid tool arguments.');
      return send(response, 200, await runTool(tool, args));
    }
    if (action === 'status') return send(response, 200, { paired: paired?.identity ?? null });
    if (action === 'stage-image') {
      if (!paired?.identity.writeEnabled) throw new BridgeError('Pair the target document with --allow-write first.');
      if (typeof base64 !== 'string' || base64.length > Math.ceil(maxStagedImageBytes / 3) * 4
          || !validImageBytes(Buffer.from(base64, 'base64'), maxStagedImageBytes)) {
        throw new BridgeError('Provide a local PNG or JPEG up to 8 MiB.');
      }
      stagedImage = { id: secret(), base64 };
      return send(response, 200, { imageId: stagedImage.id });
    }
    if (action === 'disconnect') {
      offer = undefined;
      revoke();
      return send(response, 200, { paired: null });
    }
    if (action !== 'pair' || !validName(name) || typeof readOnly !== 'boolean' || typeof allowWrite !== 'boolean') {
      throw new BridgeError('Specify the exact title shown in Word.');
    }
    if (readOnly && allowWrite) throw new BridgeError('Choose either --read-only or --allow-write.');
    if (paired) throw new BridgeError('Disconnect the current document before pairing another.', 409);
    offer = { code: secret(), name: normalizeName(name), readOnly, allowWrite, expires: Date.now() + 300000 };
    return send(response, 200, { code: offer.code });
  }));

  const assets = new Map([
    ['/taskpane.html', ['text/html; charset=utf-8', readFileSync(join(root, 'taskpane.html'))]],
    ['/taskpane.js', ['text/javascript; charset=utf-8', readFileSync(join(root, 'taskpane.js'))]],
    ['/document-operations.js', ['text/javascript; charset=utf-8', readFileSync(join(root, 'document-operations.js'))]],
    ['/word-structure.js', ['text/javascript; charset=utf-8', readFileSync(join(root, 'word-structure.js'))]],
    ['/taskpane.css', ['text/css; charset=utf-8', readFileSync(join(root, 'taskpane.css'))]],
  ]);
  const web = https.createServer({
    cert: readFileSync(join(root, 'tls', 'localhost.pem')),
    key: readFileSync(join(root, 'tls', 'localhost-key.pem')),
    minVersion: 'TLSv1.2',
  }, handle(async (request, response) => {
    if (request.headers.host !== host) throw new BridgeError('Invalid Host.', 403);
    // Word adds Office.js host information to the manifest's launch URL.
    const asset = request.method === 'GET' && assets.get(request.url.split('?', 1)[0]);
    if (asset) {
      response.setHeader('Content-Security-Policy', [
        "default-src 'none'",
        "script-src 'self' https://appsforoffice.microsoft.com",
        "style-src 'self'",
        "connect-src 'self' https://appsforoffice.microsoft.com",
        "base-uri 'none'",
        "form-action 'none'",
        'frame-ancestors https://*.officeapps.live.com https://onedrive.live.com https://*.sharepoint.com https://*.office.com https://*.microsoft365.com https://*.cloud.microsoft https://*.office.net',
      ].join('; '));
      const [type, content] = asset;
      return send(response, 200, content, type);
    }
    if (request.method !== 'POST' || request.headers.origin !== origin
        || request.headers['content-type'] !== 'application/json'
        || (request.headers['sec-fetch-site'] && request.headers['sec-fetch-site'] !== 'same-origin')) {
      throw new BridgeError('Only the local Word task pane can make this request.', 403);
    }
    const body = await readJson(request);
    expire();
    if (request.url === '/settings') {
      const executable = isAbsolute(process.argv0) ? process.argv0 : process.execPath;
      return send(response, 200, { executable, script: join(root, 'bridge.mjs'), version });
    }
    if (request.url === '/pair') {
      if (paired || !matches(body.code, offer?.code)) throw new BridgeError('The code is expired, used, or invalid.', 403);
      const { title, name, documentId, host: documentHost, mode } = body;
      if (!validName(title) || normalizeName(title) !== offer.name
          || (name !== '' && (!validName(name) || normalizeName(name) !== offer.name))) {
        throw new BridgeError('The document title does not match the requested title.', 403);
      }
      if (typeof documentId !== 'string' || !/^[a-f0-9]{64}$/.test(documentId)
          || typeof documentHost !== 'string'
          || (documentHost !== 'local-file' && !/^(?:[a-z0-9-]+\.)+[a-z0-9-]+$/.test(documentHost))
          || documentHost.length > 253 || !['readOnly', 'readWrite'].includes(mode)) {
        throw new BridgeError('Word did not provide an identity and document mode.', 403);
      }
      if (offer.readOnly && mode !== 'readOnly') throw new BridgeError('Switch Word to Viewing mode before pairing.', 403);
      if (offer.allowWrite && (mode !== 'readWrite' || body.writeCapable !== true || !name)) {
        throw new BridgeError('Write pairing requires the write add-in in an editable, saved Word document with a verified filename.', 403);
      }
      const identity = {
        name: offer.name, nameSource: name ? 'Office file URL' : 'Word title entered at pairing',
        documentId, host: documentHost, mode, writeEnabled: offer.allowWrite,
      };
      paired = { token: secret(), identity, expires: Date.now() + 1800000, lastSeen: Date.now() };
      offer = undefined;
      return send(response, 200, { token: paired.token, name: identity.name, writeEnabled: identity.writeEnabled });
    }
    const auth = request.headers.authorization;
    if (!auth?.startsWith('Bearer ') || !matches(auth.slice(7), paired?.token)) {
      throw new BridgeError('This pane is not paired.', 403);
    }
    if (request.url === '/disconnect') {
      revoke();
      return send(response, 200, { disconnected: true });
    }
    const session = paired;
    session.lastSeen = Date.now();
    if (request.url === '/poll') {
      if (!pending) await delay(900);
      if (paired !== session) throw new BridgeError('This pane is not paired.', 403);
      if (!pending || pending.delivered) return send(response, 200, { job: null });
      pending.delivered = true;
      const { id, tool, includeText, text, expectedText, expiresAt, args, writes } = pending;
      return send(response, 200, { job: { id, tool, includeText, text, expectedText, expiresAt, args, writes } });
    }
    const identity = session.identity;
    if (request.url === '/write-ready') {
      if (!identity.writeEnabled || !pending?.delivered || !pending.writes
          || pending.writeStarted || pending.expiresAt <= Date.now() || !matches(body.id, pending.id)
          || body.documentId !== identity.documentId || body.mode !== 'readWrite') {
        throw new BridgeError('The write request is no longer authorized.', 403);
      }
      pending.writeStarted = true;
      if (pending.imageId && matches(pending.imageId, stagedImage?.id)) stagedImage = undefined;
      return send(response, 200, {});
    }
    if (request.url !== '/result' || !pending?.delivered || !matches(body.id, pending.id)) {
      throw new BridgeError('No matching Word request.', 404);
    }
    if (body.documentId !== identity.documentId || body.mode !== identity.mode) {
      pending.finish({ error: pending.writeStarted
        ? 'Word did not confirm the write. Check the document before trying again.'
        : 'Word could not verify the paired document or perform the operation.' });
      revoke();
      return send(response, 200, {});
    }
    if (body.error === true) {
      const detail = typeof body.message === 'string' && body.message.length <= 256 ? body.message : '';
      pending.finish({ error: pending.writeStarted
        ? 'Word did not confirm the write. Read the affected range before retrying.'
        : detail || 'Word could not perform the operation.' });
      return send(response, 200, {});
    }
    const result = { ...identity };
    if (pending.tool === 'word_read_selection') {
      if (!Number.isInteger(body.characterCount) || body.characterCount < 0 || body.characterCount > maxCharacters
          || (pending.includeText && (typeof body.text !== 'string' || Array.from(body.text).length !== body.characterCount))
          || (!pending.includeText && Object.hasOwn(body, 'text'))) {
        pending.finish({ error: 'Word returned an invalid selection.' });
        throw new BridgeError('Invalid selection.');
      }
      result.characterCount = body.characterCount;
      if (pending.includeText) result.text = body.text;
    }
    if (pending.tool === writeTool) {
      if (typeof body.writeError === 'string' && Object.hasOwn(writeErrors, body.writeError) && !pending.writeStarted) {
        pending.finish({ error: writeErrors[body.writeError] });
        return send(response, 200, {});
      }
      if (!pending.writeStarted || body.written !== true) {
        pending.finish({ error: 'Word did not confirm the write.' });
        throw new BridgeError('Invalid write result.');
      }
      result.charactersWritten = Array.from(pending.text).length;
    }
    if (pending.wholeDocument) {
      if (typeof body.operationError === 'string' && body.operationError.length <= 256 && !pending.writeStarted) {
        pending.finish({ error: body.operationError });
        return send(response, 200, {});
      }
      if (!object(body.operationResult) || (pending.writes && !pending.writeStarted)) {
        pending.finish({ error: 'Word did not confirm the requested operation.' });
        throw new BridgeError('Invalid document operation result.');
      }
      result.operation = body.operationResult;
    }
    pending.finish(result);
    return send(response, 200, {});
  }));

  web.once('error', (error) => {
    console.error(error.code === 'EADDRINUSE' ? 'The Word bridge port is already in use.' : error.message);
    process.exitCode = 1;
  });
  web.listen(port, '127.0.0.1', async () => {
    try {
      try {
        if (!lstatSync(socketPath).isSocket()) throw new Error('Unexpected IPC path type.');
        const status = await control({ action: 'status' }).catch((error) => {
          if (error.code !== 'ECONNREFUSED' && error.code !== 'ENOENT') throw error;
        });
        if (status) throw new Error('The IPC socket already has a running Word bridge.');
        unlinkSync(socketPath);
      } catch (error) {
        if (error.code !== 'ENOENT') throw error;
      }
      ipc.once('error', (error) => { console.error(error.message); process.exitCode = 1; web.close(); });
      ipc.listen(socketPath, () => chmodSync(socketPath, 0o600));
    } catch (error) {
      console.error(error.message);
      process.exitCode = 1;
      web.close();
    }
  });
}

function control(data) {
  return new Promise((resolve, reject) => {
    const request = http.request({
      socketPath,
      path: '/ipc',
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      timeout: 28000,
    }, (response) => readJson(response).then(resolve, reject));
    request.once('error', reject);
    request.once('timeout', () => request.destroy(new Error('The local bridge did not respond.')));
    request.end(JSON.stringify(data));
  });
}

async function runMcp() {
  const supported = ['2025-11-25', '2025-06-18', '2025-03-26', '2024-11-05'];
  const lines = createInterface({ input: process.stdin, crlfDelay: Infinity });
  const reply = (data) => process.stdout.write(JSON.stringify({ jsonrpc: '2.0', ...data }) + '\n');
  for await (const line of lines) {
    let request;
    try {
      request = JSON.parse(line);
    } catch {
      reply({ id: null, error: { code: -32700, message: 'Invalid JSON.' } });
      continue;
    }
    if (!object(request) || request.jsonrpc !== '2.0' || typeof request.method !== 'string') {
      reply({ id: null, error: { code: -32600, message: 'Invalid request.' } });
      continue;
    }
    if (!Object.hasOwn(request, 'id')) continue;
    const { id, method, params } = request;
    let result;
    switch (method) {
      case 'initialize':
        result = {
          protocolVersion: supported.includes(params?.protocolVersion) ? params.protocolVersion : supported[0],
          capabilities: { tools: {} },
          serverInfo: { name: 'local-word-web', version },
        };
        break;
      case 'ping':
        result = {};
        break;
      case 'tools/list':
        result = { tools };
        break;
      case 'tools/call': {
        let value;
        try {
          value = await control({ action: 'call', tool: params?.name, args: params?.arguments ?? {} });
        } catch {
          value = { error: 'The loopback Word bridge is unavailable.' };
        }
        result = {
          content: [{ type: 'text', text: value.error || JSON.stringify(value) }],
          ...(value.error ? { isError: true } : { structuredContent: value }),
        };
        break;
      }
      default:
        reply({ id, error: { code: -32601, message: 'Method not found.' } });
        continue;
    }
    reply({ id, result });
  }
}

const [action, ...args] = process.argv.slice(2);
try {
  if (action === 'serve') {
    runServer();
  } else if (action === 'mcp') {
    await runMcp();
  } else if (action === 'stage-image') {
    if (args.length !== 1 || !isAbsolute(args[0])) throw new Error('Supply the absolute path to one PNG or JPEG file.');
    const fd = openSync(args[0], constants.O_RDONLY | constants.O_NONBLOCK);
    let image;
    try {
      const stat = fstatSync(fd);
      if (!stat.isFile() || stat.size > maxStagedImageBytes) throw new Error('Provide a regular PNG or JPEG up to 8 MiB.');
      image = Buffer.alloc(stat.size + 1);
      let bytes = 0;
      while (bytes < image.length) {
        const count = readSync(fd, image, bytes, image.length - bytes, null);
        if (count === 0) break;
        bytes += count;
      }
      if (bytes !== stat.size) throw new Error('The image changed while it was being read.');
      image = image.subarray(0, bytes);
    } finally {
      closeSync(fd);
    }
    if (!validImageBytes(image, maxStagedImageBytes)) throw new Error('Provide a PNG or JPEG up to 8 MiB.');
    const result = await control({ action, base64: image.toString('base64') });
    if (result.error) throw new Error(result.error);
    console.log(result.imageId);
  } else if (['pair', 'status', 'disconnect'].includes(action)) {
    if (action === 'pair' && (args.length > 2 || (args[1] && !['--read-only', '--allow-write'].includes(args[1])))) {
      throw new Error('Usage: bridge.mjs pair "Word title" [--read-only|--allow-write]');
    }
    const result = await control({ action, name: args[0], readOnly: args[1] === '--read-only', allowWrite: args[1] === '--allow-write' });
    if (result.error) throw new Error(result.error);
    console.log(result.code ?? JSON.stringify(result));
  } else {
    throw new Error('Usage: bridge.mjs serve|mcp|status|disconnect|pair "Word title" [--read-only|--allow-write]|stage-image /absolute/path');
  }
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}
