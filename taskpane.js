'use strict';

const statusText = document.getElementById('status');
const form = document.getElementById('pair-form');
const titleInput = document.getElementById('title');
const codeInput = document.getElementById('code');
const pairButton = document.getElementById('pair-button');
const disconnect = document.getElementById('disconnect');
const copyCommand = document.getElementById('copy-command');
const copyStatus = document.getElementById('copy-status');
const terminalCommand = document.getElementById('terminal-command');
const maxCharacters = 8192;
const writePane = new URLSearchParams(window.location.search).get('write') === '1';
let token;
let pinnedIdentity;
let writeEnabled = false;
let isWordForMac = false;
let settings;

function quoteShell(value) {
  return /[!\r\n]/.test(value) ? "'" + value.replaceAll("'", "'\\''") + "'"
    : '"' + value.replace(/[\\"$`]/g, '\\$&') + '"';
}

function documentName(location) {
  const filename = location.startsWith('/') ? location.split('/').at(-1)
    : decodeURIComponent(new URL(location).pathname.split('/').at(-1));
  return /\.docx$/i.test(filename) ? filename.slice(0, -5) : '';
}

function officeCall(invoke) {
  return new Promise((resolve, reject) => {
    invoke((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value);
      } else {
        reject(new Error('Word could not read this document or selection.'));
      }
    });
  });
}

async function identity() {
  const doc = Office.context.document;
  let fileUrl = doc.url || (await officeCall((done) => doc.getFilePropertiesAsync(done))).url;
  if (!fileUrl) throw new Error('Word did not report a file location. Reopen the saved document.');
  if (isWordForMac && fileUrl.startsWith('/') && !fileUrl.startsWith('//')) {
    fileUrl = 'file://' + fileUrl.split('/').map(encodeURIComponent).join('/');
  }
  const url = new URL(fileUrl);
  const localFile = isWordForMac && url.protocol === 'file:' && !url.hostname;
  if ((!localFile && url.protocol !== 'https:') || url.username || url.password) {
    throw new Error('Open a saved Word document.');
  }
  const bytes = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(fileUrl));
  const documentId = Array.from(new Uint8Array(bytes), (n) => n.toString(16).padStart(2, '0')).join('');
  const name = documentName(fileUrl);
  const mode = doc.mode === Office.DocumentMode.ReadOnly
    ? 'readOnly' : doc.mode === Office.DocumentMode.ReadWrite ? 'readWrite' : 'unknown';
  return { documentId, name, host: localFile ? 'local-file' : url.hostname, mode };
}

async function post(path, body, sessionToken) {
  const headers = { 'Content-Type': 'application/json' };
  if (sessionToken) headers.Authorization = 'Bearer ' + sessionToken;
  const response = await fetch(path, {
    method: 'POST',
    headers,
    body: JSON.stringify(body),
    credentials: 'omit',
    redirect: 'error',
    cache: 'no-store',
    signal: AbortSignal.timeout(12000),
  });
  const reply = await response.json();
  if (!response.ok) throw new Error(reply.error || 'The local bridge rejected the request.');
  return reply;
}

function clearPairing(message) {
  token = undefined;
  pinnedIdentity = undefined;
  writeEnabled = false;
  statusText.textContent = message;
  form.hidden = false;
  pairButton.disabled = false;
  disconnect.hidden = true;
}

async function authorizeWrite(job, current, sessionToken) {
  const checked = await identity();
  if (checked.documentId !== current.documentId || checked.mode !== 'readWrite'
      || token !== sessionToken || Date.now() >= job.expiresAt) {
    throw new Error('The write request is no longer authorized.');
  }
  await post('/write-ready', { id: job.id, documentId: checked.documentId, mode: checked.mode }, sessionToken);
  if (token !== sessionToken || Date.now() >= job.expiresAt
      || Office.context.document.mode !== Office.DocumentMode.ReadWrite) {
    throw new Error('The write request is no longer authorized.');
  }
}

async function replaceSelection(job, current, sessionToken) {
  if (!writeEnabled || !writePane || typeof Word === 'undefined' || current.mode !== 'readWrite') {
    return { writeError: 'unavailable' };
  }
  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.load('isEmpty,text');
    await context.sync();
    if (selection.isEmpty || selection.text.length === 0) return { writeError: 'emptySelection' };
    if (job.expectedText !== undefined && selection.text !== job.expectedText) {
      return { writeError: 'selectionChanged' };
    }
    await authorizeWrite(job, current, sessionToken);
    if (job.text === '') {
      selection.delete();
    } else {
      selection.insertText(job.text, Word.InsertLocation.replace);
    }
    await context.sync();
    return { written: true };
  });
}

async function poll(sessionToken) {
  try {
    while (token === sessionToken) {
      const { job } = await post('/poll', {}, sessionToken);
      if (!job || token !== sessionToken) continue;
      let result;
      let problem;
      try {
        const current = await identity();
        if (current.documentId !== pinnedIdentity.documentId || current.mode !== pinnedIdentity.mode) {
          throw new Error('Document identity or mode changed. Pair again.');
        }
        result = { documentId: current.documentId, mode: current.mode };
        if (job.tool === 'word_read_selection') {
          const selection = await officeCall((done) =>
            Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, done));
          const characters = Array.from(selection);
          if (characters.length > maxCharacters) {
            problem = 'Select up to 8,192 characters and try again.';
            throw new Error(problem);
          }
          result.characterCount = characters.length;
          if (job.includeText) result.text = selection;
          const afterRead = await identity();
          if (afterRead.documentId !== current.documentId || afterRead.mode !== current.mode) {
            throw new Error('Document identity or mode changed. Pair again.');
          }
        } else if (job.tool === 'word_write_selection') {
          Object.assign(result, await replaceSelection(job, current, sessionToken));
        } else if (writePane && writeEnabled && wordDocumentOperations.has(job.tool)) {
          const outcome = await wordDocumentOperations.run(job.tool, job.args, () =>
            authorizeWrite(job, current, sessionToken));
          if (outcome.operationError) {
            result.operationError = outcome.operationError;
          } else {
            result.operationResult = outcome;
          }
          const checked = await identity();
          if (checked.documentId !== current.documentId || checked.mode !== current.mode) {
            throw new Error('Document identity or mode changed. Pair again.');
          }
        }
        if (new TextEncoder().encode(JSON.stringify(result)).length > 245760) {
          problem = 'Result is too large. Request fewer rows, columns or characters.';
          throw new Error(problem);
        }
      } catch {
        const checked = await identity().catch(() => null);
        if (token === sessionToken) await post('/result', { id: job.id, error: true, message: problem,
          documentId: checked?.documentId, mode: checked?.mode }, sessionToken);
        continue;
      }
      if (token === sessionToken) await post('/result', { id: job.id, ...result }, sessionToken);
    }
  } catch {
    if (token === sessionToken) clearPairing('Disconnected. Generate a new code to pair again.');
  }
}

if (typeof Office === 'undefined') {
  statusText.textContent = 'Open this add-in from a Word document.';
} else {
  Office.onReady(async ({ host, platform }) => {
    isWordForMac = platform === Office.PlatformType.Mac;
    if (host !== Office.HostType.Word || (!isWordForMac && platform !== Office.PlatformType.OfficeOnline)) {
      statusText.textContent = 'Open this add-in in Word for Mac or Word for the web.';
      return;
    }
    statusText.textContent = 'Enter the title shown in Word and the one-time code from Terminal.';
    try {
      settings = await post('/settings', {});
      document.getElementById('version').textContent = 'v' + settings.version;
    } catch { /* Pairing is still available with a manually typed command. */ }
    try {
      titleInput.value = (await identity()).name;
    } catch {
      statusText.textContent = 'Word has not returned a usable document location. Reopen the saved document.';
    }
    pairButton.disabled = false;
    copyCommand.disabled = !settings;
  });
}

copyCommand.addEventListener('click', async () => {
  if (!settings) return;
  let title = titleInput.value.trim();
  try {
    const url = Office.context.document.url;
    if (url) title = documentName(url) || title;
  } catch { /* Keep the title populated by Word at startup. */ }
  copyStatus.hidden = false;
  if (!title) {
    copyStatus.textContent = 'Enter the saved document title first.';
    return;
  }
  titleInput.value = title;
  const node = /^[\w./-]+$/.test(settings.executable) ? settings.executable : quoteShell(settings.executable);
  const command = [node, quoteShell(settings.script), 'pair', quoteShell(title), ...(writePane ? ['--allow-write'] : [])].join(' ');
  terminalCommand.value = command;
  try {
    await navigator.clipboard.writeText(command);
    terminalCommand.hidden = true;
    copyStatus.textContent = 'Copied. Paste the command into Terminal and press Return.';
  } catch {
    terminalCommand.hidden = false;
    terminalCommand.focus();
    terminalCommand.select();
    const copied = typeof document.execCommand === 'function' && document.execCommand('copy');
    copyStatus.textContent = copied ? 'Copied. Paste the command into Terminal and press Return.'
      : 'The command is selected. Press Command-C to copy it.';
  }
});

form.addEventListener('submit', async (event) => {
  event.preventDefault();
  pairButton.disabled = true;
  const code = codeInput.value.trim();
  codeInput.value = '';
  try {
    const current = await identity();
    const writeCapable = writePane && typeof Word !== 'undefined'
      && Office.context.requirements.isSetSupported('WordApi', '1.3');
    const reply = await post('/pair', { code, title: titleInput.value.trim(), ...current, writeCapable });
    token = reply.token;
    pinnedIdentity = current;
    writeEnabled = reply.writeEnabled === true;
    statusText.textContent = 'Paired with ' + reply.name + '. '
      + (writeEnabled ? 'Document-wide reading and editing enabled.' : 'Bridge access is read-only.');
    form.hidden = true;
    disconnect.hidden = false;
    void poll(token);
  } catch (error) {
    clearPairing(error.message);
  }
});

disconnect.addEventListener('click', async () => {
  const sessionToken = token;
  clearPairing('Disconnected.');
  if (sessionToken) {
    try {
      await post('/disconnect', {}, sessionToken);
    } catch {
      // A stopped or closed pane also loses its lease.
    }
  }
});
