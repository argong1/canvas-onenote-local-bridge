// Submit local files to a Canvas assignment without pasting base64 into an agent chat.
// Starts the Canvas MCP server through canvas-mcp.ps1, which loads the token itself,
// so this script never reads it. Without --submit it only previews.
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { spawn } = require('child_process');

const USAGE = `Usage: node submit-file.js --course <id> --assignment <id> --file <path> [--file <path> ...] [--submit]

  --submit            Upload and submit. Without it, nothing is sent to Canvas.
  --launcher <path>   Canvas MCP launcher script (default: canvas-mcp.ps1 next to this file).`;

const VERIFY_LIMIT = 10 * 1024 * 1024; // download_file refuses anything larger
const MIME = {
  pdf: 'application/pdf',
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  ppt: 'application/vnd.ms-powerpoint',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  xls: 'application/vnd.ms-excel',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  txt: 'text/plain',
  csv: 'text/csv',
  zip: 'application/zip',
  mp4: 'video/mp4',
};

function parseArgs(argv) {
  const options = { files: [], submit: false, launcher: path.join(__dirname, 'canvas-mcp.ps1') };
  for (let i = 0; i < argv.length; i++) {
    const flag = argv[i];
    if (flag === '--submit') { options.submit = true; continue; }
    const value = argv[++i];
    if (value === undefined || value.startsWith('--')) throw new Error(`${flag} needs a value\n\n${USAGE}`);
    if (flag === '--course') options.course = value;
    else if (flag === '--assignment') options.assignment = value;
    else if (flag === '--file') options.files.push(path.resolve(value));
    else if (flag === '--launcher') options.launcher = path.resolve(value);
    else throw new Error(`Unknown option ${flag}\n\n${USAGE}`);
  }
  if (!/^\d+$/.test(options.course || '') || !/^\d+$/.test(options.assignment || '') || !options.files.length) {
    throw new Error(USAGE);
  }
  return options;
}

const redact = s => String(s).replace(/\d+~[A-Za-z0-9]{20,}/g, '<hidden>');
const sha256 = buffer => crypto.createHash('sha256').update(buffer).digest('hex');

function startServer(launcher) {
  const child = spawn('powershell.exe', ['-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', launcher], { stdio: ['pipe', 'pipe', 'pipe'] });
  const waiting = new Map();
  let buffer = '';
  let nextId = 1;
  let stopped = null;

  const fail = error => {
    stopped = error;
    for (const pending of waiting.values()) pending.reject(error);
    waiting.clear();
  };
  child.on('error', fail);
  child.on('exit', code => fail(new Error(`Canvas server stopped (exit code ${code})`)));
  child.stdin.on('error', () => {});
  child.stderr.on('data', d => process.stderr.write(redact(d)));
  child.stdout.setEncoding('utf8');
  child.stdout.on('data', d => {
    buffer += d;
    let newline;
    while ((newline = buffer.indexOf('\n')) >= 0) {
      const line = buffer.slice(0, newline).trim();
      buffer = buffer.slice(newline + 1);
      if (!line.startsWith('{')) continue;
      let message;
      try { message = JSON.parse(line); } catch { continue; }
      const pending = waiting.get(message.id);
      if (!pending) continue;
      waiting.delete(message.id);
      if (message.error) pending.reject(new Error(redact(message.error.message)));
      else pending.resolve(message.result);
    }
  });

  const send = message => child.stdin.write(JSON.stringify({ jsonrpc: '2.0', ...message }) + '\n');
  const request = (method, params) => new Promise((resolve, reject) => {
    if (stopped) return reject(stopped);
    const id = nextId++;
    const timer = setTimeout(() => { waiting.delete(id); reject(new Error(`${method} timed out`)); }, 180000);
    waiting.set(id, {
      resolve: value => { clearTimeout(timer); resolve(value); },
      reject: error => { clearTimeout(timer); reject(error); },
    });
    send({ id, method, params });
  });

  return {
    async connect() {
      await request('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'submit-file', version: '1.0' } });
      send({ method: 'notifications/initialized' });
    },
    async call(name, args) {
      const result = await request('tools/call', { name, arguments: args });
      if (result.isError) {
        const text = (result.content || []).map(c => c.text || '').join('');
        throw new Error(`${name}: ${redact(text).slice(0, 400)}`);
      }
      return result;
    },
    async callJson(name, args) {
      const result = await this.call(name, args);
      return JSON.parse((result.content || []).map(c => c.text || '').join(''));
    },
    close() {
      child.stdin.end();
      setTimeout(() => child.kill(), 1500).unref();
    },
  };
}

// Every string in a tool result, including those inside JSON-encoded text.
function strings(value, found = []) {
  if (typeof value === 'string') {
    found.push(value);
    if (value.startsWith('{')) { try { strings(JSON.parse(value), found); } catch {} }
  } else if (value && typeof value === 'object') {
    Object.values(value).forEach(v => strings(v, found));
  }
  return found;
}

async function matchesCanvasCopy(server, fileId, local) {
  const result = await server.call('download_file', { file_id: String(fileId) });
  const expected = sha256(local);
  return strings(result).some(s => sha256(Buffer.from(s, 'base64')) === expected || sha256(Buffer.from(s, 'utf8')) === expected);
}

async function main() {
  const options = parseArgs(process.argv.slice(2));
  const files = options.files.map(filePath => {
    const bytes = fs.readFileSync(filePath);
    if (!bytes.length) throw new Error(`${filePath} is empty`);
    const name = path.basename(filePath);
    const extension = path.extname(name).slice(1).toLowerCase();
    return { name, extension, bytes, type: MIME[extension] || 'application/octet-stream' };
  });

  const server = startServer(options.launcher);
  try {
    await server.connect();
    const ids = { course_id: options.course, assignment_id: options.assignment };
    const assignment = await server.callJson('get_assignment', { ...ids, include: ['submission'] });
    const submission = assignment.submission || {};
    const attempts = assignment.allowed_attempts > 0 ? assignment.allowed_attempts + (submission.extra_attempts || 0) : 'unlimited';

    console.log(`Assignment: ${assignment.name}`);
    console.log(`Due:        ${assignment.due_at ? new Date(assignment.due_at).toLocaleString() : 'no due date'}`);
    console.log(`Current:    ${submission.workflow_state || 'unknown'}, attempts used ${submission.attempt || 0} of ${attempts}`);
    for (const file of files) console.log(`File:       ${file.name} (${file.bytes.length} bytes)`);

    if (!(assignment.submission_types || []).includes('online_upload')) throw new Error('This assignment does not accept file uploads.');
    if (assignment.locked_for_user) throw new Error('This assignment is locked.');
    if (attempts !== 'unlimited' && (submission.attempt || 0) >= attempts) throw new Error('No submission attempts are left.');
    const allowed = (assignment.allowed_extensions || []).map(e => e.toLowerCase());
    const rejected = allowed.length ? files.filter(f => !allowed.includes(f.extension)) : [];
    if (rejected.length) throw new Error(`Not an allowed file type: ${rejected.map(f => f.name).join(', ')} (allowed: ${allowed.join(', ')})`);

    if (!options.submit) {
      console.log('\nPreview only. Nothing was sent. Add --submit to upload and submit.');
      return;
    }

    for (const file of files) {
      const uploaded = await server.callJson('upload_submission_file', { ...ids, name: file.name, content_base64: file.bytes.toString('base64'), content_type: file.type });
      if (!uploaded.id || Number(uploaded.size) !== file.bytes.length) {
        throw new Error(`Upload of ${file.name} does not match the local file. Nothing was submitted.`);
      }
      file.id = String(uploaded.id);
      console.log(`Uploaded:   ${file.name}`);
    }

    let result;
    try {
      result = await server.callJson('submit_assignment', { ...ids, submission_type: 'online_upload', file_ids: files.map(f => f.id) });
    } catch (error) {
      throw new Error(`${error.message}\nThe submission may or may not have gone through. Check Canvas before retrying.`);
    }
    console.log(`Submitted:  ${result.workflow_state} at ${new Date(result.submitted_at).toLocaleString()} (attempt ${result.attempt})`);

    for (const file of files) {
      if (file.bytes.length > VERIFY_LIMIT) {
        console.log(`Not verified: ${file.name} is over the 10 MB download limit. Open it in Canvas to check.`);
        continue;
      }
      let same = false;
      try { same = await matchesCanvasCopy(server, file.id, file.bytes); } catch (error) { console.error(redact(error.message)); }
      if (same) {
        console.log(`Verified:   Canvas copy of ${file.name} is identical`);
      } else {
        console.error(`Submitted, but could not verify ${file.name}. Open it in Canvas to check.`);
        process.exitCode = 2;
      }
    }
  } finally {
    server.close();
  }
}

main().catch(error => {
  console.error(redact(error.message));
  process.exitCode = 1;
});
