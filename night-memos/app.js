'use strict';
/* Night Memos: last night's voice memos -> transcripts (audio model via OpenRouter) -> report (Claude via OpenRouter).
   Everything runs in the browser. The OpenRouter key and Google token never leave this device except to
   openrouter.ai and googleapis.com. */

const OR_BASE = 'https://openrouter.ai/api/v1';
const DEFAULT_STT = 'openai/whisper-large-v3';
const DEFAULT_REPORT = 'anthropic/claude-sonnet-5.5';
const DRIVE_SCOPES = 'https://www.googleapis.com/auth/drive.readonly https://www.googleapis.com/auth/drive.file';
const DIRECT_MAX = 15 * 1024 * 1024;   // mp3/wav this small are sent as-is to chat models
const STT_DIRECT_MAX = 10 * 1024 * 1024; // files this small go to Whisper-style models as they are
const CHUNK_SECONDS = 300;              // longer audio is split into 5-minute pieces
const RATE = 16000;

const DEFAULT_INSTRUCTIONS = `Write the report in Markdown, in the same language I spoke in.
Sections:
## Summary: 3-5 sentences on what last night was about.
## To-dos: concrete action items as "- [ ]" bullets, with who/when if I said it.
## Ideas & thoughts: the main ideas grouped by topic, keeping my own words where they matter.
## People, places & things mentioned
## Open questions: things I was unsure about or wanted to look up.
## Timeline: one line per memo with its time and what it was about.
Leave out any section that would be empty. Do not invent anything that is not in the memos. Mark words you can't make out as [unclear].`;

const $ = id => document.getElementById(id);
const store = {
  get(k, d) { try { const v = localStorage.getItem('nm.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { localStorage.setItem('nm.' + k, JSON.stringify(v)); },
  del(k) { localStorage.removeItem('nm.' + k); },
};

let settings = Object.assign({
  key: '', sttModel: '', reportModel: '', start: '18:00', end: '10:00',
  folder: '', clientId: '', instructions: DEFAULT_INSTRUCTIONS,
}, store.get('settings', {}));
// v2: transcription moved to Whisper. Drop an old Gemini choice that was only ever the default.
if (!settings.v) {
  if (/^google\/gemini-(2\.5-flash|helium)$/.test(settings.sttModel || '')) settings.sttModel = '';
  settings.v = 2; store.set('settings', settings);
}

let memos = [];
let models = null;          // OpenRouter model list
let audioModels = [];       // models that can transcribe, Whisper-style first
let currentReport = null;   // {date, markdown, transcripts, created}
let gToken = null, gTokenExp = 0, tokenClient = null;

/* ---------- small helpers ---------- */
function toast(msg, ms = 2600) {
  const t = $('toast'); t.textContent = msg; t.hidden = false;
  clearTimeout(toast._t); toast._t = setTimeout(() => { t.hidden = true; }, ms);
}
function esc(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function pad(n) { return String(n).padStart(2, '0'); }
function ymd(d) { return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
function hm(d) { return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }); }
function fmtDay(d) { return d.toLocaleDateString([], { weekday: 'short', month: 'short', day: 'numeric' }); }
function fmtSize(b) { return b > 1048576 ? (b / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(b / 1024)) + ' KB'; }
function sttModel() { return settings.sttModel || DEFAULT_STT; }
function reportModel() { return settings.reportModel || DEFAULT_REPORT; }

/* ---------- the night window ---------- */
function nightWindow() {
  const [y, m, d] = $('night-date').value.split('-').map(Number);
  const [sh, sm] = settings.start.split(':').map(Number);
  const [eh, em] = settings.end.split(':').map(Number);
  const start = new Date(y, m - 1, d, sh, sm);
  let end = new Date(y, m - 1, d, eh, em);
  if (end <= start) end = new Date(y, m - 1, d + 1, eh, em);
  return { start, end };
}
function inWindow(t) { if (!t) return null; const w = nightWindow(); return t >= w.start && t < w.end; }
function updateWindowLabel() {
  const w = nightWindow();
  $('window-label').textContent = `${fmtDay(w.start)} ${hm(w.start)} → ${fmtDay(w.end)} ${hm(w.end)}`;
  memos.forEach(mm => { const iw = inWindow(mm.time); if (iw !== null) mm.checked = iw; });
  renderMemos();
}

/* Recording time from the file name, e.g. Recording_20261220_233012.m4a, 2026-12-20 23.30.12.m4a */
function timeFromName(name) {
  const r = /(20\d\d)[-_. ]?(0[1-9]|1[0-2])[-_. ]?(0[1-9]|[12]\d|3[01])[ _T-]*(?:at[ _]?)?([01]\d|2[0-3])[-_.:h ]?([0-5]\d)(?:[-_.:m ]?([0-5]\d))?/i;
  const x = name.match(r);
  if (!x) return null;
  const t = new Date(+x[1], +x[2] - 1, +x[3], +x[4], +x[5], +(x[6] || 0));
  return isNaN(t) ? null : t;
}

/* ---------- memo list ---------- */
function addMemo(mm) {
  if (memos.some(o => o.key === mm.key)) return;
  const cached = store.get('tx.' + mm.key, null);
  if (cached) { mm.transcript = cached; mm.state = 'done'; }
  const iw = inWindow(mm.time);
  mm.checked = iw === null ? true : iw;
  memos.push(mm);
}
function sortMemos() {
  memos.sort((a, b) => (a.time ? a.time.getTime() : Infinity) - (b.time ? b.time.getTime() : Infinity) || a.name.localeCompare(b.name));
}
function renderMemos() {
  $('memo-card').hidden = memos.length === 0;
  const n = memos.filter(m => m.checked).length;
  $('memo-count').textContent = `${n} of ${memos.length} selected`;
  const ul = $('memo-list'); ul.innerHTML = '';
  memos.forEach((mm, i) => {
    const li = document.createElement('li');
    const iw = inWindow(mm.time);
    if (iw === false) li.className = 'out-window';
    const when = mm.time ? `${fmtDay(mm.time)} ${hm(mm.time)} <span title="where the time came from">(${mm.timeSource})</span>` : 'time unknown';
    const st = { done: ['st-done', 'transcribed'], work: ['st-work', mm.progress || 'working…'], err: ['st-err', mm.error || 'failed'] }[mm.state];
    li.innerHTML = `<input type="checkbox" ${mm.checked ? 'checked' : ''} aria-label="include">
      <div class="memo-main"><div class="memo-name">${esc(mm.name)}</div>
      <div class="memo-sub">${when}${mm.size ? ' · ' + fmtSize(mm.size) : ''}${iw === false ? ' · outside last night' : ''}</div>
      ${st ? `<div class="memo-state ${st[0]}">${esc(st[1])}</div>` : ''}</div>`;
    li.querySelector('input').addEventListener('change', e => { memos[i].checked = e.target.checked; renderMemos(); });
    ul.appendChild(li);
  });
}

/* ---------- local files ---------- */
function onFiles(list) {
  for (const f of list) {
    const fromName = timeFromName(f.name);
    addMemo({
      key: `file:${f.name}:${f.size}:${f.lastModified}`, name: f.name, size: f.size, file: f,
      time: fromName || (f.lastModified ? new Date(f.lastModified) : null),
      timeSource: fromName ? 'from name' : 'file time',
    });
  }
  sortMemos(); renderMemos();
}

/* ---------- Google Drive ---------- */
function folderId(link) {
  const s = (link || '').trim();
  const m = s.match(/\/folders\/([\w-]+)/) || s.match(/[?&]id=([\w-]+)/);
  if (m) return m[1];
  return /^[\w-]{10,}$/.test(s) ? s : '';
}
function loadGis() {
  if (!settings.clientId || tokenClient) return;
  const boot = () => {
    tokenClient = google.accounts.oauth2.initTokenClient({
      client_id: settings.clientId, scope: DRIVE_SCOPES, callback: () => {},
    });
  };
  if (window.google && google.accounts) return boot();
  if (document.getElementById('gis')) return;
  const s = document.createElement('script');
  s.id = 'gis'; s.src = 'https://accounts.google.com/gsi/client'; s.async = true; s.onload = boot;
  document.head.appendChild(s);
}
// Must be called straight from a tap, or the phone blocks the Google sign-in popup.
function driveToken() {
  if (gToken && Date.now() < gTokenExp - 60000) return Promise.resolve(gToken);
  if (!tokenClient) return Promise.reject(new Error('Google sign-in is still loading. Try again in a second.'));
  return new Promise((resolve, reject) => {
    tokenClient.callback = r => {
      if (r.error) return reject(new Error('Google sign-in: ' + r.error));
      gToken = r.access_token; gTokenExp = Date.now() + (r.expires_in || 3600) * 1000; resolve(gToken);
    };
    tokenClient.error_callback = e => reject(new Error('Google sign-in: ' + (e.message || e.type || 'cancelled')));
    tokenClient.requestAccessToken({ prompt: gToken ? '' : undefined });
  });
}
async function gfetch(url, opts = {}) {
  const tok = await driveToken();
  const res = await fetch(url, { ...opts, headers: { ...(opts.headers || {}), Authorization: 'Bearer ' + tok } });
  if (!res.ok) {
    let msg = res.status + ' ' + res.statusText;
    try { const j = await res.json(); msg = (j.error && j.error.message) || msg; } catch {}
    const err = new Error('Google Drive: ' + msg); err.status = res.status; throw err;
  }
  return res;
}
async function loadFromDrive() {
  const id = folderId(settings.folder);
  if (!settings.clientId || !id) {
    toast('Add the Drive folder link and Google Client ID in Settings first.');
    openSettings(); return;
  }
  const tokenP = driveToken(); // start sign-in inside the tap
  $('btn-drive').disabled = true; $('btn-drive').textContent = 'Loading…';
  try {
    await tokenP;
    const w = nightWindow();
    const from = new Date(w.start.getTime() - 2 * 864e5).toISOString();
    const to = new Date(w.end.getTime() + 2 * 864e5).toISOString();
    const q = `'${id}' in parents and trashed=false and createdTime > '${from}' and createdTime < '${to}' and ` +
      `(mimeType contains 'audio/' or mimeType = 'video/mp4' or mimeType = 'video/3gpp' or mimeType = 'video/webm' or mimeType = 'application/octet-stream')`;
    const url = 'https://www.googleapis.com/drive/v3/files?' + new URLSearchParams({
      q, fields: 'files(id,name,size,mimeType,createdTime)', orderBy: 'createdTime', pageSize: '200',
      supportsAllDrives: 'true', includeItemsFromAllDrives: 'true',
    });
    const j = await (await gfetch(url)).json();
    const files = j.files || [];
    files.forEach(f => {
      const fromName = timeFromName(f.name);
      addMemo({
        key: 'drive:' + f.id, driveId: f.id, name: f.name, size: +f.size || 0, mime: f.mimeType,
        time: fromName || new Date(f.createdTime), timeSource: fromName ? 'from name' : 'upload time',
      });
    });
    sortMemos(); renderMemos();
    toast(files.length ? `Found ${files.length} audio file${files.length > 1 ? 's' : ''} around that night.` : 'No audio files in that folder around that night.');
  } catch (e) {
    toast(e.message, 5000);
  } finally {
    $('btn-drive').disabled = false; $('btn-drive').textContent = 'Load from Google Drive';
  }
}
async function memoBlob(mm) {
  if (mm.file) return mm.file;
  const res = await gfetch(`https://www.googleapis.com/drive/v3/files/${mm.driveId}?alt=media&supportsAllDrives=true`);
  return res.blob();
}

/* ---------- audio preparation ---------- */
function blobToBase64(blob) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(String(r.result).split(',')[1] || '');
    r.onerror = () => rej(r.error);
    r.readAsDataURL(blob);
  });
}
function extOf(name, mime) {
  const e = (name.split('.').pop() || '').toLowerCase();
  if (e && e !== name.toLowerCase()) return e;
  return ({ 'audio/mpeg': 'mp3', 'audio/wav': 'wav', 'audio/x-wav': 'wav', 'audio/mp4': 'm4a', 'audio/x-m4a': 'm4a', 'audio/aac': 'aac', 'audio/ogg': 'ogg', 'audio/flac': 'flac', 'audio/webm': 'webm' })[mime] || 'm4a';
}
function mono(buf) {
  if (buf.numberOfChannels === 1) return buf.getChannelData(0);
  const out = new Float32Array(buf.length);
  for (let c = 0; c < buf.numberOfChannels; c++) {
    const ch = buf.getChannelData(c);
    for (let i = 0; i < ch.length; i++) out[i] += ch[i] / buf.numberOfChannels;
  }
  return out;
}
function resample(data, from, to) {
  if (from === to) return data;
  const ratio = from / to, n = Math.floor(data.length / ratio), out = new Float32Array(n);
  for (let i = 0; i < n; i++) {
    const p = i * ratio, j = Math.floor(p), f = p - j;
    out[i] = data[j] * (1 - f) + (data[j + 1] || 0) * f;
  }
  return out;
}
async function decode16k(arrayBuffer) {
  try {
    const ctx = new OfflineAudioContext(1, RATE, RATE);
    const buf = await ctx.decodeAudioData(arrayBuffer.slice(0));
    return resample(mono(buf), buf.sampleRate, RATE);
  } catch {
    const AC = window.AudioContext || window.webkitAudioContext;
    const ctx = new AC();
    try {
      const buf = await new Promise((res, rej) => ctx.decodeAudioData(arrayBuffer, res, rej));
      return resample(mono(buf), buf.sampleRate, RATE);
    } finally { ctx.close && ctx.close(); }
  }
}
function wav(samples) {
  const b = new ArrayBuffer(44 + samples.length * 2), v = new DataView(b);
  const w = (o, s) => { for (let i = 0; i < s.length; i++) v.setUint8(o + i, s.charCodeAt(i)); };
  w(0, 'RIFF'); v.setUint32(4, 36 + samples.length * 2, true); w(8, 'WAVE'); w(12, 'fmt ');
  v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, 1, true);
  v.setUint32(24, RATE, true); v.setUint32(28, RATE * 2, true); v.setUint16(32, 2, true); v.setUint16(34, 16, true);
  w(36, 'data'); v.setUint32(40, samples.length * 2, true);
  for (let i = 0; i < samples.length; i++) {
    const s = Math.max(-1, Math.min(1, samples[i]));
    v.setInt16(44 + i * 2, s < 0 ? s * 0x8000 : s * 0x7fff, true);
  }
  return new Blob([b], { type: 'audio/wav' });
}
/* Returns [{blob, format, original}] pieces ready for the transcription model.
   Small files in a common format are sent as they are; anything else is decoded on the phone
   and cut into 5-minute 16 kHz mono WAV pieces. forceSplit skips the as-is step. */
const STT_FORMATS = ['mp3', 'wav', 'm4a', 'mp4', 'aac', 'ogg', 'oga', 'webm', 'flac', 'opus', 'mpga', 'mpeg'];
async function audioPieces(blob, name, mime, stt, forceSplit) {
  const ext = extOf(name, mime);
  if (!forceSplit) {
    if (stt && STT_FORMATS.includes(ext) && blob.size <= STT_DIRECT_MAX) return [{ blob, format: ext, original: true }];
    if (!stt && (ext === 'mp3' || ext === 'wav') && blob.size <= DIRECT_MAX) return [{ blob, format: ext, original: true }];
  }
  let samples;
  try { samples = await decode16k(await blob.arrayBuffer()); }
  catch (e) {
    if (!forceSplit && blob.size <= DIRECT_MAX) return [{ blob, format: ext, original: true }]; // let the model try the original
    throw new Error(`This phone can't decode this ${ext} file${forceSplit ? '' : ' and it is too big to send as-is'}.`);
  }
  if (!samples.length) throw new Error('The audio file is empty.');
  const per = CHUNK_SECONDS * RATE, out = [];
  for (let i = 0; i < samples.length; i += per) out.push({ blob: wav(samples.subarray(i, i + per)), format: 'wav' });
  return out;
}

/* ---------- OpenRouter ---------- */
function orHeaders() {
  return {
    Authorization: 'Bearer ' + settings.key, 'Content-Type': 'application/json',
    'HTTP-Referer': location.origin, 'X-Title': 'Night Memos',
  };
}
async function orError(res) {
  let msg = `${res.status} ${res.statusText}`;
  try { const j = await res.json(); msg = (j.error && (j.error.metadata && j.error.metadata.raw ? j.error.message + ': ' + j.error.metadata.raw : j.error.message)) || msg; } catch {}
  if (res.status === 401) msg = 'OpenRouter rejected the API key. Check it in Settings.';
  if (res.status === 402) msg = 'OpenRouter says the account is out of credits.';
  const e = new Error(msg); e.status = res.status; return e;
}
function textOf(content) {
  if (typeof content === 'string') return content;
  if (Array.isArray(content)) return content.map(p => p.text || '').join('');
  return '';
}
/* Dedicated speech-to-text models (Whisper and friends) use OpenRouter's /audio/transcriptions;
   chat models that accept audio (Gemini, Voxtral...) get the audio inside a chat message. */
function isStt(id) {
  const m = models && models.find(x => x.id === id);
  if (m) return ((m.architecture && m.architecture.output_modalities) || []).includes('transcription');
  return /whisper|transcribe/i.test(id);
}
async function transcribeStt(piece, idx) {
  const fd = new FormData();
  fd.append('file', piece.blob, `memo-part${idx + 1}.${piece.format}`);
  fd.append('model', sttModel());
  fd.append('response_format', 'json');
  const res = await fetch(OR_BASE + '/audio/transcriptions', {
    method: 'POST', body: fd,
    headers: { Authorization: 'Bearer ' + settings.key, 'HTTP-Referer': location.origin, 'X-Title': 'Night Memos' },
  });
  if (!res.ok) throw await orError(res);
  const j = await res.json();
  if (j.error) throw new Error(j.error.message || 'transcription failed');
  return String(j.text || '').trim() || '[no speech]';
}
async function transcribePiece(piece, idx, total) {
  if (isStt(sttModel())) return transcribeStt(piece, idx);
  const data = await blobToBase64(piece.blob);
  const part = total > 1 ? ` This is part ${idx + 1} of ${total} of one recording.` : '';
  const res = await fetch(OR_BASE + '/chat/completions', {
    method: 'POST', headers: orHeaders(),
    body: JSON.stringify({
      model: sttModel(), temperature: 0,
      messages: [{
        role: 'user', content: [
          { type: 'text', text: `Transcribe this voice memo word for word, in the language spoken.${part} Output only the transcript, with paragraph breaks where the speaker pauses. If there is no speech, output exactly: [no speech]` },
          { type: 'input_audio', input_audio: { data, format: piece.format } },
        ],
      }],
    }),
  });
  if (!res.ok) throw await orError(res);
  const j = await res.json();
  if (j.error) throw new Error(j.error.message || 'transcription failed');
  return textOf(j.choices && j.choices[0] && j.choices[0].message && j.choices[0].message.content).trim();
}
async function transcribe(mm) {
  mm.state = 'work'; mm.progress = mm.driveId ? 'downloading…' : 'reading…'; renderMemos();
  const blob = await memoBlob(mm);
  mm.progress = 'preparing audio…'; renderMemos();
  const stt = isStt(sttModel());
  const runAll = async pieces => {
    const texts = [];
    for (let i = 0; i < pieces.length; i++) {
      mm.progress = pieces.length > 1 ? `transcribing part ${i + 1}/${pieces.length}…` : 'transcribing…'; renderMemos();
      texts.push(await transcribePiece(pieces[i], i, pieces.length));
    }
    return texts;
  };
  const pieces = await audioPieces(blob, mm.name, mm.mime || blob.type, stt, false);
  let texts;
  try { texts = await runAll(pieces); }
  catch (e) {
    // The model refused the file as it was (format, size or timeout): convert it on the phone and try again.
    if (!(pieces.length === 1 && pieces[0].original) || [401, 402, 429].includes(e.status)) throw e;
    mm.progress = 'converting audio…'; renderMemos();
    texts = await runAll(await audioPieces(blob, mm.name, mm.mime || blob.type, stt, true));
  }
  mm.transcript = texts.join('\n\n');
  mm.state = 'done';
  store.set('tx.' + mm.key, mm.transcript);
  renderMemos();
}
function transcriptsText(list) {
  return list.map((mm, i) => `### Memo ${i + 1} · ${mm.time ? fmtDay(mm.time) + ' ' + hm(mm.time) : 'time unknown'} · ${mm.name}\n${mm.transcript}`).join('\n\n');
}
async function streamReport(list, onText) {
  const w = nightWindow();
  const tz = Intl.DateTimeFormat().resolvedOptions().timeZone;
  const sys = `You turn a person's late-night voice memos into a clear report they read the next morning.\n\n${settings.instructions}`;
  const user = `Night of ${fmtDay(w.start)} (${hm(w.start)} to ${fmtDay(w.end)} ${hm(w.end)}, timezone ${tz}). ${list.length} memo${list.length > 1 ? 's' : ''}, in time order. Times marked "upload time" are when the file reached Drive, not when it was recorded.\n\n${transcriptsText(list)}`;
  const res = await fetch(OR_BASE + '/chat/completions', {
    method: 'POST', headers: orHeaders(),
    body: JSON.stringify({ model: reportModel(), stream: true, max_tokens: 16000,
      messages: [{ role: 'system', content: sys }, { role: 'user', content: user }] }),
  });
  if (!res.ok) throw await orError(res);
  let full = '';
  if (!res.body || !res.body.getReader) {
    const j = await res.json(); full = textOf(j.choices[0].message.content); onText(full); return full;
  }
  const reader = res.body.getReader(), dec = new TextDecoder();
  let buf = '';
  for (;;) {
    const { value, done } = await reader.read();
    if (done) break;
    buf += dec.decode(value, { stream: true });
    let nl;
    while ((nl = buf.indexOf('\n')) >= 0) {
      const line = buf.slice(0, nl).trim(); buf = buf.slice(nl + 1);
      if (!line.startsWith('data:')) continue;
      const data = line.slice(5).trim();
      if (data === '[DONE]') return full;
      let j; try { j = JSON.parse(data); } catch { continue; }
      if (j.error) throw new Error(j.error.message || 'report failed');
      const d = j.choices && j.choices[0] && j.choices[0].delta && j.choices[0].delta.content;
      if (d) { full += d; onText(full); }
    }
  }
  return full;
}

/* ---------- run ---------- */
async function run() {
  if (!settings.key) { toast('Paste your OpenRouter API key in Settings first.'); openSettings(); return; }
  const list = memos.filter(m => m.checked);
  if (!list.length) { toast('Tick at least one memo.'); return; }
  if (list.some(m => m.driveId && m.state !== 'done')) {
    try { await driveToken(); } catch (e) { toast(e.message, 5000); return; }
  }
  const btn = $('btn-run'); btn.disabled = true;
  let lock = null;
  try { lock = navigator.wakeLock && await navigator.wakeLock.request('screen'); } catch {}
  const status = $('run-status');
  try {
    let failed = 0;
    for (const [i, mm] of list.entries()) {
      if (mm.state === 'done' && mm.transcript) continue;
      status.textContent = `Transcribing memo ${i + 1} of ${list.length}… keep this screen open.`;
      try { await transcribe(mm); }
      catch (e) { failed++; mm.state = 'err'; mm.error = e.message; renderMemos(); }
    }
    const ok = list.filter(m => m.state === 'done' && m.transcript);
    if (!ok.length) { status.textContent = 'No memo could be transcribed. See the errors above.'; return; }
    status.textContent = `Writing the report${failed ? ` (${failed} memo${failed > 1 ? 's' : ''} failed and ${failed > 1 ? 'are' : 'is'} left out)` : ''}…`;
    $('report-card').hidden = false;
    const el = $('report'); el.classList.add('streaming'); el.innerHTML = '';
    $('transcripts').hidden = true;
    el.scrollIntoView({ behavior: 'smooth', block: 'start' });
    const md = await streamReport(ok, t => { el.innerHTML = renderMd(t); });
    el.classList.remove('streaming');
    currentReport = { id: Date.now(), date: $('night-date').value, created: new Date().toISOString(),
      markdown: md, transcripts: transcriptsText(ok), model: reportModel() };
    saveHistory(currentReport); showReport(currentReport);
    status.textContent = failed ? `Done, but ${failed} memo${failed > 1 ? 's' : ''} failed. Tap the button again to retry them.` : 'Done.';
  } catch (e) {
    $('report').classList.remove('streaming');
    status.textContent = 'Error: ' + e.message;
  } finally {
    btn.disabled = false;
    if (lock) lock.release().catch(() => {});
  }
}

/* ---------- report display / history ---------- */
function renderMd(md) {
  const lines = md.replace(/\r/g, '').split('\n');
  let html = '', list = null, para = [];
  const inline = s => esc(s)
    .replace(/`([^`]+)`/g, '<code>$1</code>')
    .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
    .replace(/(^|[^*])\*([^*\s][^*]*)\*/g, '$1<em>$2</em>');
  const flushP = () => { if (para.length) { html += `<p>${para.map(inline).join('<br>')}</p>`; para = []; } };
  const flushL = () => { if (list) { html += `</${list}>`; list = null; } };
  for (const raw of lines) {
    const line = raw.trimEnd();
    let m;
    if (!line.trim()) { flushP(); flushL(); continue; }
    if ((m = line.match(/^(#{1,4})\s+(.*)$/))) { flushP(); flushL(); const l = Math.min(m[1].length, 3); html += `<h${l}>${inline(m[2])}</h${l}>`; continue; }
    if ((m = line.match(/^\s*[-*+]\s+(?:\[( |x|X)\]\s+)?(.*)$/))) {
      flushP(); if (list !== 'ul') { flushL(); html += '<ul>'; list = 'ul'; }
      const box = m[1] === undefined ? '' : (m[1] === ' ' ? '☐ ' : '☑ ');
      html += `<li>${box}${inline(m[2])}</li>`; continue;
    }
    if ((m = line.match(/^\s*\d+[.)]\s+(.*)$/))) { flushP(); if (list !== 'ol') { flushL(); html += '<ol>'; list = 'ol'; } html += `<li>${inline(m[1])}</li>`; continue; }
    if (/^\s*(---|\*\*\*)\s*$/.test(line)) { flushP(); flushL(); html += '<hr>'; continue; }
    flushL(); para.push(line);
  }
  flushP(); flushL();
  return html;
}
function showReport(r) {
  currentReport = r;
  $('report-card').hidden = false;
  $('report').innerHTML = renderMd(r.markdown);
  $('report-meta').textContent = `${r.date} · ${new Date(r.created).toLocaleString([], { dateStyle: 'short', timeStyle: 'short' })}`;
  $('transcripts').textContent = r.transcripts; $('transcripts').hidden = true;
}
function saveHistory(r) {
  const h = store.get('history', []); h.unshift(r); store.set('history', h.slice(0, 30)); renderHistory();
}
function renderHistory() {
  const h = store.get('history', []);
  $('history-card').hidden = !h.length;
  const ul = $('history'); ul.innerHTML = '';
  h.forEach(r => {
    const li = document.createElement('li');
    li.innerHTML = `<span>Night of ${esc(r.date)}<br><span class="muted small">${new Date(r.created).toLocaleString([], { dateStyle: 'short', timeStyle: 'short' })}</span></span>`;
    const b = document.createElement('button'); b.className = 'link'; b.textContent = 'Open';
    b.onclick = () => { showReport(r); $('report-card').scrollIntoView({ behavior: 'smooth' }); };
    li.appendChild(b); ul.appendChild(li);
  });
}
async function shareReport() {
  if (!currentReport) return;
  const text = currentReport.markdown;
  if (navigator.share) { try { await navigator.share({ title: `Night report ${currentReport.date}`, text }); return; } catch (e) { if (e.name === 'AbortError') return; } }
  copyReport();
}
async function copyReport() {
  if (!currentReport) return;
  try { await navigator.clipboard.writeText(currentReport.markdown); toast('Report copied.'); }
  catch { toast('Copy failed. Long-press the report to select it.'); }
}
async function saveToDrive() {
  if (!currentReport) return;
  if (!settings.clientId) { toast('Add the Google Client ID in Settings first.'); openSettings(); return; }
  const tokenP = driveToken();
  const btn = $('btn-save-drive'); btn.disabled = true;
  try {
    await tokenP;
    const html = `<html><body><h1>Night report: ${esc(currentReport.date)}</h1>${renderMd(currentReport.markdown)}<hr><h2>Transcripts</h2>${renderMd(currentReport.transcripts)}</body></html>`;
    const upload = async parents => {
      const meta = { name: `Night report ${currentReport.date}`, mimeType: 'application/vnd.google-apps.document' };
      if (parents) meta.parents = parents;
      const boundary = 'nm' + Math.random().toString(36).slice(2);
      const body = new Blob([
        `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(meta)}\r\n`,
        `--${boundary}\r\nContent-Type: text/html; charset=UTF-8\r\n\r\n${html}\r\n--${boundary}--`,
      ]);
      const res = await gfetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true&fields=id,webViewLink', {
        method: 'POST', headers: { 'Content-Type': `multipart/related; boundary=${boundary}` }, body,
      });
      return res.json();
    };
    const fid = folderId(settings.folder);
    let j;
    try { j = await upload(fid ? [fid] : null); }
    catch (e) { if (fid && (e.status === 403 || e.status === 404)) j = await upload(null); else throw e; }
    toast('Saved to Google Drive as a Google Doc.');
    if (j.webViewLink) window.open(j.webViewLink, '_blank');
  } catch (e) { toast(e.message, 5000); }
  finally { btn.disabled = false; }
}

/* ---------- settings ---------- */
function openSettings() {
  $('s-key').value = settings.key; fillSttSelect(); $('s-report-model').value = reportModel();
  $('s-start').value = settings.start; $('s-end').value = settings.end;
  $('s-folder').value = settings.folder; $('s-client').value = settings.clientId;
  $('s-instructions').value = settings.instructions;
  $('view-settings').hidden = false;
  loadModels().then(checkModels);
}
function closeSettings() { $('view-settings').hidden = true; }
function saveSettings() {
  const clientChanged = $('s-client').value.trim() !== settings.clientId;
  settings = {
    key: $('s-key').value.trim(), sttModel: $('s-stt-model').value, reportModel: $('s-report-model').value.trim(),
    start: $('s-start').value || '18:00', end: $('s-end').value || '10:00',
    folder: $('s-folder').value.trim(), clientId: $('s-client').value.trim(),
    instructions: $('s-instructions').value.trim() || DEFAULT_INSTRUCTIONS,
  };
  store.set('settings', settings);
  if (clientChanged) { tokenClient = null; gToken = null; }
  loadGis(); refreshHints(); updateWindowLabel(); closeSettings(); toast('Saved.');
}
async function loadModels() {
  if (models) return models;
  try {
    const res = await fetch(OR_BASE + '/models?output_modalities=all');
    const j = await res.json();
    models = (j.data || []).sort((a, b) => (b.created || 0) - (a.created || 0));
  } catch { models = null; return null; }
  const audio = models.filter(m => ((m.architecture && m.architecture.input_modalities) || []).includes('audio')
    && /(^|,)(text|transcription)(,|$)/.test(((m.architecture && m.architecture.output_modalities) || []).join(',')));
  // Speech-to-text models (Whisper etc.) first, then chat models that can listen.
  audio.sort((a, b) => isStt(b.id) - isStt(a.id));
  audioModels = audio;
  $('all-models').innerHTML = models.filter(m => ((m.architecture && m.architecture.output_modalities) || ['text']).includes('text')).map(m => `<option value="${esc(m.id)}">${esc(m.name || '')}</option>`).join('');
  // If the built-in defaults aren't on OpenRouter, pick the newest sensible ones instead.
  if (!settings.reportModel && !models.some(m => m.id === DEFAULT_REPORT)) {
    const s = models.find(m => /^anthropic\/claude-sonnet-[\d.]+$/.test(m.id));
    if (s) { settings.reportModel = s.id; store.set('settings', settings); }
  }
  if (!settings.sttModel && !audio.some(m => m.id === DEFAULT_STT)) {
    const g = audio.find(m => /^openai\/whisper-large/.test(m.id)) || audio.find(m => isStt(m.id) && !/:batch|:free/.test(m.id));
    if (g) { settings.sttModel = g.id; store.set('settings', settings); }
  }
  if (!$('view-settings').hidden) {
    fillSttSelect();
    if (!$('s-report-model').value || $('s-report-model').value === DEFAULT_REPORT) $('s-report-model').value = reportModel();
  }
  return models;
}
function fillSttSelect() {
  const sel = $('s-stt-model'), cur = sel.value || sttModel();
  const list = audioModels.length ? audioModels.filter(m => !/:batch$/.test(m.id)) : [{ id: cur, name: '' }];
  if (!list.some(m => m.id === cur)) list.unshift({ id: cur, name: '' });
  const label = m => (m.name ? m.name.replace(/^[^:]+:\s*/, '') : m.id) + (isStt(m.id) ? '' : ' (chat model)');
  sel.innerHTML = list.map(m => `<option value="${esc(m.id)}">${esc(label(m))}</option>`).join('');
  sel.value = cur;
}
function checkModels() {
  const el = $('model-check');
  if (!models) { el.textContent = 'Could not load the OpenRouter model list (offline?). Model names are not checked.'; return; }
  const stt = $('s-stt-model').value, rep = $('s-report-model').value.trim();
  const sm = models.find(m => m.id === stt), rm = models.find(m => m.id === rep);
  const probs = [];
  if (!sm) probs.push(`“${stt}” is not on OpenRouter.`);
  else if (!((sm.architecture && sm.architecture.input_modalities) || []).includes('audio')) probs.push(`“${stt}” does not accept audio.`);
  if (!rm) probs.push(`“${rep}” is not on OpenRouter.`);
  el.textContent = probs.length ? '⚠︎ ' + probs.join(' ') + ' Tap a field to pick from the list.' : '✓ Both models found on OpenRouter.';
}
function refreshHints() {
  $('setup-hint').hidden = !!settings.key;
  $('btn-drive').textContent = 'Load from Google Drive';
}

/* ---------- wire up ---------- */
function init() {
  const y = new Date(); y.setDate(y.getDate() - 1);
  $('night-date').value = ymd(y);
  $('night-date').addEventListener('change', updateWindowLabel);
  $('btn-settings').onclick = openSettings;
  $('btn-open-settings').onclick = openSettings;
  $('btn-close-settings').onclick = closeSettings;
  $('btn-save-settings').onclick = saveSettings;
  $('btn-reset-instructions').onclick = () => { $('s-instructions').value = DEFAULT_INSTRUCTIONS; };
  $('s-stt-model').addEventListener('change', checkModels);
  $('s-report-model').addEventListener('change', checkModels);
  $('btn-forget').onclick = () => {
    if (!confirm('Remove the API key, settings, saved transcripts and past reports from this phone?')) return;
    Object.keys(localStorage).filter(k => k.startsWith('nm.')).forEach(k => localStorage.removeItem(k));
    location.reload();
  };
  $('file-input').addEventListener('change', e => { onFiles(e.target.files); e.target.value = ''; });
  $('btn-drive').onclick = loadFromDrive;
  $('btn-clear').onclick = () => { memos = []; renderMemos(); };
  $('btn-run').onclick = run;
  $('btn-share').onclick = shareReport;
  $('btn-copy').onclick = copyReport;
  $('btn-save-drive').onclick = saveToDrive;
  $('btn-transcripts').onclick = () => { $('transcripts').hidden = !$('transcripts').hidden; };
  refreshHints(); updateWindowLabel(); renderHistory(); loadGis(); loadModels();
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
}
init();
