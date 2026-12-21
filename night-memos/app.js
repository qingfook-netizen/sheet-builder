'use strict';
/* Voice Memos: voice memos -> one Markdown transcript per memo (Whisper via OpenRouter) -> a summary
   Markdown file written from those transcripts (Claude Sonnet via OpenRouter) -> saved to Google Drive
   through the phone's Share menu. Everything runs in the browser; the OpenRouter key stays on this phone. */

const OR_BASE = 'https://openrouter.ai/api/v1';
const DEFAULT_STT = 'openai/whisper-large-v3';
const DEFAULT_REPORT = 'anthropic/claude-sonnet-5.5';
const DIRECT_MAX = 15 * 1024 * 1024;   // mp3/wav this small are sent as-is to chat models
const STT_DIRECT_MAX = 10 * 1024 * 1024; // files this small go to Whisper-style models as they are
const CHUNK_SECONDS = 300;              // longer audio is split into 5-minute pieces
const RATE = 16000;

const DEFAULT_INSTRUCTIONS = `Write in Markdown, in the same language I spoke in.
Start with:
## Key points: the most important points across all memos, as bullets, most important first.
Then:
## Summary by topic: group everything I said by topic. Summarize each topic fully: keep every idea, reason, example, number, name, date and decision, and the context around it. Shorten the wording, never the content. Mention which memo each point came from.
## To-dos: concrete action items as "- [ ]" bullets, with who/when if I said it.
## Decisions: anything I decided or concluded.
## Open questions: things I was unsure about or wanted to check.
## People, places & things mentioned
Leave out any section that would be empty. Do not invent anything that is not in the memos. Keep words marked [unclear] as they are.`;

const $ = id => document.getElementById(id);
const store = {
  get(k, d) { try { const v = localStorage.getItem('nm.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem('nm.' + k, JSON.stringify(v)); return true; } catch { return false; } },
  del(k) { localStorage.removeItem('nm.' + k); },
};

let settings = Object.assign({ key: '', sttModel: '', reportModel: '', instructions: DEFAULT_INSTRUCTIONS }, store.get('settings', {}));
if ((settings.v || 0) < 2 && /^google\/gemini-(2\.5-flash|helium)$/.test(settings.sttModel || '')) settings.sttModel = '';
if ((settings.v || 0) < 4) {
  // v4: no more "last night" report; an old default prompt is replaced by the new one.
  if (/last night/i.test(settings.instructions || '')) settings.instructions = DEFAULT_INSTRUCTIONS;
  delete settings.start; delete settings.end; delete settings.folder; delete settings.clientId;
  settings.v = 4; store.set('settings', settings);
}

let memos = [];
let models = null;          // OpenRouter model list
let audioModels = [];       // models that can transcribe, Whisper-style first
let current = null;         // {id, created, files: [{name, text}], summary}

/* ---------- small helpers ---------- */
function toast(msg, ms = 2600) {
  const t = $('toast'); t.textContent = msg; t.hidden = false;
  clearTimeout(toast._t); toast._t = setTimeout(() => { t.hidden = true; }, ms);
}
function esc(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function pad(n) { return String(n).padStart(2, '0'); }
function ymd(d) { return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
function stamp(d) { return `${ymd(d)} ${pad(d.getHours())}${pad(d.getMinutes())}`; }
function hm(d) { return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }); }
function fmtDay(d) { return d.toLocaleDateString([], { weekday: 'short', month: 'short', day: 'numeric' }); }
function fmtSize(b) { return b > 1048576 ? (b / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(b / 1024)) + ' KB'; }
function sttModel() { return settings.sttModel || DEFAULT_STT; }
function reportModel() { return settings.reportModel || DEFAULT_REPORT; }

/* Recording time from the file name, e.g. Recording_20261220_233012.m4a, 2026-12-20 23.30.12.m4a */
function timeFromName(name) {
  const r = /(20\d\d)[-_. ]?(0[1-9]|1[0-2])[-_. ]?(0[1-9]|[12]\d|3[01])[ _T-]*(?:at[ _]?)?([01]\d|2[0-3])[-_.:h ]?([0-5]\d)(?:[-_.:m ]?([0-5]\d))?/i;
  let x = name.match(r), t = null;
  if (x) t = new Date(+x[1], +x[2] - 1, +x[3], +x[4], +x[5], +(x[6] || 0));
  // Month first, e.g. "11-30-2026 21.31.m4a"
  else if ((x = name.match(/(0?[1-9]|1[0-2])[-_.](0?[1-9]|[12]\d|3[01])[-_.](20\d\d)[ _T-]*([01]?\d|2[0-3])[-_.:h]([0-5]\d)(?:[-_.:]([0-5]\d))?/)))
    t = new Date(+x[3], +x[1] - 1, +x[2], +x[4], +x[5], +(x[6] || 0));
  return t && !isNaN(t) ? t : null;
}

/* ---------- memo list ---------- */
function addMemo(mm) {
  if (memos.some(o => o.key === mm.key)) return;
  const cached = store.get('tx.' + mm.key, null);
  if (cached) { mm.transcript = cached; mm.state = 'done'; }
  mm.checked = true;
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
    const when = mm.time ? `${fmtDay(mm.time)} ${hm(mm.time)}` : 'time unknown';
    const st = { done: ['st-done', 'transcribed'], work: ['st-work', mm.progress || 'working…'], err: ['st-err', mm.error || 'failed'] }[mm.state];
    li.innerHTML = `<input type="checkbox" ${mm.checked ? 'checked' : ''} aria-label="include">
      <div class="memo-main"><div class="memo-name">${esc(mm.name)}</div>
      <div class="memo-sub">${when}${mm.size ? ' · ' + fmtSize(mm.size) : ''}</div>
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

function memoBlob(mm) { return Promise.resolve(mm.file); }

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
/* ---------- long recordings: cut with ffmpeg in the browser ----------
   ffmpeg (WebAssembly, served from this site) reads the file in place, a piece at a time, so a
   recording of several hours never has to fit in the phone's memory. AAC/MP3/Opus audio is cut
   without re-encoding, which is fast; anything else is converted to small mono MP3 pieces. */
const SEGMENT_SECONDS = 600;
let ffPromise = null;
function getFF() {
  if (!ffPromise) ffPromise = (async () => {
    const { FFmpeg } = await import('./ffmpeg/index.js');
    const ff = new FFmpeg();
    const base = new URL('ffmpeg/core/', location.href).href;
    await ff.load({ coreURL: base + 'ffmpeg-core.js', wasmURL: base + 'ffmpeg-core.wasm' });
    return ff;
  })().catch(e => { ffPromise = null; throw e; });
  return ffPromise;
}
async function* ffSegments(file, isDone) {
  const ff = await getFF();
  const dir = '/in' + Date.now();
  let log = '';
  const onLog = ({ message }) => { log += message + '\n'; };
  ff.on('log', onLog);
  await ff.createDir(dir);
  await ff.mount('WORKERFS', { files: [file] }, dir);
  const src = `${dir}/${file.name}`;
  try {
    await ff.exec(['-hide_banner', '-i', src]);
    const d = log.match(/Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)/);
    if (!d) throw new Error('Could not read the length of this audio file.');
    const dur = +d[1] * 3600 + +d[2] * 60 + +d[3];
    const codec = ((log.match(/Audio:\s*(\w+)/) || [])[1] || '').toLowerCase();
    const how = {
      aac: ['m4a', 'audio/mp4', ['-c:a', 'copy', '-f', 'mp4']],
      mp3: ['mp3', 'audio/mpeg', ['-c:a', 'copy', '-f', 'mp3']],
      opus: ['ogg', 'audio/ogg', ['-c:a', 'copy', '-f', 'ogg']],
    }[codec] || ['mp3', 'audio/mpeg', ['-ac', '1', '-ar', '16000', '-c:a', 'libmp3lame', '-b:a', '48k', '-f', 'mp3']];
    const total = Math.max(1, Math.ceil(dur / SEGMENT_SECONDS));
    for (let i = 0; i < total; i++) {
      if (isDone(i)) { yield { cached: true, index: i, total }; continue; }
      const out = `seg${i}.${how[0]}`;
      log = '';
      const rc = await ff.exec(['-hide_banner', '-ss', String(i * SEGMENT_SECONDS), '-t', String(SEGMENT_SECONDS), '-i', src, '-vn', ...how[2], '-y', out]);
      if (rc !== 0) throw new Error('Could not cut the audio: ' + log.trim().split('\n').slice(-2).join(' '));
      const data = await ff.readFile(out);
      await ff.deleteFile(out).catch(() => {});
      yield { blob: new Blob([data], { type: how[1] }), format: how[0], index: i, total };
    }
  } finally {
    ff.off('log', onLog);
    try { await ff.unmount(dir); await ff.deleteDir(dir); } catch {}
  }
}
async function transcribeLong(mm, blob) {
  const pk = i => `txp.${mm.key}.${i}`;
  const texts = [];
  if (!ffPromise) { mm.progress = 'loading audio tools (first time only, about 30 MB)…'; renderMemos(); }
  for await (const seg of ffSegments(blob, i => store.get(pk(i), null) !== null)) {
    if (seg.cached) { texts[seg.index] = store.get(pk(seg.index), ''); continue; }
    mm.progress = `transcribing part ${seg.index + 1} of ${seg.total} (10 min each)…`; renderMemos();
    let t;
    for (let attempt = 1; ; attempt++) {
      try { t = await transcribePiece(seg, seg.index, seg.total); break; }
      catch (e) {
        if (attempt >= 3 || [400, 401, 402, 413].includes(e.status)) throw e;
        mm.progress = `part ${seg.index + 1}: OpenRouter hiccup, retrying…`; renderMemos();
        await new Promise(r => setTimeout(r, 4000 * attempt));
      }
    }
    texts[seg.index] = t;
    store.set(pk(seg.index), t); // a failure later resumes from here
  }
  for (let i = 0; i < texts.length; i++) store.del(pk(i));
  return texts;
}

async function transcribe(mm) {
  mm.state = 'work'; mm.progress = 'reading…'; renderMemos();
  const blob = await memoBlob(mm);
  if (blob.size > STT_DIRECT_MAX) {
    let texts = null;
    try { texts = await transcribeLong(mm, blob); }
    catch (e) {
      // ffmpeg could not run on this phone: fall back to the in-memory converter, for files it can handle.
      if (e.status || blob.size > 60 * 1024 * 1024) throw e;
    }
    if (texts) {
      mm.transcript = texts.join('\n\n'); mm.state = 'done';
      store.set('tx.' + mm.key, mm.transcript); renderMemos();
      return;
    }
  }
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
/* ---------- Markdown files ---------- */
function baseName(name) { return name.replace(/\.[^.]+$/, '').replace(/[\\/:*?"<>|]+/g, '-').trim() || 'memo'; }
function transcriptMd(mm) {
  return `# ${baseName(mm.name)}\n\n` +
    `- Recorded: ${mm.time ? fmtDay(mm.time) + ' ' + hm(mm.time) + (mm.timeSource === 'file time' ? ' (file time)' : '') : 'unknown'}\n` +
    `- Audio file: ${mm.name}\n- Transcribed with: ${sttModel()}\n\n## Transcript\n\n${mm.transcript}\n`;
}
function transcriptFiles(list) {
  const used = {};
  return list.map(mm => {
    let n = `${baseName(mm.name)} - transcript.md`;
    if (used[n]) n = n.replace(/\.md$/, ` (${++used[n]}).md`); else used[n] = 1;
    return { name: n, text: transcriptMd(mm) };
  });
}
async function streamSummary(files, onText) {
  const sys = `You read a person's voice memo transcripts (Markdown files) and write a summary they can rely on instead of re-listening. Losing context is the worst mistake: keep every point, with its reasons and details, only in fewer words.\n\n${settings.instructions}`;
  const user = `${files.length} voice memo transcript${files.length > 1 ? 's' : ''}, in recording order:\n\n` +
    files.map(f => `<file name="${f.name}">\n${f.text}\n</file>`).join('\n\n');
  const res = await fetch(OR_BASE + '/chat/completions', {
    method: 'POST', headers: orHeaders(),
    body: JSON.stringify({ model: reportModel(), stream: true, max_tokens: 32000,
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
  const btn = $('btn-run'); btn.disabled = true;
  let lock = null;
  try { lock = navigator.wakeLock && await navigator.wakeLock.request('screen'); } catch {}
  const status = $('run-status');
  try {
    let failed = 0;
    for (const [i, mm] of list.entries()) {
      if (mm.state === 'done' && mm.transcript) continue;
      status.textContent = `Step 1 of 2: transcribing memo ${i + 1} of ${list.length}… keep this screen open.`;
      try { await transcribe(mm); }
      catch (e) { failed++; mm.state = 'err'; mm.error = e.message; renderMemos(); }
    }
    const ok = list.filter(m => m.state === 'done' && m.transcript);
    if (!ok.length) { status.textContent = 'No memo could be transcribed. See the errors above.'; return; }
    const files = transcriptFiles(ok);
    const created = new Date();
    current = { id: created.getTime(), created: created.toISOString(), files, summary: '' };
    showResult(current, true);
    status.textContent = `Step 2 of 2: summarizing ${files.length} transcript${files.length > 1 ? 's' : ''}${failed ? ` (${failed} memo${failed > 1 ? 's' : ''} failed and ${failed > 1 ? 'are' : 'is'} left out)` : ''}…`;
    const el = $('report'); el.classList.add('streaming'); el.innerHTML = '';
    el.scrollIntoView({ behavior: 'smooth', block: 'start' });
    const md = await streamSummary(files, t => { el.innerHTML = renderMd(t); });
    el.classList.remove('streaming');
    current.summary = `# Voice memo summary, ${fmtDay(created)} ${hm(created)}\n\n` +
      `From ${files.length} memo${files.length > 1 ? 's' : ''}: ${ok.map(m => m.name).join(', ')}\n\n${md.trim()}\n`;
    saveHistory(current); showResult(current);
    status.textContent = failed ? `Done, but ${failed} memo${failed > 1 ? 's' : ''} failed. Tap the button again to retry them.` : 'Done. Tap “Save to Google Drive”.';
  } catch (e) {
    $('report').classList.remove('streaming');
    status.textContent = 'Error: ' + e.message;
  } finally {
    btn.disabled = false;
    if (lock) lock.release().catch(() => {});
  }
}

/* ---------- results, saving, history ---------- */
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
function summaryName(r) { return `Voice memo summary ${stamp(new Date(r.created))}.md`; }
function allFiles(r) { return (r.summary ? [{ name: summaryName(r), text: r.summary }] : []).concat(r.files); }
function showResult(r, pending) {
  current = r;
  $('report-card').hidden = false;
  if (!pending) $('report').innerHTML = renderMd(r.summary);
  $('report-meta').textContent = new Date(r.created).toLocaleString([], { dateStyle: 'short', timeStyle: 'short' });
  const ul = $('md-files'); ul.innerHTML = '';
  allFiles(r).forEach(f => {
    const li = document.createElement('li');
    li.innerHTML = `<span class="memo-name">${esc(f.name)}</span>`;
    const b = document.createElement('button'); b.className = 'link'; b.textContent = 'View';
    b.onclick = () => { const p = $('md-view'); p.textContent = f.text; p.hidden = false; p.scrollIntoView({ behavior: 'smooth', block: 'nearest' }); };
    li.appendChild(b); ul.appendChild(li);
  });
  $('md-view').hidden = true;
  $('btn-save-drive').disabled = !!pending; $('btn-download').disabled = !!pending; $('btn-copy').disabled = !!pending;
}
function mdFile(f, type) { return new File([f.text], f.name, { type }); }
// Android/iPhone Share menu -> Google Drive. Not every phone accepts .md for sharing, so try the
// Markdown type, then plain text with the same .md name; downloads are the last resort.
async function saveToDrive() {
  if (!current || !current.summary) return;
  const files = allFiles(current);
  if (navigator.share && navigator.canShare) {
    for (const type of ['text/markdown', 'text/plain']) {
      const shared = files.map(f => mdFile(f, type));
      if (!navigator.canShare({ files: shared })) continue;
      try {
        await navigator.share({ files: shared, title: summaryName(current) });
        toast('In the Share menu, choose Drive, pick a folder, then Save.');
        return;
      } catch (e) {
        if (e.name === 'AbortError') return;
      }
    }
  }
  toast('This browser can\'t share files to Drive. Downloading the .md files instead; upload them in the Drive app.', 6000);
  download();
}
function download() {
  if (!current) return;
  allFiles(current).forEach((f, i) => setTimeout(() => {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(mdFile(f, 'text/markdown'));
    a.download = f.name; document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
  }, i * 400));
}
async function copySummary() {
  if (!current || !current.summary) return;
  try { await navigator.clipboard.writeText(current.summary); toast('Summary copied.'); }
  catch { toast('Copy failed. Long-press the summary to select it.'); }
}
function saveHistory(r) {
  let h = store.get('history', []).filter(x => x.files); h.unshift(r); h = h.slice(0, 20);
  while (h.length && !store.set('history', h)) h.pop(); // phone storage full: drop the oldest
  renderHistory();
}
function renderHistory() {
  const h = store.get('history', []).filter(x => x.files);
  $('history-card').hidden = !h.length;
  const ul = $('history'); ul.innerHTML = '';
  h.forEach(r => {
    const li = document.createElement('li');
    li.innerHTML = `<span>${esc(new Date(r.created).toLocaleString([], { dateStyle: 'medium', timeStyle: 'short' }))}<br><span class="muted small">${r.files.length} memo${r.files.length > 1 ? 's' : ''}</span></span>`;
    const b = document.createElement('button'); b.className = 'link'; b.textContent = 'Open';
    b.onclick = () => { showResult(r); $('report-card').scrollIntoView({ behavior: 'smooth' }); };
    li.appendChild(b); ul.appendChild(li);
  });
}

/* ---------- settings ---------- */
function openSettings() {
  $('s-key').value = settings.key; fillSttSelect(); $('s-report-model').value = reportModel();
  $('s-instructions').value = settings.instructions;
  $('view-settings').hidden = false;
  loadModels().then(checkModels);
}
function closeSettings() { $('view-settings').hidden = true; }
function saveSettings() {
  settings = {
    v: 4, key: $('s-key').value.trim(), sttModel: $('s-stt-model').value, reportModel: $('s-report-model').value.trim(),
    instructions: $('s-instructions').value.trim() || DEFAULT_INSTRUCTIONS,
  };
  store.set('settings', settings);
  refreshHints(); closeSettings(); toast('Saved.');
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
  el.textContent = probs.length ? '⚠︎ ' + probs.join(' ') + ' Pick another model from the list.' : '✓ Both models found on OpenRouter.';
}
function refreshHints() { $('setup-hint').hidden = !!settings.key; }

/* ---------- wire up ---------- */
function init() {
  $('btn-settings').onclick = openSettings;
  $('btn-open-settings').onclick = openSettings;
  $('btn-close-settings').onclick = closeSettings;
  $('btn-save-settings').onclick = saveSettings;
  $('btn-reset-instructions').onclick = () => { $('s-instructions').value = DEFAULT_INSTRUCTIONS; };
  $('s-stt-model').addEventListener('change', checkModels);
  $('s-report-model').addEventListener('change', checkModels);
  $('btn-forget').onclick = () => {
    if (!confirm('Remove the API key, settings, saved transcripts and past summaries from this phone?')) return;
    Object.keys(localStorage).filter(k => k.startsWith('nm.')).forEach(k => localStorage.removeItem(k));
    location.reload();
  };
  $('file-input').addEventListener('change', e => { onFiles(e.target.files); e.target.value = ''; });
  $('btn-clear').onclick = () => { memos = []; renderMemos(); };
  $('btn-run').onclick = run;
  $('btn-save-drive').onclick = saveToDrive;
  $('btn-download').onclick = download;
  $('btn-copy').onclick = copySummary;
  refreshHints(); renderHistory(); loadModels();
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
}
init();
