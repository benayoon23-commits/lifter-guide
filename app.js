const byId = id => document.getElementById(id);
const address = /^[A-Z]+\d+(?:\.[A-Z0-9]+)*$/i;
const samples = [
  ['B0000', 'X1.00', '운전준비'], ['B0001', 'X1.01', '자동START'],
  ['A0040', 'A40', 'Overflow'], ['T0021', '', '1층LH재석1'],
];
const storageKey = 'east-lifter-addresses-v1';
let saved = { revision: 0, rows: samples };
try {
  const stored = JSON.parse(localStorage.getItem(storageKey));
  if (stored?.rows && Number.isInteger(stored.revision)) saved = stored;
} catch { /* The starter address table also works without storage. */ }
let rules = new Map(saved.rows.map(row => [row[0], row]));
let pending;
let result;
let imageUrl;
const clean = value => String(value ?? '').trim();
const key = value => clean(value).toUpperCase();

function showCounts() {
  const mapped = [...rules.values()].filter(row => row[1]).length;
  byId('counts').textContent = `전체 ${rules.size}건 · 매핑 ${mapped}건 · ${saved.revision ? `규칙 v${saved.revision}` : '이전 채팅에서 확인한 4행'}`;
}

function table(target, headers, rows) {
  const wrapper = document.createElement('div');
  wrapper.className = 'table-wrap';
  const grid = wrapper.appendChild(document.createElement('table'));
  const head = grid.createTHead().insertRow();
  for (const title of headers) head.appendChild(document.createElement('th')).textContent = title;
  const body = grid.createTBody();
  for (const row of rows) {
    const tr = body.insertRow();
    for (const value of row) tr.insertCell().textContent = value;
  }
  byId(target).replaceChildren(wrapper);
}

function parseDelimited(text) {
  const first = text.replace(/^\uFEFF/, '').split(/\r?\n/).find(line => line.trim()) ?? '';
  const delimiter = first.includes('\t') ? '\t' : first.includes(',') ? ',' : null;
  if (!delimiter) return text.split(/\r?\n/).map(line => {
    const match = line.trim().match(/^(\S+?)\s*(?:->|→|=|\s+)\s*(\S+)(?:\s+(.*))?$/);
    return match ? match.slice(1) : [line];
  });
  const rows = [];
  let row = [];
  let cell = '';
  let quoted = false;
  const source = text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n');
  for (let i = 0; i < source.length; i++) {
    const char = source[i];
    if (char === '"' && quoted && source[i + 1] === '"') { cell += '"'; i++; }
    else if (char === '"' && (quoted || cell === '')) quoted = !quoted;
    else if (!quoted && (char === delimiter || char === '\n')) {
      row.push(cell);
      cell = '';
      if (char === '\n') { rows.push(row); row = []; }
    } else cell += char;
  }
  if (quoted) throw new Error('닫히지 않은 따옴표가 있습니다.');
  rows.push([...row, cell]);
  return rows;
}

function loadScript(url) {
  return new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = url;
    script.onload = resolve;
    script.onerror = () => { script.remove(); reject(new Error('라이브러리를 불러오지 못했습니다. 인터넷 연결을 확인하세요.')); };
    document.head.append(script);
  });
}

async function fileRows(file) {
  if (!file) return [];
  if (!/\.xlsx$/i.test(file.name)) return parseDelimited(await file.text());
  if (!window.XLSX) await loadScript('https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js');
  const workbook = XLSX.read(await file.arrayBuffer());
  return workbook.SheetNames.flatMap(name => XLSX.utils.sheet_to_json(workbook.Sheets[name], { header: 1, raw: false, defval: '' }));
}

function clearPending() {
  pending = undefined;
  byId('apply').disabled = true;
  byId('rulePreview').replaceChildren();
  byId('ruleStatus').textContent = '';
}

byId('ruleFile').onchange = clearPending;
byId('ruleText').oninput = clearPending;
byId('preview').onclick = async () => {
  clearPending();
  const file = byId('ruleFile').files[0];
  const input = byId('ruleText').value;
  byId('preview').disabled = true;
  byId('ruleFile').disabled = true;
  byId('ruleText').disabled = true;
  try {
    const rows = [...await fileRows(file), ...parseDelimited(input)];
    const incoming = new Map();
    const changes = [];
    let errors = 0;
    for (const row of rows) {
      const first = key(row[0]);
      const second = key(row[1]);
      if (!row.some(value => clean(value)) || /^(?:MF(?:\s*(?:주소|ADDRESS))?|기존\s*주소)$/.test(first) || /^(?:MF(?:\s*(?:주소|ADDRESS))?|기존\s*주소)$/.test(second)) continue;
      const offset = !address.test(first) && address.test(second) ? 1 : 0;
      const mf = key(row[offset]);
      const sx = key(row[offset + 1]);
      const description = clean(row[offset + 2]);
      if (!address.test(mf) || (sx && !address.test(sx))) {
        changes.push([mf, sx, description, '주소 형식 확인']); errors++; continue;
      }
      if (incoming.has(mf) && incoming.get(mf)[1] !== sx) {
        changes.push([mf, sx, description, '파일 내 MF 주소 충돌']); errors++; continue;
      }
      incoming.set(mf, [mf, sx, description]);
    }
    const candidate = new Map([...rules, ...incoming]);
    const sxOwners = new Map();
    for (const [mf, sx] of candidate.values()) {
      if (!sx) continue;
      const owner = sxOwners.get(sx);
      if (owner) { changes.push([mf, sx, '', `${owner}와 SX 주소 중복`]); errors++; }
      else sxOwners.set(sx, mf);
    }
    for (const row of incoming.values()) {
      const previous = rules.get(row[0]);
      const status = !previous ? '추가' : previous[1] !== row[1] ? `변경 (기존 ${previous[1] || '미등록'})` : previous[2] !== row[2] ? '설명 변경' : '동일';
      changes.push([...row, status]);
    }
    if (changes.length) table('rulePreview', ['MF', 'SX', '설명', '검토'], changes);
    byId('ruleStatus').textContent = errors ? `확인할 항목 ${errors}건 · 원본 규칙을 수정한 뒤 다시 확인하세요.` : `등록 대상 ${incoming.size}건`;
    if (incoming.size && !errors) { pending = candidate; byId('apply').disabled = false; }
  } catch (error) { byId('ruleStatus').textContent = error.message; }
  finally {
    byId('preview').disabled = false;
    byId('ruleFile').disabled = false;
    byId('ruleText').disabled = false;
  }
};

byId('apply').onclick = () => {
  if (!pending) return;
  const next = { revision: saved.revision + 1, rows: [...pending.values()] };
  try { localStorage.setItem(storageKey, JSON.stringify(next)); }
  catch { byId('ruleStatus').textContent = '브라우저에 규칙을 저장할 수 없습니다.'; return; }
  saved = next;
  rules = pending;
  clearPending();
  showCounts();
  byId('ruleStatus').textContent = `규칙 v${saved.revision} 적용 완료`;
  if (result) showResult(null, '주소표가 바뀌었습니다. 최신 규칙으로 다시 변환하세요.');
};

function exportCsv(name, headers, rows) {
  const quote = value => {
    const text = String(value ?? '');
    const safe = /^[\s]*[=+\-@]/.test(text) || /^[\t\r\n]/.test(text) ? `'${text}` : text;
    return `"${safe.replaceAll('"', '""')}"`;
  };
  const csv = [headers, ...rows].map(row => row.map(quote).join(',')).join('\r\n');
  const url = URL.createObjectURL(new Blob(['\uFEFF', csv], { type: 'text/csv;charset=utf-8' }));
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

byId('exportRules').onclick = () => exportCsv('MF-SX-주소표.csv', ['MF', 'SX', '설명'], [...rules.values()]);

function lookup(value) {
  const mf = key(value);
  const row = rules.get(mf) ?? [mf, '', ''];
  return [...row, !address.test(mf) ? '주소 형식 확인' : row[1] ? '매핑됨' : 'SX 주소 미등록'];
}

function showResult(next, message) {
  result = next;
  byId('resultStatus').textContent = message;
  byId('saveStatus').textContent = '';
  byId('draft').hidden = !next?.draft;
  byId('draft').textContent = next?.draft ?? '';
  byId('copy').disabled = byId('export').disabled = !next;
  if (next) table('resultTable', next.headers, next.rows);
  else byId('resultTable').replaceChildren();
}

function finish(headers, rows, draft, checks) {
  const revision = `규칙 v${saved.revision}`;
  showResult({ headers, rows, draft, revision }, `${revision} · ${rows.length}행 · 확인 ${checks}건`);
  location.hash = 'review';
}

byId('convertButton').onclick = () => {
  const values = byId('addresses').value.split(/[\s,;]+/).filter(Boolean);
  if (!values.length) { byId('addresses').focus(); return; }
  const rows = [...new Set(values.map(key))].map(lookup);
  finish(['MF', 'SX', '설명', '검토'], rows, '', rows.filter(row => row[3] !== '매핑됨').length);
};

byId('ladderButton').onclick = () => {
  const lines = byId('ladderText').value.split(/\r?\n/);
  const notes = clean(byId('ladderNotes').value);
  if (!lines.some(line => line.trim())) { byId('ladderText').focus(); return; }
  let checks = 0;
  const rows = [];
  const draft = [];
  lines.forEach((line, index) => {
    if (!line.trim()) return;
    const flags = new Set();
    const translated = line.replace(/\b(NO|NC|COIL)\s*\[([^\]]+)\]/gi, (token, instruction, value) => {
      const [mf, sx, , status] = lookup(value);
      if (!sx) flags.add(`${mf} · ${status}`);
      return sx ? `${instruction.toUpperCase()}[${sx}]` : token;
    });
    // Parse a contact expression and one coil, preserving the original grouping.
    const pattern = /\s*(NO\s*\[[^\]]+\]|NC\s*\[[^\]]+\]|COIL\s*\[[^\]]+\]|AND\b|OR\b|->|\(|\))/iy;
    let position = 0;
    const tokens = [];
    while (position < line.trimEnd().length) {
      pattern.lastIndex = position;
      const match = pattern.exec(line);
      if (!match) break;
      position = pattern.lastIndex;
      tokens.push(match[1].toUpperCase());
    }
    let depth = 0;
    let needsContact = true;
    let valid = position === line.trimEnd().length;
    for (const token of tokens.slice(0, -2)) {
      if (needsContact && token === '(') depth++;
      else if (needsContact && /^(NO|NC)\s*\[/.test(token)) needsContact = false;
      else if (!needsContact && token === ')' && depth > 0) depth--;
      else if (!needsContact && (token === 'AND' || token === 'OR')) needsContact = true;
      else valid = false;
    }
    if (!valid || depth || needsContact || tokens.at(-2) !== '->' || !/^COIL\s*\[/.test(tokens.at(-1) ?? '')) flags.add('회로 구문 또는 특수 명령 확인');
    const status = [...flags].join(' / ') || '원본과 동작 대조';
    checks += flags.size;
    rows.push([index + 1, line, translated, status]);
    draft.push(`${index + 1}. ${translated}${flags.size ? `  // ${status}` : ''}`);
  });
  if (notes) { rows.push(['메모', '', '', notes]); draft.push(`검토 메모 · ${notes}`); checks++; }
  finish(['회로', 'MF 원문', 'SX 초안', '검토'], rows, draft.join('\n'), checks);
};

byId('copy').onclick = async () => {
  const text = result.draft || [result.headers, ...result.rows].map(row => row.join('\t')).join('\n');
  try { await navigator.clipboard.writeText(`${result.revision}\n${text}`); byId('saveStatus').textContent = '클립보드에 복사했습니다.'; }
  catch { byId('saveStatus').textContent = '클립보드에 접근할 수 없습니다. 결과를 선택해 복사하거나 CSV로 저장하세요.'; }
};
byId('export').onclick = () => exportCsv('MF-SX-변환-검토.csv', ['규칙 버전', ...result.headers], result.rows.map(row => [result.revision, ...row]));

byId('photo').onchange = () => {
  const image = byId('photo').files[0];
  if (imageUrl) URL.revokeObjectURL(imageUrl);
  imageUrl = image ? URL.createObjectURL(image) : '';
  byId('photoPreview').hidden = !image;
  byId('photoPreview').src = imageUrl;
  byId('ocr').disabled = !image;
  byId('ocrText').hidden = true;
  byId('ocrText').textContent = '';
  byId('photoStatus').textContent = '';
};

byId('ocr').onclick = async () => {
  const image = byId('photo').files[0];
  if (!image) return;
  byId('ocr').disabled = byId('photo').disabled = true;
  byId('photoStatus').textContent = '문자 판독 엔진 준비 중…';
  let worker;
  try {
    if (!window.Tesseract) await loadScript('https://cdn.jsdelivr.net/npm/tesseract.js@6.0.1/dist/tesseract.min.js');
    worker = await Tesseract.createWorker('eng', 1, {
      logger: data => {
        if (data.status === 'recognizing text') byId('photoStatus').textContent = `문자 판독 중 ${Math.round(data.progress * 100)}%`;
      },
    });
    const { data } = await worker.recognize(image);
    byId('ocrText').hidden = false;
    byId('ocrText').textContent = data.text.trim() || '판독된 문자가 없습니다.';
    byId('photoStatus').textContent = '판독 결과를 원본과 대조하고 오른쪽에 회로를 입력하세요.';
  } catch (error) { byId('photoStatus').textContent = `문자 판독 실패 · ${error.message}`; }
  finally {
    try { await worker?.terminate(); }
    finally { byId('ocr').disabled = byId('photo').disabled = false; }
  }
};

const pixel = byId('lifter').getContext('2d');
function rect(color, x, y, width, height) {
  pixel.fillStyle = color;
  pixel.fillRect(x, y, width, height);
}
rect('#171b33', 0, 0, 104, 70);
for (const [x, y] of [[8,10],[20,20],[30,8],[44,15],[58,6],[76,10],[92,18],[96,30],[10,35],[81,25]]) rect('#d9c5ff', x, y, 2, 2);
rect('#292f4b', 0, 56, 104, 14);
rect('#414666', 0, 56, 104, 2);
rect('#221d36', 18, 61, 74, 4);
rect('#397b75', 24, 41, 38, 15);
rect('#79f1bd', 25, 39, 36, 12);
rect('#79f1bd', 34, 24, 20, 16);
rect('#547f95', 38, 27, 12, 12);
rect('#b0eaf2', 39, 27, 7, 4);
rect('#2b4e58', 58, 19, 5, 37);
rect('#99dcca', 62, 19, 3, 35);
rect('#397b75', 65, 43, 24, 4);
rect('#aa614a', 69, 27, 18, 16);
rect('#f7b765', 69, 26, 16, 14);
rect('#ffe19c', 76, 26, 4, 8);
rect('#f9dfa5', 24, 41, 4, 4);
for (const x of [28, 49]) { rect('#171b33', x, 51, 10, 10); rect('#717e9e', x+3, 54, 4, 4); }
showCounts();
