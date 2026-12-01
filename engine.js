/* 報價單自動填入引擎 — 瀏覽器與 Node 共用
 * 依賴：XLSX (SheetJS) 讀檔、JSZip 改寫 xlsx（保留原檔所有格式、外部連結、公式）
 */
(function (root) {
  'use strict';

  const DEFAULTS = { rate: 5, ship: 1.25, mult: 1.4, support: 80000, design: 196000 };
  const CALC_SHEET = '計算表';
  const FIRST_ROW = 18;

  // ---------- 尺寸處理 ----------
  const INCH_TO_A = {
    '1/8': 6, '1/4': 8, '3/8': 10, '1/2': 15, '5/8': 15, '3/4': 20, '1': 25,
    '1-1/4': 32, '1-1/2': 40, '2': 50, '2-1/2': 65, '3': 80, '4': 100, '5': 125, '6': 150, '8': 200
  };
  function normSize(s) {
    if (s == null) return '';
    s = String(s).replace(/[”″]/g, '"').replace(/\s+/g, ' ').trim();
    s = s.replace(/^(\d+) (\d+\/\d+)"/, '$1-$2"');           // 1 1/2" → 1-1/2"
    const m = s.match(/^(\d+(?:-\d+\/\d+)?(?:\/\d+)?)"/);
    if (m) return m[1] + '"';
    const a = s.match(/^(\d+(?:\.\d+)?)A\b/i);
    if (a) return a[1] + 'A';
    const mm = s.match(/^(\d+(?:\.\d+)?)mm\b/i);
    if (mm) return mm[1] + 'mm';
    return '';
  }
  function sizeToA(size) {
    if (!size) return null;
    if (/A$/.test(size)) return parseFloat(size);
    if (/"$/.test(size)) return INCH_TO_A[size.slice(0, -1)] || null;
    if (/mm$/.test(size)) return parseFloat(size);
    return null;
  }
  function inchValue(size) { // 3/4" → 0.75，用來判斷「3/4" 以上」
    if (!/"$/.test(size)) { const a = sizeToA(size); return a == null ? null : a / 25; }
    const t = size.slice(0, -1).split('-');
    let v = 0;
    for (const p of t) { if (p.includes('/')) { const [n, d] = p.split('/'); v += n / d; } else v += +p; }
    return v;
  }

  // ---------- 台灣單價表 ----------
  function parseDate(v) {
    if (v instanceof Date) return v;
    if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000));
    const m = String(v || '').match(/(\d{2,4})\/(\d{1,2})\/(\d{1,2})/);
    if (!m) return null;
    let y = +m[1]; if (y < 100) y += 2000;
    return new Date(y, m[2] - 1, m[3]);
  }
  function fmtDate(d) { return d ? d.getFullYear() + '/' + String(d.getMonth() + 1).padStart(2, '0') + '/' + String(d.getDate()).padStart(2, '0') : ''; }

  function loadPriceTable(XLSX, data) {
    const wb = XLSX.read(data, { type: 'array', cellDates: false });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
    const head = rows[0].map(h => String(h || '').trim());
    const col = name => head.indexOf(name);
    const iCode = col('料件編號'), iName = col('品名規格'), iSpec = col('規格'), iShort = col('簡稱'),
      iPO = col('採購單號'), iDate = col('採購日期'), iCur = col('幣別'), iPrice = head.indexOf('單價'),
      iUnit = col('採購單位');
    if (iName < 0 || iPrice < 0) throw new Error('單價表找不到「品名規格」或「單價」欄，請確認是本社採購單價表');
    const items = [];
    for (let r = 1; r < rows.length; r++) {
      const x = rows[r]; if (!x || !x[iName]) continue;
      const price = +x[iPrice]; if (!isFinite(price) || price <= 0) continue;
      const name = String(x[iName]).replace(/\s+/g, ' ').trim();
      items.push({
        row: r + 1, code: x[iCode], name, spec: x[iSpec] || '', vendor: x[iShort] || '', po: x[iPO] || '',
        date: parseDate(x[iDate]), cur: x[iCur] || 'NTD', price, unit: x[iUnit] || '',
        _n: ' ' + name.toUpperCase() + ' '
      });
    }
    return items;
  }

  // 規則判斷
  function hasSize(it, size) {
    const n = it.name.replace(/[”″]/g, '"');
    const esc = size.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    // 尺寸前後不能接數字或 * ×（避免 1/4" 對到 1-1/4" 或 1/2"*1/4"）
    const re = new RegExp('(^|[^0-9/\\-*×&])' + esc + '(?![0-9*×])', 'i');
    if (!re.test(n)) return false;
    if (/[*×]/.test(n.replace(/\d+mm\b/g, ''))) return false; // 異徑件排除
    return true;
  }
  function matMatch(it, mat) {
    const n = it._n;
    if (mat === 'SUS316L') return / SUS316L? /.test(n);
    if (mat === 'SUS304L') return / SUS304L? /.test(n);
    return n.includes(' ' + mat.toUpperCase());
  }
  function finMatch(it, fin) { return fin ? it._n.includes(' ' + fin + ' ') : true; }
  function pick(cands) {
    cands.sort((a, b) => (b.date || 0) - (a.date || 0) || b.row - a.row);
    return cands;
  }

  function stdThick(size) {
    const iv = inchValue(size);
    if (/"$/.test(size) && iv != null) { if (iv <= 0.5) return '1.0T'; if (iv <= 0.75) return '1.24T'; }
    return '5S';
  }
  // 規則：BA/EP 選無縫 → 標準厚度 → 最新日期（沒有符合的就退回全部候選）
  function findTube(items, sp) {
    let c = findTubeAll(items, sp);
    const all = c.slice(); const notes = [];
    if (/^(BA|EP)$/.test(sp.fin)) { const x = c.filter(it => it.name.includes('無縫')); if (x.length) { c = x; notes.push('無縫'); } }
    // 厚度：選台灣最常買的那一種（採購筆數最多）
    const th = it => (it.name.match(/ (\d+(?:\.\d+)?T|\d+S) /) || [])[1] || '';
    const cnt = {}; for (const it of c) { const k = th(it); if (k) cnt[k] = (cnt[k] || 0) + 1; }
    const best = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0];
    if (best) { c = c.filter(it => th(it) === best); notes.push(best + '（最常買，' + cnt[best] + ' 筆）'); }
    c = pick(c);
    const rest = all.filter(it => !c.includes(it));
    const out = c.concat(pick(rest));
    out.rule = notes.join('、'); out.same = c.length;
    return out;
  }
  function findTubeAll(items, sp) {
    return pick(items.filter(it => /\b(TUBE|PIPE)\b/.test(it._n) && !/VALVE|FLANGE|軟管|CAP|彎|BEND/.test(it._n) &&
      String(it.unit).toUpperCase() === 'M' && matMatch(it, sp.mat) && finMatch(it, sp.fin) && hasSize(it, sp.size)));
  }
  function findPart(items, sp, word, opt) {
    opt = opt || {};
    const w = new RegExp('\\b' + word + '\\b');
    return pick(items.filter(it => w.test(it._n) &&
      !(opt.exclude || /REDUCING|TEE|BULKHEAD|CROSS|PANEL|FILTER/).test(it._n) &&
      (opt.noMat ? / SUS3/.test(it._n) : matMatch(it, sp.mat)) &&
      (opt.anyFin ? true : finMatch(it, sp.fin)) && hasSize(it, sp.size)));
  }

  // ---------- STICK（閥件組）草案：把描述拆成零件，各找一筆加起來 ----------
  // 規則（推測，待 Ethan／Calvin 確認）：/HIGH PURITY → EP＋VCR；其他（/GENERAL、/LNG、/PV…）→ BA＋SWG
  // 每個零件：同品名取採購筆數最多的那種 → 最新日期
  function mostBought(c) {
    if (!c.length) return c;
    const cnt = {}; for (const it of c) cnt[it.name] = (cnt[it.name] || 0) + 1;
    const best = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0];
    const top = pick(c.filter(it => it.name === best)); const rest = pick(c.filter(it => it.name !== best));
    const out = top.concat(rest); out.same = top.length; out.cnt = cnt[best]; return out;
  }
  function stickParts(desc, size) {
    const d = String(desc || '').toUpperCase();
    if (!size || /EVANS|VACUUM|APTECH|PENETRATION|MANIFOLD|FILTER|BLOWGUN|PILOT|HAZARDOUS/.test(d)) return null;
    if (!/^[\d\/\- ]+["”]\s*(BALL VALVE|DIA(PHRAGM)? VALVE)/.test(d)) return null;
    const hp = /HIGH PURITY/.test(d);
    const parts = [];
    const nBall = (d.match(/BALL VALVE/g) || []).length;
    if (nBall) parts.push(['Ball Valve', nBall]);
    if (/DIA(PHRAGM)? VALVE/.test(d)) parts.push(['Diaphragm Valve', 1]);
    if (/\bPRV\b/.test(d)) parts.push(['Regulator (PRV)', 1]);
    if (/\bPI\b/.test(d)) parts.push(['Gauge (PI)', 1]);
    if (/CHECK VALVE/.test(d)) parts.push(['Check Valve', 1]);
    return { hp, fin: hp ? 'EP' : 'BA', conn: hp ? 'VCR' : 'SWG', parts };
  }
  function findStickPart(items, kind, size, st) {
    const n = it => it._n;
    const sized = it => hasSize(it, size);
    const conn = it => n(it).includes(st.conn);
    let c;
    if (kind === 'Ball Valve') c = items.filter(it => /BALL VALVE/.test(n(it)) && / SUS316/.test(n(it)) && sized(it));
    else if (kind === 'Diaphragm Valve') c = items.filter(it => /DIAPHRAGM VALVE/.test(n(it)) && sized(it) && !/閥蓋|BW|2WAY|LOCKING/.test(n(it)));
    else if (kind === 'Regulator (PRV)') c = items.filter(it => /REGULATOR/.test(n(it)) && !/^IA|PRESSURE GAUGE|壓力錶/.test(n(it)) && sized(it));
    else if (kind === 'Gauge (PI)') c = items.filter(it => /\bGAUGE\b/.test(n(it)) && !/DIFFERENTIAL|差壓| IA |調壓閥/.test(n(it)) && hasSize(it, '1/4"'));
    else if (kind === 'Check Valve') c = items.filter(it => /CHECK VALVE/.test(n(it)) && sized(it));
    if (!c || !c.length) return [];
    // 先照表面處理＋接頭縮小，沒有就放寬
    for (const f of [it => finMatch(it, st.fin) && conn(it), it => conn(it), it => finMatch(it, st.fin), () => true]) {
      const x = c.filter(f); if (x.length) { const out = mostBought(x); return out; }
    }
    return [];
  }

  // ---------- 讀計算表 ----------
  function parseSpec(desc, h, i, j) {
    desc = String(desc || '');
    const size = normSize(h) || normSize(desc);
    let mat = String(i || '').toUpperCase();
    if (!mat || mat === '0') { const m = desc.match(/SUS3\d\dL?/i); mat = m ? m[0].toUpperCase() : ''; }
    if (mat === 'SUS316') mat = 'SUS316L';
    let fin = String(j || '').toUpperCase();
    if (!/^(BA|EP|AP)$/.test(fin)) { const m = desc.match(/\b(BA|EP|AP)\b/); fin = m ? m[1] : ''; }
    const reducer = /×|\*/.test(desc.split('-xxx-')[0]);
    return { size, mat, fin, reducer, desc };
  }

  function colLetter(n) { let s = ''; n++; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - 1 - m) / 26 | 0; } return s; }

  function readCalc(XLSX, data) {
    const wb = XLSX.read(data, { type: 'array', cellFormula: true });
    if (!wb.Sheets[CALC_SHEET]) throw new Error('報價單裡找不到「計算表」分頁');
    const ws = wb.Sheets[CALC_SHEET];
    const get = (r, c) => { const row = ws['!data'] ? ws['!data'][r - 1] : null; const cell = row ? row[c] : ws[colLetter(c) + r]; return cell || null; };
    const val = (r, c) => { const x = get(r, c); return x ? (x.v != null ? x.v : null) : null; };
    const filled = (r, c) => { const x = get(r, c); return !!(x && (x.f || (x.v != null && x.v !== ''))); };
    const range = XLSX.utils.decode_range(ws['!ref']);
    const rows = [];
    for (let r = FIRST_ROW; r <= range.e.r + 1; r++) {
      const pou = val(r, 0); if (!pou) continue;
      rows.push({
        r, pou: String(pou), type: String(pou).split(' ')[0], cat: val(r, 2), item: String(val(r, 3) || ''),
        desc: val(r, 4), spec: parseSpec(val(r, 4), val(r, 7), val(r, 8), val(r, 9)), len: val(r, 10), qty: val(r, 11),
        has: { N: filled(r, 13), R: filled(r, 17), X: filled(r, 23), Y: filled(r, 24), Z: filled(r, 25), AA: filled(r, 26) }
      });
    }
    // 參數區空著、或是之前用這個工具寫進去的（可以重跑）
    const settingsFree = /【參數】|【自動填入設定】/.test(String(val(9, 23) || '')) || [9, 10, 11, 12, 13].every(r => !filled(r, 23) && !filled(r, 25));
    let note = 'empty';
    for (let r = 16; r <= 30 && note !== 'other'; r++) for (let c = 28; c <= 31; c++) {
      const v = val(r, c); if (v == null || v === '') continue;
      note = /Fitting|BA AP|^EP$|Union|Gland|Elbow|設計費|25A|50A|100A|Support|【計算規則】|^[①-⑩]|^　　/.test(String(v)) || typeof v === 'number' ? (note === 'empty' ? 'template' : note) : 'other';
      if (note === 'other') break;
    }
    return { rows, aa16: val(16, 26), settingsFree, noteArea: note, system: systemOf(val(5, 7)), sheetNames: wb.SheetNames };
  }

  // ---------- 工程類型（Bulk Gas／Exhaust／Drains…）：下包檔要跟報價單同一種才用 ----------
  const SYSTEMS = [['Bulk Gas', /BULK/], ['Special Gas', /SPECIAL|SPEC[ _-]?GAS/], ['CDA', /\bCDA\b/], ['Exhaust', /EXHAUST/], ['Drains', /DRAIN/],
    ['PV', /\bPV\b|VACUUM/], ['Water', /UPW|\bPCW\b|WATER/], ['Chemical', /CHEM/]];
  function systemOf(...texts) {
    for (const t of texts) { const u = String(t || '').toUpperCase().replace(/[_.]/g, ' '); for (const [k, re] of SYSTEMS) if (re.test(u)) return k; }
    return '';
  }
  function vendorSystem(XLSX, data, fileName) {
    let h5 = '';
    try { const wb = XLSX.read(data, { type: 'array', sheetRows: 6 }); for (const n of wb.SheetNames) { const c = wb.Sheets[n].H5; if (c && c.v) { h5 = c.v; break; } } } catch (e) {}
    return systemOf(fileName, h5);
  }

  // ---------- 下包報價（選填） ----------
  // 下包報價：可以放好幾個檔。同一個「POU＋項目」有好幾家時，填最便宜的，其他列為候選。
  // map 可以傳進來累加：readVendor(XLSX, 檔2, '乙.xlsx', readVendor(XLSX, 檔1, '甲.xlsx'))
  function readVendor(XLSX, data, fileName, map) {
    const wb = XLSX.read(data, { type: 'array' });
    map = map || {};
    const file = fileName ? fileName.replace(/\.xlsx?$/i, '') : '下包';
    for (const name of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null });
      for (let r = 0; r < rows.length; r++) {
        const x = rows[r]; if (!x || !x[0] || !x[3]) continue;
        const price = +x[13]; if (!isFinite(price) || price <= 0) continue;
        const key = String(x[0]).trim() + '|' + String(x[3]).trim();
        const list = map[key] || (map[key] = []);
        if (!list.some(v => v.file === file)) list.push({ price, file, where: file + '／' + name + ' 第' + (r + 1) + '列' });
      }
    }
    return map;
  }

  // ---------- 決定每一格要填什麼 ----------
  const LABOR = /^(Labor for welding|Labor for welding and\/or connecting|Labor for testing|Labor for construction|Management Fee|Travel\/Accommodation)$/;

  function plan(calc, items, vendor) {
    const writes = [];   // {cell, kind:'n'|'f'|'s', v, mark:'red'|'yellow'}
    const log = [];      // 出處
    const C = { filled: 0, multi: 0, notfound: 0, skipped: 0, guess: 0 };
    const RATE = '$Z$10', SHIP = '$Z$11', MULT = '$AA$16', SUP = '$Z$12', DES = '$Z$13';
    const src = (it) => it ? { 料件編號: it.code, 品名規格: it.name, 單價表規格: it.spec, 廠商: it.vendor, 採購單號: it.po, 採購日期: fmtDate(it.date), 幣別: it.cur, 單價: it.price, 單位: it.unit, 單價表列: it.row } : {};
    const others = (c) => c.slice(1, 6).map(it => `${it.price}（${it.vendor} ${fmtDate(it.date)} 第${it.row}列）`).join('；');

    // 範本列：每個項目第一次出現的那一列（通常是 PIPE 1-1 那 8 列），新格子照它的字型和數字格式
    const tpl = {};
    for (const row of calc.rows) if (tpl[row.item] == null) tpl[row.item] = row.r;
    const _push = writes.push.bind(writes);
    let curItem = null;
    writes.push = (...ws) => _push(...ws.map(w => Object.assign({ like: tpl[curItem] }, w)));

    for (const row of calc.rows) {
      curItem = row.item;
      const r = row.r, sp = row.spec, base = { 計算表列: r, POU: row.pou, 項目: row.item, 計算表規格: row.desc };
      const free = k => !row.has[k];
      const skip = (why) => { C.skipped++; log.push(Object.assign({}, base, { 結果: '略過', 說明: why })); };

      if (row.type === 'STICK' && /^SUD/i.test(row.item)) {
        if (row.has.X) { skip('台灣價格欄已有值，未覆蓋'); continue; }
        const st = stickParts(row.desc, sp.size);
        const cmp = `比對計算表 E${r}「${row.desc}」、H${r}「${sp.size || ''}」`;
        if (!st || !st.parts.length) { mark('STICK：這種閥件組單價表沒有對應（EVANS／Aptech／Penetration 等），請人工填', null, cmp); continue; }
        const got = st.parts.map(([k, q]) => [k, findStickPart(items, k, sp.size, st), q]);
        const miss = got.filter(g => !g[1].length).map(g => g[0]);
        if (miss.length) { mark(`STICK：單價表找不到 ${sp.size} ${miss.join('、')}`, got, cmp); continue; }
        writes.push({ cell: 'X' + r, kind: 'f', v: got.map(g => g[2] > 1 ? `${g[1][0].price}*${g[2]}` : `${g[1][0].price}`).join('+'), mark: 'guess' });
        if (free('Y')) writes.push({ cell: 'Y' + r, kind: 'n', v: 1 });
        if (free('Z')) writes.push({ cell: 'Z' + r, kind: 'f', v: `X${r}*Y${r}*${RATE}*${SHIP}` });
        if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
        const detail = got.map(g => `${g[0]}${g[2] > 1 ? '×' + g[2] : ''}＝單價表第${g[1][0].row}列「${g[1][0].name}」${g[1][0].price}（${g[1][0].vendor} ${fmtDate(g[1][0].date)}）`).join('＋');
        if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: `【推測・待確認】${cmp}；${st.hp ? 'HIGH PURITY→EP＋VCR' : '一般→BA＋SWG'}；${detail}` });
        C.filled++; C.guess = (C.guess || 0) + 1;
        for (const g of got) log.push(Object.assign({}, base, { 結果: '推測・待確認', 說明: `STICK ${g[0]} × ${g[2]}（${st.hp ? 'HIGH PURITY→EP＋VCR' : '一般→BA＋SWG'}；同品名取最常買→最新）`, 比對儲存格: `E${r}、H${r}`, 其他候選: others(g[1]) }, src(g[1][0])));
        continue;
      }
      if (row.item === 'Pipe') {
        if (row.has.X) { skip('台灣價格欄已有值，未覆蓋'); continue; }
        if (row.type === 'STICK') { mark('STICK 的 Pipe 規則未定，請人工填'); continue; }
        if (sp.reducer) { mark('雙套管／異徑管，請人工判斷'); continue; }
        if (!sp.size || !sp.mat) { mark(); continue; }
        const c = findTube(items, sp);
        if (!c.length) { mark(); continue; }
        writes.push({ cell: 'X' + r, kind: 'n', v: c[0].price });
        if (free('Z')) writes.push({ cell: 'Z' + r, kind: 'f', v: `X${r}*${RATE}*${SHIP}` });
        if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
        C.filled++; if (c.same > 1) C.multi++;
        log.push(Object.assign({}, base, { 結果: c.same > 1 ? '多筆，已取最新' : '填入', 說明: '每米台灣價' + (c.rule ? '（選 ' + c.rule + '）' : ''), 其他候選: others(c) }, src(c[0])));
      } else if (row.item === 'Fittings') {
        if (row.has.X) { skip('台灣價格欄已有值，未覆蓋'); continue; }
        if (!sp.size || !/^(BA|AP|EP)$/.test(sp.fin) || sp.reducer) { mark(sp.reducer ? '異徑管，請人工判斷' : '非 BA/AP/EP，規則未定'); continue; }
        const parts = [];
        if (sp.fin === 'EP') {
          parts.push(['Gland', findPart(items, sp, 'GLAND(-[SL])?'), 3]);
          parts.push(['Nut', findPart(items, sp, 'NUT', { anyFin: true }), 3]);
          parts.push(['Gasket', findPart(items, sp, 'GASKET', { anyFin: true, noMat: true }), 3]);
        } else {
          parts.push(['Union', findPart(items, sp, 'UNION', { anyFin: true }), 4]);
        }
        const iv = inchValue(sp.size);
        if (iv != null && iv >= 0.75) parts.push(['90° Elbow', findPart(items, sp, 'ELBOW', { exclude: /45度|REDUCING|TEE|SWG|PT/ }), 6]);
        const miss = parts.filter(p => !p[1].length).map(p => p[0]);
        if (miss.length) { mark(`單價表找不到 ${sp.size} ${sp.mat || ''} ${sp.fin} 的 ${miss.join('、')}`, parts); continue; }
        const f = parts.map(p => `${p[1][0].price}*${p[2]}`).join('+');
        writes.push({ cell: 'X' + r, kind: 'f', v: f });
        if (free('Y')) writes.push({ cell: 'Y' + r, kind: 'n', v: 1 });
        if (free('Z')) writes.push({ cell: 'Z' + r, kind: 'f', v: `X${r}*Y${r}*${RATE}*${SHIP}` });
        if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
        C.filled++; if (parts.some(p => p[1].length > 1)) C.multi++;
        for (const p of parts) log.push(Object.assign({}, base, { 結果: p[1].length > 1 ? '多筆，已取最新' : '填入', 說明: `${p[0]} × ${p[2]}`, 其他候選: others(p[1]) }, src(p[1][0])));
      } else if (row.item === 'Support & piping clamp') {
        if (row.has.AA) { skip('報價欄已有值，未覆蓋'); continue; }
        const len = parseFloat(String(row.len || '').replace(/M$/i, ''));
        if (!isFinite(len) || len <= 0) { mark('長度不明，Support 請人工填'); continue; }
        writes.push({ cell: 'AA' + r, kind: 'f', v: len === 24 ? SUP : `ROUND(${SUP}/24*${len},0)` });
        C.filled++; log.push(Object.assign({}, base, { 結果: '填入', 說明: `Support = 24m 點的固定值（Z12）× ${len}/24 m` }));
      } else if (row.item === 'Design/Isometrics') {
        if (row.has.Z) { skip('日本成本欄已有值，未覆蓋'); continue; }
        const a = sizeToA(sp.size) || 25, k = Math.max(1, Math.round(a / 25 * 100) / 100);
        writes.push({ cell: 'Z' + r, kind: 'f', v: k === 1 ? DES : `${DES}*${k}` });
        if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
        C.filled++; log.push(Object.assign({}, base, { 結果: '填入', 說明: `設計成本 = 25A 基準 × ${k}（${sp.size || '尺寸不明，以 25A 計'} ≈ ${a}A）` }));
      } else if (LABOR.test(row.item)) {
        let vs = vendor && vendor[row.pou + '|' + row.item];
        if (!vs) continue; // 沒提供下包報價就空著
        vs = [].concat(vs).slice().sort((a, b) => a.price - b.price);
        const v = vs[0], many = vs.length > 1;
        if (row.has.Z) { skip('日本成本欄已有值，未覆蓋'); continue; }
        writes.push({ cell: 'Z' + r, kind: 'n', v: v.price });
        if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
        C.filled++; if (many) C.multi++;
        log.push(Object.assign({}, base, { 結果: many ? '多家下包，已取最便宜' : '填入', 說明: '下包報價', 廠商: v.file, 單價: v.price, 下包檔位置: v.where,
          其他候選: vs.slice(1).map(o => `${o.price}（${o.where}）`).join('；') }));
      }

      function res(c, what) {
        C.filled++; if (c.length > 1) C.multi++;
        log.push(Object.assign({}, base, { 結果: c.length > 1 ? '多筆，已取最新' : '填入', 說明: what, 其他候選: others(c) }, src(c[0])));
      }
      function mark(why, parts, cmp) {
        C.notfound++;
        writes.push({ cell: 'X' + r, kind: null, mark: 'nf' });
        const hint = parts ? parts.filter(p => p[1].length).map(p => `${p[0]}=${p[1][0].price}`).join('、') : '';
        const reason = why || `單價表找不到 ${sp.size || '?'} ${sp.mat || '?'} ${sp.fin || ''} 的管材`;
        if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: '【待確認】' + reason + (cmp ? '（' + cmp + '）' : '') });
        log.push(Object.assign({}, base, { 結果: '找不到', 說明: reason + (hint ? '（已找到：' + hint + '）' : '') }));
      }
    }
    // N（単価）：空白的接到報價欄 AA，跟範本列一樣（=AA列）。已經有東西的不動。
    for (const row of calc.rows) {
      if (row.has.N) continue;
      curItem = row.item; writes.push({ cell: 'N' + row.r, kind: 'f', v: 'AA' + row.r });
    }
    writes.push = _push;
    return { writes, log, count: C };
  }

  // ---------- 寫回 xlsx（只改計算表的格子，其他全部原樣保留） ----------
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function colNum(L) { let n = 0; for (const ch of L) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
  function splitRef(ref) { const m = ref.match(/^([A-Z]+)(\d+)$/); return [m[1], +m[2]]; }

  async function writeBack(JSZip, data, writes, settings, opts) {
    const zip = await JSZip.loadAsync(data);
    const wbXml = await zip.file('xl/workbook.xml').async('string');
    const relXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    const sm = wbXml.match(new RegExp('<sheet [^>]*name="' + CALC_SHEET + '"[^>]*/>'));
    const rid = sm[0].match(/r:id="([^"]+)"/)[1];
    const target = relXml.match(new RegExp('<Relationship [^>]*Id="' + rid + '"[^>]*/>'))[0].match(/Target="([^"]+)"/)[1];
    const sheetPath = 'xl/' + target.replace(/^\/?xl\//, '').replace(/^\//, '');
    let xml = await zip.file(sheetPath).async('string');

    // 新格子的樣式：先照範本列同一欄，再照這一列的列樣式（避免變成預設字型）
    const _cs = {};
    const cellStyle = (ref) => { if (ref in _cs) return _cs[ref]; const m = xml.match(new RegExp('<c r="' + ref + '" s="(\\d+)"')); return (_cs[ref] = m ? +m[1] : null); };
    const rowStyle = (r) => { const m = xml.match(new RegExp('<row [^>]*?r="' + r + '"[^>]*?>')); const s = m && m[0].match(/ s="(\\d+)"/); return s ? +s[1] : null; };

    // 樣式：X〜AA 的數字一律「同字型、#,##0、不上色、不加框」；找不到的才黃底
    let sty = await zip.file('xl/styles.xml').async('string');
    const fillsM = sty.match(/<fills count="(\d+)">([\s\S]*?)<\/fills>/);
    const nFill = +fillsM[1];
    sty = sty.replace(fillsM[0], `<fills count="${nFill + 1}">${fillsM[2]}<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill></fills>`);
    const xfsM = sty.match(/<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/);
    const xfList = xfsM[2].match(/<xf [^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g);
    const baseXf = xfList[cellStyle('X' + FIRST_ROW) ?? rowStyle(FIRST_ROW) ?? 0] || xfList[0];
    const fontId = (baseXf.match(/fontId="(\d+)"/) || [])[1] || '0';
    // 粗體：找同字型名稱、有 <b/> 的 font；沒有就用一般
    const fonts = (sty.match(/<fonts[^>]*>([\s\S]*?)<\/fonts>/)[1].match(/<font>[\s\S]*?<\/font>|<font\/>/g)) || [];
    const fname = ((fonts[+fontId] || '').match(/<name val="([^"]+)"/) || [])[1];
    let boldId = fonts.findIndex(f => /<b\/>/.test(f) && fname && f.includes(`val="${fname}"`) && !/<i\/>|<u/.test(f) && /theme="1"|rgb="FF000000"/.test(f));
    if (boldId < 0) boldId = fontId;
    let nXf = +xfsM[1]; const extraXf = [];
    const mk = (fmt, font, fill, halign) => { extraXf.push(`<xf numFmtId="${fmt}" fontId="${font}" fillId="${fill}" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment ${halign ? 'horizontal="' + halign + '" ' : ''}vertical="center"/></xf>`); return nXf++; };
    const ST = { num: mk(3, fontId, 0), numY: mk(3, fontId, nFill), dec: mk(4, fontId, 0), text: mk(0, fontId, 0), title: mk(0, boldId, 0) };
    const NUMCOLS = new Set(['X', 'Y', 'Z', 'AA']);
    const dataRows = new Set((opts && opts.dataRows) || []);

    const byRow = {};
    const all = writes.slice();
    if (settings) for (const w of settings) all.push(w);
    for (const w of all) { const [c, r] = splitRef(w.cell); (byRow[r] = byRow[r] || []).push(Object.assign({ col: c }, w)); }

    const sd0 = xml.indexOf('<sheetData'), sd1 = xml.indexOf('</sheetData>');
    let head = xml.slice(0, sd0), body = xml.slice(sd0, sd1), tail = xml.slice(sd1);
    if (/<sheetData\/>/.test(body)) { body = '<sheetData>'; tail = '</sheetData>' + tail.replace('</sheetData>', ''); }
    const rowRe = /<row [^>]*?r="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g;
    const rowsOut = []; let m; const seen = new Set(); let last = 0;
    const open = body.match(/^<sheetData[^>]*>/)[0];
    while ((m = rowRe.exec(body))) {
      const r = +m[1]; seen.add(r);
      rowsOut.push([r, byRow[r] ? patchRow(m[0], r, byRow[r]) : m[0]]);
    }
    for (const r of Object.keys(byRow).map(Number)) if (!seen.has(r)) rowsOut.push([r, patchRow(`<row r="${r}"></row>`, r, byRow[r])]);
    rowsOut.sort((a, b) => a[0] - b[0]);
    xml = head + open + rowsOut.map(x => x[1]).join('') + tail;

    function patchRow(rowXml, r, ws) {
      let openTag = rowXml.match(/^<row [^>]*?(\/?)>/);
      let inner = openTag[1] === '/' ? '' : rowXml.slice(openTag[0].length, rowXml.length - 6);
      let ot = openTag[0].replace(/\/>$/, '>').replace(/ spans="[^"]*"/, '');
      const cells = inner.match(/<c [^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) || [];
      const map = new Map(cells.map(c => [c.match(/ r="([A-Z]+)\d+"/)[1], c]));
      for (const w of ws) {
        const old = map.get(w.col);
        let s = old && (old.match(/ s="(\d+)"/) || [])[1];
        if (s != null) s = +s;
        else { s = w.like ? cellStyle(w.col + w.like) : null; if (s == null) s = rowStyle(r); if (s == null) s = cellStyle(w.col + 18) || rowStyle(18) || 0; }
        if (w.st) s = ST[w.st];
        else if (NUMCOLS.has(w.col) && (dataRows.has(r) || w.kind === 'n')) s = (w.mark === 'nf' || w.mark === 'guess') ? ST.numY : (w.dec ? ST.dec : ST.num);
        const sAttr = s ? ` s="${s}"` : '';
        let c;
        if (w.kind === 'n') c = `<c r="${w.cell}"${sAttr}><v>${w.v}</v></c>`;
        else if (w.kind === 'f') c = `<c r="${w.cell}"${sAttr}><f>${esc(w.v)}</f></c>`;
        else if (w.kind === 's') c = `<c r="${w.cell}"${sAttr} t="inlineStr"><is><t>${esc(w.v)}</t></is></c>`;
        else c = old ? old.replace(/ s="\d+"/, '').replace('<c ', `<c${sAttr} `.replace('<c s', '<c s')) : `<c r="${w.cell}"${sAttr}/>`;
        if (!w.kind && old) c = old.replace(/ s="\d+"/, '').replace(/^<c /, `<c${sAttr} `);
        if (w.kind === 'del') { map.delete(w.col); continue; }
        map.set(w.col, c);
      }
      // 資料列的 X〜AA 原本就有的數字也統一格式（找不到的黃底除外）
      if (dataRows.has(r)) for (const [col, c] of map) {
        if (!NUMCOLS.has(col) || ws.some(w => w.col === col)) continue;
        if (!/<v>|<f>|<f /.test(c) || / t="(s|inlineStr|str)"/.test(c)) continue;
        map.set(col, c.replace(/ s="\d+"/, '').replace(/^<c /, `<c s="${ST.num}" `));
      }
      const sorted = [...map.entries()].sort((a, b) => colNum(a[0]) - colNum(b[0])).map(e => e[1]).join('');
      return ot + sorted + '</row>';
    }

    // 被清掉的格子如果是合併儲存格的左上角，合併也拿掉
    const delSet = new Set(all.filter(w => w.kind === 'del').map(w => w.cell));
    xml = xml.replace(/<mergeCell ref="([A-Z]+\d+):[A-Z]+\d+"\/>/g, (a, tl) => delSet.has(tl) ? '' : a);
    xml = xml.replace(/<mergeCells count="\d+">([\s\S]*?)<\/mergeCells>/, (a, b) => { const n = (b.match(/<mergeCell /g) || []).length; return n ? `<mergeCells count="${n}">${b}</mergeCells>` : ''; });
    if (extraXf.length) sty = sty.replace(xfsM[0], `<cellXfs count="${nXf}">${xfsM[2]}${extraXf.join('')}</cellXfs>`);
    zip.file('xl/styles.xml', sty);
    zip.file(sheetPath, xml);
    // 打開時讓 Excel 全部重算
    let wb2 = wbXml.replace(/<calcPr([^>]*)\/>/, (a, b) => '<calcPr' + b.replace(/ fullCalcOnLoad="\d"/, '') + ' fullCalcOnLoad="1"/>');
    zip.file('xl/workbook.xml', wb2);
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  function settingsWrites(calc, cfg) {
    const w = [];
    if (calc.settingsFree) {
      w.push({ cell: 'X9', kind: 's', v: '【參數】改這裡，整張表跟著變', st: 'title' });
      const L = [['X10', '匯率（台幣→日圓）', 'Z10', cfg.rate, 'dec'], ['X11', '運費・稅', 'Z11', cfg.ship, 'dec'], ['X12', 'Support（24m／點）', 'Z12', cfg.support, 'num'], ['X13', '設計成本（≦25A／點）', 'Z13', cfg.design, 'num']];
      for (const [a, t, b, v, f] of L) { w.push({ cell: a, kind: 's', v: t, st: 'text' }); w.push({ cell: b, kind: 'n', v, st: f }); }
      w.push({ cell: 'Z16', kind: 's', v: '報價倍率', st: 'text' });
    }
    if (calc.aa16 == null || calc.aa16 === '') w.push({ cell: 'AA16', kind: 'n', v: cfg.mult, st: 'dec' });
    // 右邊說明欄（AC16〜）：空的、或是原本那張 Fitting／設計費的小表，就換成整理過的規則
    if (calc.noteArea !== 'other') {
      for (let r = 16; r <= 30; r++) for (const c of ['AC', 'AD', 'AE', 'AF']) w.push({ cell: c + r, kind: 'del' });
      RULES.forEach((t, k) => w.push({ cell: 'AC' + (16 + k), kind: 's', v: t, st: k ? 'text' : 'title' }));
    }
    return w;
  }
  const RULES = [
    '【計算規則】',
    '① 日本成本 ＝ 台灣價格 × 匯率(Z10) × 運費・稅(Z11)',
    '② 報價 ＝ 日本成本 × 報價倍率(AA16)；N 単価 ＝ 報價',
    '③ Pipe：同尺寸・材質・BA/EP/AP，Hookup 一律無縫',
    '　　厚度取台灣最常買的；同品名取最新採購日',
    '④ Fittings：BA/AP ＝ Union × 4；EP ＝ (Gland＋Nut＋Gasket) × 3',
    '　　3/4" 以上再加 90° Elbow × 6',
    '⑤ Support：24m 點 ＝ Z12，其他長度按米換算',
    '⑥ 設計：25A 以下 ＝ Z13；以上按 A 數等比（50A × 2、100A × 4）',
    '⑦ 焊接・測試・管理・交通住宿 ＝ 同工程類型的下包報價（多家取最便宜）',
    '⑧ STICK 閥件：拆成 Ball／Diaphragm Valve＋PRV＋PI 加總（推測・待確認，黃底）',
    '⑨ 黃底 ＝ 找不到或推測，請人工確認（原因在 R 欄）',
    '⑩ 每格的出處、比對的儲存格、對照表、判斷基準 → 另一個「出處」Excel'
  ];

  // 寫法對照表：客戶的寫法 → 我方單價表的品名，同一種寫法只列一次
  function mapping(log) {
    const m = new Map();
    for (const l of log) {
      if (l.結果 === '略過' || !/^(Pipe|Fittings)$/.test(l.項目)) continue;
      const part = l.項目 === 'Fittings' && l.結果 !== '找不到' ? l.說明 : '';
      const key = l.項目 + '|' + l.計算表規格 + '|' + part + '|' + (l.品名規格 || l.說明);
      let e = m.get(key);
      if (!e) {
        const nf = l.結果 === '找不到';
        e = { 客戶項目: l.項目 + (part ? '（' + part + '）' : ''), 客戶寫法: l.計算表規格,
          結果: nf ? '找不到' : (/^多/.test(l.結果) ? '多筆取一' : '唯一'),
          我方品名: nf ? '（單價表沒有）' : l.品名規格, 料件編號: l.料件編號 || '',
          判斷基準: nf ? l.說明 : judge(l), 出現列數: 0, 計算表列: [] };
        m.set(key, e);
      }
      e.出現列數++; if (e.計算表列.length < 5) e.計算表列.push(l.計算表列);
    }
    return [...m.values()].sort((a, b) => a.客戶項目.localeCompare(b.客戶項目) || String(a.客戶寫法).localeCompare(String(b.客戶寫法)))
      .map(e => Object.assign(e, { 計算表列: e.計算表列.join('、') + (e.出現列數 > 5 ? '…' : '') }));
  }
  function judge(l) {
    const out = [];
    if (l.項目 === 'Pipe') {
      out.push('尺寸＋材質＋表面處理相同、單位 M 的 Tube/Pipe');
      const r = (l.說明.match(/選 (.*)）$/) || [])[1]; if (r) out.push('選 ' + r);
    } else out.push(l.說明 + '：' + (/Union|Nut|Gasket/.test(l.說明) ? '尺寸＋材質相同（這類配件品名不寫 BA/EP，不比）' : '尺寸＋材質＋表面處理相同'));
    if (/^多/.test(l.結果)) out.push('同品名取最新採購日期 ' + (l.採購日期 || ''));
    return out.join('；');
  }
  const CRITERIA = [
    ['1', '客戶寫法怎麼拆', '「1/4"-xxx-SUS316L BA」＝ 尺寸 - xxx - 材質 表面處理。尺寸以 H 欄為準，材質 I 欄、表面處理 J 欄；空白才從 E 欄拆。', '「1/4"-xxx-SUS316L BA」＝ サイズ - xxx - 材質 表面処理。サイズは H 列、材質は I 列、表面処理は J 列を優先し、空欄なら E 列から読み取る。'],
    ['2', '客戶 Pipe ＝ 我方 Tube/Pipe', '客戶寫 Pipe，單價表可能叫 Tube（英吋）或 Pipe（A 尺寸），兩種都算，單位要是 M。', '客先の Pipe は単価表では Tube（インチ）または Pipe（A サイズ）。どちらも対象、単位は M。'],
    ['3', 'SUS316 ＝ SUS316L', '客戶寫 SUS316 視同 SUS316L。', '客先の SUS316 は SUS316L とみなす。'],
    ['4', '有縫／無縫', 'Hookup 一律無縫（Ethan 12/1 確認）。BA/EP 只取品名有「無縫」的。', 'Hookup は全てシームレス（12/1 Ethan 確認）。BA/EP は品名に「無縫」があるものだけ。'],
    ['5', '厚度（1.0T、1.24T、5S…）', '客戶沒寫厚度。取台灣最常買的那種厚度（例：1/4"・3/8"・1/2" BA＝1.0T，EP 1/2"＝1.24T，1" 以上和 A 尺寸＝5S）。※最常買規則待蘇次長確認', '客先は肉厚を書かない。台湾で最も多く購入している肉厚を採用（例：1/4"・3/8"・1/2" BA＝1.0T、EP 1/2"＝1.24T、1" 以上・A サイズ＝5S）。※要確認'],
    ['6', '好幾筆時', '同一品名有好幾筆 → 取採購日期最新的那筆（Calvin 12/1 確認）。其他列在「其他候選」。', '同じ品名が複数 → 購入日が最新のものを採用（12/1 Calvin 確認）。他は「其他候選」に。'],
    ['7', 'Fittings 算法', 'BA/AP：Union × 4。EP：Gland＋Nut＋Gasket 各 × 3。3/4" 以上再加 90° Elbow × 6。', 'BA/AP：Union × 4。EP：Gland＋Nut＋Gasket 各 × 3。3/4" 以上は 90° Elbow × 6 を追加。'],
    ['8', '配件的 BA/EP', 'Union、Nut、Gasket 品名常不寫 BA/EP，所以只比尺寸和材質；Gland、Elbow 要比 BA/EP。', 'Union・Nut・Gasket は品名に BA/EP がないことが多いのでサイズと材質のみ照合。Gland・Elbow は BA/EP も照合。'],
    ['9', '尺寸寫法', '1/4" 不會對到 1-1/4"；有「*」「×」的是異徑件，不用。', '1/4" は 1-1/4" に一致させない。「*」「×」入りは異径品なので使わない。'],
    ['10', '先不自動判斷的', 'EVANS、Aptech 調壓閥、Penetration 等特殊 STICK、雙套管／異徑管、非 BA/AP/EP（SGP、PFA 等）的配件 → 黃底，R 欄寫原因，請人工填。', 'EVANS・Aptech・Penetration 等の特殊 STICK、二重管・異径管、BA/AP/EP 以外（SGP・PFA 等）の継手 → 黄色、R 列に理由、手入力。'],
    ['13', 'STICK 閥件組（草案）', '比對計算表 E 欄描述＋H 欄尺寸，拆成 Ball Valve／Diaphragm Valve／PRV（Regulator）／PI（Gauge，一律 1/4"）／Check Valve，各取一筆加總填 X 欄。/HIGH PURITY → EP＋VCR，其他 → BA＋SWG；同品名取採購最多→最新。※推測，待 Ethan／Calvin 確認，黃底。', '計算表 E 列の説明＋H 列のサイズを照合し、Ball Valve／Diaphragm Valve／PRV（Regulator）／PI（Gauge、1/4" 固定）／Check Valve に分解、各1件の合計を X 列へ。/HIGH PURITY → EP＋VCR、その他 → BA＋SWG。※推定・要確認、黄色。'],
    ['14', '下包報價要同工程類型', '報價單 H5（例：Bulk Gas system）和下包檔名／H5（例：TI-07.Exhaust）比對，不同類型的下包檔不用（POU 名稱都叫 PIPE 1-1，混用會抓錯）。同類型有好幾家才取最便宜。', '見積書 H5（例：Bulk Gas system）と下請けファイル名／H5（例：TI-07.Exhaust）を照合し、工事種別が違うファイルは使わない（POU 名がどれも PIPE 1-1 のため）。同種別で複数社の場合のみ最安。'],
    ['11', '單價', '用單價表「單價」欄（未稅）。成本＝單價 × 匯率 × 運費稅；報價＝成本 × 倍率（AA16）。', '単価表の「單價」（税抜）を使用。原価＝単価 × 為替 × 運賃・税；見積＝原価 × 倍率（AA16）。'],
    ['12', 'ST07 不是厚度', 'S 欄的 ST07 是 Data Sheet 編號。', 'S 列の ST07 はデータシート番号で肉厚ではない。']
  ].map(([no, a, b, c]) => ({ 編號: +no, 項目: a, 判斷基準: b, '判断基準（日本語）': c }));

  // 出處檔：一列一件事。哪一格、填了多少、參考了哪一筆（或為什麼找不到）
  function sourceBook(XLSX, log) {
    const ref = l => l.廠商 == null ? '' : [l.廠商, l.品名規格, l.單價表規格, l.單價 != null ? l.單價 + ' 元/' + (l.單位 || '') : '', l.採購日期, l.採購單號 ? 'PO ' + l.採購單號 : '', l.單價表列 ? '單價表第 ' + l.單價表列 + ' 列' : (l.下包檔位置 || '')].filter(Boolean).join('｜');
    const cmpCells = l => l.比對儲存格 || (/^(Pipe|Fittings)$/.test(l.項目) ? `E${l.計算表列}、H${l.計算表列}、I${l.計算表列}、J${l.計算表列}` : l.說明 === '下包報價' ? `A${l.計算表列}、D${l.計算表列}` : `H${l.計算表列}、K${l.計算表列}`);
    const row = l => ({ 列: l.計算表列, POU: l.POU, 項目: l.項目, 規格: l.計算表規格, 比對儲存格: cmpCells(l), 結果: l.結果, 說明: l.說明, 參考資料: ref(l), 其他候選: l.其他候選 || '' });
    const wb = XLSX.utils.book_new();
    const add = (rows, name, cols) => {
      const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{ 說明: '沒有資料' }]);
      ws['!cols'] = cols.map(w => ({ wch: w }));
      ws['!autofilter'] = { ref: ws['!ref'] };
      XLSX.utils.book_append_sheet(wb, ws, name);
    };
    const nf = log.filter(l => l.結果 === '找不到').map(l => ({ 列: l.計算表列, POU: l.POU, 項目: l.項目, 規格: l.計算表規格, 為什麼找不到: l.說明 }));
    const multi = log.filter(l => /^多/.test(l.結果)).map(row);
    add(nf, '找不到', [7, 12, 22, 28, 70]);
    add(log.filter(l => l.結果 === '推測・待確認').map(row), 'STICK推測', [7, 12, 14, 34, 16, 14, 50, 90, 70]);
    add(multi, '多筆已取一筆', [7, 12, 22, 28, 16, 14, 26, 90, 70]);
    add(log.filter(l => l.結果 !== '略過').map(row), '全部出處', [7, 12, 22, 28, 16, 14, 26, 90, 70]);
    add(mapping(log), '寫法對照表', [12, 28, 16, 44, 16, 60, 8, 24]);
    add(CRITERIA, '判斷基準', [6, 22, 70, 70]);
    return XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  }

  root.QuoteEngine = { DEFAULTS, systemOf, vendorSystem, sourceBook, loadPriceTable, readCalc, readVendor, plan, writeBack, settingsWrites, fmtDate };
  if (typeof module !== 'undefined') module.exports = root.QuoteEngine;
})(typeof window !== 'undefined' ? window : globalThis);
