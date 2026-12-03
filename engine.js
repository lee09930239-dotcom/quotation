/* 報價單自動填入引擎 — 瀏覽器與 Node 共用
 * 依賴：XLSX (SheetJS) 讀檔、JSZip 改寫 xlsx（保留原檔所有格式、外部連結、公式）
 */
(function (root) {
  'use strict';

  const DEFAULTS = { rate: 5, ship: 1.25, mult: 1.5, support: 80000, design: 196000, elbow: 6, unit: 12, oldRatio: 1.8, oldMult: 1.6, prefer: '彰京' };
  let PREFER = DEFAULTS.prefer; // 優先廠商（會議：看彰京，彰京有日本品牌）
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
    const items = []; let bad = 0, latest = null;
    for (let r = 1; r < rows.length; r++) {
      const x = rows[r]; if (!x || !x[iName]) continue;
      const price = +x[iPrice]; if (!isFinite(price) || price <= 0) { bad++; continue; }
      const dt = parseDate(x[iDate]); if (dt && (!latest || dt > latest)) latest = dt;
      const name = String(x[iName]).replace(/\s+/g, ' ').trim();
      items.push({
        row: r + 1, code: x[iCode], name, spec: x[iSpec] || '', vendor: x[iShort] || '', po: x[iPO] || '',
        date: parseDate(x[iDate]), cur: x[iCur] || 'NTD', price, unit: x[iUnit] || '',
        _n: ' ' + name.toUpperCase() + ' '
      });
    }
    items.badPrice = bad; items.latest = latest;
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
    if (mat === 'SUS*') return / SUS3/.test(n);
    if (mat === 'SUS316L') return / SUS316L? /.test(n);
    if (mat === 'SUS304L') return / SUS304L? /.test(n);
    return n.includes(' ' + mat.toUpperCase());
  }
  function finMatch(it, fin) { return fin ? it._n.includes(' ' + fin + ' ') : true; }
  // 排序：優先廠商（彰京）在前 → 日期新的在前
  const isPref = it => !!PREFER && String(it.vendor).includes(PREFER);
  function pick(cands) {
    cands.sort((a, b) => (isPref(b) - isPref(a)) || (b.date || 0) - (a.date || 0) || b.row - a.row);
    return cands;
  }

  // 相近尺寸（12/2 會議：單價表沒有的尺寸，用相近尺寸推算；先往大一號找＝比較安全）
  const LADDER = [['1/4"', '3/8"', '1/2"', '5/8"', '3/4"', '1"', '1-1/4"', '1-1/2"', '2"', '2-1/2"', '3"', '4"'],
    ['6A', '8A', '10A', '15A', '20A', '25A', '32A', '40A', '50A', '65A', '80A', '100A', '125A', '150A', '200A']];
  function nearSizes(size) {
    for (const L of LADDER) { const i = L.indexOf(size); if (i < 0) continue;
      const out = []; if (L[i + 1]) out.push(L[i + 1]); if (L[i - 1]) out.push(L[i - 1]); if (L[i + 2]) out.push(L[i + 2]); return out; }
    return [];
  }
  // 比照類似品項尺寸：所有尺寸依「跟原尺寸差多少」排序（不限 ±2 號、英吋／A 都試）
  function forcedSizes(size) {
    const a = sizeToA(size); const all = LADDER[0].concat(LADDER[1]).filter(z => z !== size);
    if (a == null) return all;
    return all.map(z => [z, Math.abs((sizeToA(z) || 1e9) - a)]).sort((x, y) => x[1] - y[1]).map(x => x[0]);
  }
  function findNear(s, fn) {
    let c = fn(s); if (c.length) return { c, s, alt: null };
    for (const z of nearSizes(s.size)) { const s2 = Object.assign({}, s, { size: z }); c = fn(s2); if (c.length) return { c, s: s2, alt: z }; }
    return { c: [], s, alt: null };
  }
  // 雙套管／異徑管：「1/4"×1/2"-xxx-SUS316L EP × SUS316L BA」→ [內管, 外管]（12/2 會議：兩支相加）
  function splitDouble(desc, sp) {
    const [sz, m] = String(desc || '').split('-xxx-');
    const sizes = String(sz || '').split(/[×*]/).map(x => normSize(x.trim()));
    if (sizes.length !== 2 || sizes.some(x => !x)) return null;
    const ms = String(m || '').split(/\s*[×*]\s*/);
    const one = t => { t = String(t || '').toUpperCase(); const mm = t.match(/SUS3\d\dL?/); const f = t.match(/\b(BA|EP|AP)\b/);
      return { mat: mm ? (mm[0] === 'SUS316' ? 'SUS316L' : mm[0]) : sp.mat, fin: f ? f[1] : (mm ? 'AP' : sp.fin) }; };
    const a = one(ms[0]), b = ms.length > 1 ? one(ms[1]) : a;
    return [Object.assign({}, sp, a, { size: sizes[0], reducer: false }), Object.assign({}, sp, b, { size: sizes[1], reducer: false })];
  }
  // 3 月舊報價（RC2026033001A）：找不到的項目參考它（12/2 會議：成本用它的成本，倍率 1.6）
  // 比照類似品項：3 月報價裡同項目（Pipe／Fittings／Labor…）、描述關鍵字重疊最多的一列
  const kw = t => new Set(String(t || '').toUpperCase().replace(/[”“″]/g, '"').split(/[^A-Z0-9."\/\-]+/).filter(w => w && w !== 'XXX' && w !== '-' && w !== '+'));
  const itemKey = t => String(t || '').toUpperCase().replace(/S$/, '').trim();
  function fuzzyOld(OLD, row) {
    if (!OLD || !OLD.list) return null;
    const want = kw(row.desc), it = itemKey(row.item); let best = null, bs = 0;
    for (const o of OLD.list) {
      if (itemKey(o.item) !== it) continue;
      let sc = 0; for (const w of kw(o.desc)) if (want.has(w)) sc += /"|\d/.test(w) ? 2 : 1;
      if (o.len && o.len === String(row.len || '')) sc += 0.5;
      if (sc > bs) { bs = sc; best = o; }
    }
    return best ? Object.assign({ score: bs }, best) : null;
  }
  function readOldQuote(XLSX, data, name) {
    const wb = XLSX.read(data, { type: 'array' });
    const sn = wb.SheetNames.find(n => /POU Model/i.test(n)) || wb.SheetNames.find(n => n === CALC_SHEET);
    if (!sn) throw new Error('3 月舊報價裡找不到「POU Model」或「計算表」分頁');
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: null });
    const map = new Map(), list = [];
    for (let i = FIRST_ROW - 1; i < rows.length; i++) {
      const x = rows[i]; if (!x || !x[0] || !x[3]) continue;
      const n = +x[13]; if (!isFinite(n) || n < 0) continue; // 0 也留著：3 月 STICK 閥件列是 0，價格算在 Pipe 列
      const o = { n, row: i + 1, sheet: sn, file: name || '', unit: String(x[12] || '') };
      const k1 = `${x[3]}|${x[4]}|${x[10]}`, k2 = `${x[3]}|${x[4]}`;
      if (!map.has(k1)) map.set(k1, o); if (!map.has(k2)) map.set(k2, o);
      if (n > 0) list.push(Object.assign({ item: String(x[3]), desc: String(x[4] || ''), len: String(x[10] || '') }, o));
    }
    map.list = list;
    return map;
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
    if (c.length && isPref(c[0])) notes.push(PREFER + '優先');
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

  // ---------- 台灣過去報價（F16 成本分析及報價單）的「材料單價表」：STICK 閥件先從這裡找，日期新的優先 ----------
  function readTwQuotes(XLSX, list) {
    const out = [];
    for (const { data, name } of list) {
      const wb = XLSX.read(data, { type: 'array' });
      const dm = String(name || '').match(/(20\d{2})(\d{2})(\d{2})/); const date = dm ? dm[1] + '/' + dm[2] + '/' + dm[3] : '';
      for (const sn of wb.SheetNames.filter(n => /材料單價表/.test(n))) {
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: null });
        const h = rows.findIndex(r => r && r.some(x => /項次|Item/.test(String(x || ''))) && r.some(x => /材料|Material/.test(String(x || '')))); if (h < 0) continue;
        const hd = rows[h].map(x => String(x || ''));
        const iN = hd.findIndex(x => /^材料/.test(x)), iU = hd.findIndex(x => /^單位/.test(x)), iP = hd.findIndex(x => /^單價/.test(x)), iC = hd.findIndex(x => /^Cost/i.test(x));
        for (let i = h + 1; i < rows.length; i++) {
          const x = rows[i]; if (!x || !x[iN]) continue;
          const cost = iC >= 0 && +x[iC] > 0 ? +x[iC] : +x[iP]; if (!(cost > 0)) continue;
          const nm = String(x[iN]).replace(/\s+/g, ' ').trim();
          out.push({ name: nm, _n: ' ' + nm.toUpperCase() + ' ', price: cost, quote: +x[iP] || null, unit: x[iU] || '', file: name, sheet: sn, row: i + 1, date, useCost: iC >= 0 && +x[iC] > 0 });
        }
      }
    }
    out.sort((a, b) => (b.date > a.date) - (b.date < a.date));
    return out;
  }
  function findTwPart(tw, kind, size, st) {
    const sz = it => hasSize(it, size);
    let c = [];
    if (kind === 'Ball Valve') c = tw.filter(it => /BALL VALVE/.test(it._n) && sz(it));
    else if (kind === 'Diaphragm Valve') c = tw.filter(it => /DIAPHRAGM VALVE/.test(it._n) && sz(it));
    else if (kind === 'Regulator (PRV)') { c = tw.filter(it => /REGULATOR/.test(it._n) && sz(it)); const f = c.filter(it => it._n.includes('(' + st.fin + ')')); if (f.length) c = f; }
    else if (kind === 'Gauge (PI)') c = tw.filter(it => /\bGAUGE\b/.test(it._n));
    else if (kind === 'Check Valve') c = tw.filter(it => /CHECK VALVE/.test(it._n) && sz(it));
    return c;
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

  const SERIAL_ITEM = { '1.1': 'Pipe', '1.2': 'Fittings', '1.3': 'Support & piping clamp', '2.1': 'Design/Isometrics', '2.2': 'Labor for welding and/or connecting', '2.3': 'Labor for testing', '3.1': 'Management Fee', '3.2': 'Travel/Accommodation' };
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
      // 客戶檔偶爾把規格寫進 D 欄（例：INT 1-44 的 D＝「4mm-xxx-NYLON」）→ 依編號推回項目，D 當規格
      let item = String(val(r, 3) || ''), desc = val(r, 4), fixed = null;
      if (/-xxx-/.test(item) && SERIAL_ITEM[String(val(r, 1))]) { fixed = item; desc = item; item = SERIAL_ITEM[String(val(r, 1))]; }
      rows.push({
        r, pou: String(pou), type: String(pou).split(' ')[0], cat: val(r, 2), item, fixed,
        desc, spec: parseSpec(desc, val(r, 7), val(r, 8), val(r, 9)), len: val(r, 10), qty: val(r, 11),
        nNum: (x => x && !x.f && typeof x.v === 'number' ? x.v : null)(get(r, 13)), has: { N: filled(r, 13), R: filled(r, 17), X: filled(r, 23), Y: filled(r, 24), Z: filled(r, 25), AA: filled(r, 26) }
      });
    }
    // 參數區空著、或是之前用這個工具寫進去的（可以重跑）
    const settingsFree = /【參數】|【自動填入設定】/.test(String(val(9, 23) || '')) || [7, 8, 9, 10, 11, 12, 13, 14, 15].every(r => !filled(r, 23) && !filled(r, 25));
    let note = 'empty';
    for (let r = 16; r <= 34 && note !== 'other'; r++) for (let c = 28; c <= 31; c++) {
      const v = val(r, c); if (v == null || v === '') continue;
      note = /Fitting|BA AP|^EP$|Union|Gland|Elbow|設計費|25A|50A|100A|Support|【計算規則】|^[①-⑳]|^　　/.test(String(v)) || typeof v === 'number' ? (note === 'empty' ? 'template' : note) : 'other';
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

  // ---------- 防呆：跑之前／寫之前檢查，回傳要提醒的事 ----------
  function checks(o) {
    const w = [];
    if (o.cfg && (o.cfg.mult < 1.2 || o.cfg.mult > 2)) w.push(`報價倍率是 ${o.cfg.mult}，平常在 1.4〜1.5。確定嗎？`);
    if (o.items && o.items.latest) {
      const days = Math.round((Date.now() - o.items.latest) / 864e5);
      if (days > 92) w.push(`單價表最新一筆是 ${fmtDate(o.items.latest)}（${days} 天前），超過 3 個月。要不要先跟台灣要新的單價表？`);
    }
    if (o.items && o.items.badPrice) w.push(`單價表有 ${o.items.badPrice} 筆單價是 0 或負數，已經略過不用。`);
    if (o.skippedVendor && o.skippedVendor.length) w.push(`這幾個下包檔的工程類型跟報價單（${o.system}）不同，不會用：${o.skippedVendor.join('、')}`);
    if (o.gaps && o.gaps.length) w.push(`有 ${o.gaps.length} 個品項同一家廠商的價格前後差超過 30%（例：${o.gaps.slice(0, 3).map(g => `${g.廠商} ${g.品名} ${g.最低}〜${g.最高}`).join('；')}）。已照規則取彰京／最新的價格，清單在出處檔「價格差異」分頁。`);
    if (o.calc && !o.calc.rows.length) w.push('計算表裡沒有讀到任何 POU 列（A 欄從第 18 列開始），請確認檔案。');
    return w;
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

  function plan(calc, items, vendor, cfg) {
    cfg = Object.assign({}, DEFAULTS, cfg || {});
    PREFER = cfg.prefer;
    const writes = [];   // {cell, kind:'n'|'f'|'s', v, mark:'red'|'yellow'}
    const log = [];      // 出處
    const C = { filled: 0, multi: 0, notfound: 0, skipped: 0, guess: 0 };
    const RATE = '$Z$10', SHIP = '$Z$11', MULT = '$AA$16', SUP = '$Z$12', DES = '$Z$13', ELB = '$Z$14', UNIT = '$Z$15', OLDR = '$Z$7', OLDM = '$Z$8';
    const OLD = cfg.old || null;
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
      const r = row.r, base = { 計算表列: r, POU: row.pou, 項目: row.item, 計算表規格: row.desc };
      let sp = row.spec;
      // 非不鏽鋼（SGP、HIVP、PFA、Nylon、PE、Flex…）：Calvin 12/2「一律以 AP 管的價格報價」→ 同尺寸不鏽鋼 AP 管／接頭
      const nonSus = /^(Pipe|Fittings)$/.test(row.item) && !/SUS3/i.test(String(row.desc || '')) && /SGP|HI ?VP|PFA|NYLON|\bPE\b|FLEX|CRYO|PVC|\bPP\b/i.test(String(row.desc || ''));
      if (nonSus) sp = Object.assign({}, sp, { mat: 'SUS*', fin: 'AP', nonSus: true }, /mm$/.test(sp.size || '') ? { size: '1/4"', mmSize: sp.size } : {});
      const notes = [];
      if (nonSus) notes.push(sp.mmSize ? `非不鏽鋼 ${sp.mmSize} → 用最小的 AP 管（1/4"）` : `非不鏽鋼 → 比照同尺寸 AP 管價格（${String(row.desc).split('-xxx-').pop()}）`);
      if (row.fixed) notes.push(`客戶檔此列 D 欄寫的是規格「${row.fixed}」，依編號 ${row.item ? '視為 ' + row.item : ''} 計價`);
      const nsNote = () => { if (notes.length && !row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: notes.join('；') }); };
      const free = k => !row.has[k];
      const skip = (why) => { C.skipped++; log.push(Object.assign({}, base, { 結果: '略過', 說明: why })); };

      if (row.type === 'STICK' && /^SUD/i.test(row.item)) {
        if (row.has.X) { skip('台灣價格欄已有值，未覆蓋'); continue; }
        const st = stickParts(row.desc, sp.size);
        const cmp = `比對計算表 E${r}「${row.desc}」、H${r}「${sp.size || ''}」`;
        if (!st || !st.parts.length) { mark('STICK：這種閥件組單價表沒有對應（EVANS／Aptech／Penetration 等），請人工填', null, cmp); continue; }
        if (cfg.tw && cfg.tw.length) {
          const tg = st.parts.map(([k, q]) => [k, findTwPart(cfg.tw, k, sp.size, st), q]);
          if (tg.every(g => g[1].length)) {
            writes.push({ cell: 'X' + r, kind: 'f', v: tg.map(g => g[2] > 1 ? `${g[1][0].price}*${g[2]}` : `${g[1][0].price}`).join('+') });
            if (free('Y')) writes.push({ cell: 'Y' + r, kind: 'n', v: 1 });
            if (free('Z')) writes.push({ cell: 'Z' + r, kind: 'f', v: `X${r}*Y${r}*${RATE}*${SHIP}` });
            if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
            const f0 = tg[0][1][0];
            if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: `台灣過去報價（${f0.file}「${f0.sheet}」，Cost 欄）：` + tg.map(g => `${g[0]}${g[2] > 1 ? '×' + g[2] : ''}＝第${g[1][0].row}列「${g[1][0].name}」${g[1][0].price}`).join('＋') });
            C.filled++; C.tw = (C.tw || 0) + 1;
            for (const g of tg) log.push(Object.assign({}, base, { 結果: '台灣過去報價', 說明: `STICK ${g[0]} × ${g[2]}（台灣過去報價，日期新的優先；用 Cost 欄）`, 比對儲存格: `E${r}、H${r}`,
              廠商: '台灣過去報價', 品名規格: g[1][0].name, 單價: g[1][0].price, 單位: g[1][0].unit, 採購日期: g[1][0].date, 下包檔位置: `${g[1][0].file}「${g[1][0].sheet}」第 ${g[1][0].row} 列`, 其他候選: g[1].slice(1, 4).map(o => `${o.price}（${o.date} 第${o.row}列）`).join('；') }));
            continue;
          }
        }
        const got = st.parts.map(([k, q]) => [k, findStickPart(items, k, sp.size, st), q]);
        const miss = got.filter(g => !g[1].length).map(g => g[0]);
        if (miss.length) { mark(`STICK：單價表找不到 ${sp.size} ${miss.join('、')}`, got, cmp); continue; }
        writes.push({ cell: 'X' + r, kind: 'f', v: got.map(g => g[2] > 1 ? `${g[1][0].price}*${g[2]}` : `${g[1][0].price}`).join('+'), mark: 'guess' });
        if (free('Y')) writes.push({ cell: 'Y' + r, kind: 'n', v: 1 });
        if (free('Z')) writes.push({ cell: 'Z' + r, kind: 'f', v: `X${r}*Y${r}*${RATE}*${SHIP}` });
        if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
        const detail = got.map(g => `${g[0]}${g[2] > 1 ? '×' + g[2] : ''}＝單價表第${g[1][0].row}列「${g[1][0].name}」${g[1][0].price}（${g[1][0].vendor} ${fmtDate(g[1][0].date)}）`).join('＋');
        if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: `【比照類似品項】單價表、3 月報價、台灣過去報價皆無此閥件組，依組成零件（${st.hp ? 'HIGH PURITY 用 EP＋VCR' : '一般用 BA＋SWG'}）之台灣實際採購價加總計價。根據：${detail}` });
        C.filled++; C.forced = (C.forced || 0) + 1;
        for (const g of got) log.push(Object.assign({}, base, { 結果: '比照類似品項', 說明: `STICK ${g[0]} × ${g[2]}（${st.hp ? 'HIGH PURITY→EP＋VCR' : '一般→BA＋SWG'}；同品名取最常買→最新）`, 比對儲存格: `E${r}、H${r}`, 其他候選: others(g[1]) }, src(g[1][0])));
        continue;
      }
      if (row.item === 'Pipe') {
        if (row.has.X) { skip('台灣價格欄已有值，未覆蓋'); continue; }
        if (row.type === 'STICK') { mark('STICK 的 Pipe 規則未定，請人工填'); continue; }
        const segs = sp.reducer ? splitDouble(row.desc, sp) : [sp];
        if (!segs) { mark('雙套管／異徑管的寫法看不懂，請人工判斷'); continue; }
        if (segs.some(g => !g.size || !g.mat)) { mark(); continue; }
        const got = segs.map(g => findNear(g, x => findTube(items, x)));
        const bad = got.filter(g => !g.c.length);
        if (bad.length) { mark(`單價表找不到 ${bad.map(g => `${g.s.size} ${g.s.mat === 'SUS*' ? '不鏽鋼' : g.s.mat} ${g.s.fin}`).join('、')} 的管材（相近尺寸也沒有）`); continue; }
        if (segs.length > 1) notes.push('雙套管／異徑管 ＝ 兩支管相加（' + segs.map(g => `${g.size} ${g.mat} ${g.fin}`).join(' ＋ ') + '）');
        for (const g of got) if (g.alt) notes.push(`單價表沒有 ${segs[got.indexOf(g)].size}，用相近尺寸 ${g.alt}`);
        writes.push(got.length > 1 ? { cell: 'X' + r, kind: 'f', v: got.map(g => g.c[0].price).join('+') } : { cell: 'X' + r, kind: 'n', v: got[0].c[0].price }); nsNote();
        if (free('Z')) writes.push({ cell: 'Z' + r, kind: 'f', v: `X${r}*${RATE}*${SHIP}` });
        if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
        C.filled++; if (got.some(g => g.c.same > 1)) C.multi++;
        for (const g of got) log.push(Object.assign({}, base, { 結果: g.alt ? '相近尺寸' : (g.c.same > 1 ? '多筆，已取一筆' : '填入'),
          說明: (nonSus ? '非不鏽鋼→比照 AP 管；' : '') + (got.length > 1 ? (got.indexOf(g) ? '外管' : '內管') + '；' : '') + (g.alt ? `相近尺寸 ${g.alt} 代替；` : '') + '每米台灣價' + (g.c.rule ? '（選 ' + g.c.rule + '）' : ''), 其他候選: others(g.c) }, src(g.c[0])));
      } else if (row.item === 'Fittings') {
        if (row.has.X) { skip('台灣價格欄已有值，未覆蓋'); continue; }
        let segs = sp.reducer ? splitDouble(row.desc, sp) : [sp];
        let forcedSeg = false;
        if (segs && segs.some(g => !g.size || !/^(BA|AP|EP)$/.test(g.fin))) { // 比照類似品項：材質看不懂 → 當 AP 不鏽鋼；尺寸不明或 mm → 1/4"
          segs = segs.map(g => Object.assign({}, g, { fin: 'AP', mat: 'SUS304L', size: g.size && !/mm$/.test(g.size) ? g.size : '1/4"' })); forcedSeg = true;
        }
        if (!segs || segs.some(g => !g.size || !/^(BA|AP|EP)$/.test(g.fin))) { mark(!segs ? '雙套管／異徑管的寫法看不懂，請人工判斷' : '非 BA/AP/EP，規則未定'); continue; }
        const parts = []; // [名稱, 找到的結果, 數量（數字或公式）, 數量說明]
        const P = (name, g, word, opt, q, qs) => { const n = findNear(g, x => findPart(items, x, word, opt)); parts.push([name + (segs.length > 1 ? `（${g.size}）` : ''), n.c, q, qs, n.alt, g.size, g, word, opt]); };
        for (const g of segs) {
          if (g.fin === 'EP') {
            P('Gland', g, 'GLAND(-[SL])?', {}, 3, '3');
            P('Nut', g, 'NUT', { anyFin: true }, 3, '3');
            P('Gasket', g, 'GASKET', { anyFin: true, noMat: true }, 3, '3');
          } else if ((inchValue(g.size) || 0) < 0.5) {
            P('Union', g, 'UNION', { anyFin: true }, 4, '4'); // 12/2 會議：1/2"（4 分）以上不用 Union
          }
        }
        const big = segs[segs.length - 1], ivb = inchValue(big.size);
        if (ivb != null && ivb >= 0.75) {
          if (segs.length > 1) P('雙套 90° Elbow', segs[0], 'ELBOW', { exclude: /45度|REDUCING|TEE|SWG|PT/ }, `${ELB}*2`, `${cfg.elbow}×2（雙套彎頭＝單彎頭×2）`);
          else P('90° Elbow', big, 'ELBOW', { exclude: /45度|REDUCING|TEE|SWG|PT/ }, ELB, `${cfg.elbow}（Z14 彎頭顆數）`);
        }
        // 比照類似品項：相近尺寸也沒有 → 不分材質／等級，找尺寸最接近的同名配件
        let forced = forcedSeg;
        for (const p of parts) {
          if (p[1].length) continue;
          const o2 = Object.assign({}, p[8] || {}, { anyFin: true, noMat: true });
          for (const z of [p[5]].concat(forcedSizes(p[5]))) {
            const c = findPart(items, Object.assign({}, p[6], { size: z }), p[7], o2);
            if (c.length) { p[1] = c; p[4] = z === p[5] ? null : z; p[9] = true; forced = true; break; }
          }
        }
        const miss = parts.filter(p => !p[1].length).map(p => p[0]);
        if (miss.length) { mark(`單價表找不到 ${sp.size} ${sp.mat === 'SUS*' ? '不鏽鋼' : (sp.mat || '')} ${sp.fin} 的 ${miss.join('、')}（相近尺寸也沒有）`, parts); continue; }
        if (segs.length > 1) notes.push('雙套管／異徑管 ＝ 兩支管的配件相加');
        for (const p of parts) if (p[4]) notes.push(`${p[0]} 單價表沒有 ${p[5]}，用相近尺寸 ${p[4]}`);
        if (forced) {
          const why0 = (forcedSeg || !/SUS3\d\dL?\s+(BA|EP|AP)\b/i.test(String(row.desc || ''))) ? `${String(row.desc || '').split('-xxx-').pop() || '此材質'} 無採購紀錄，比照 AP 不鏽鋼配件計價` : `單價表無 ${sp.size} ${sp.mat || ''} ${sp.fin} 的此配件`;
          const basis = parts.filter(p => p[9] || forcedSeg).map(p => { const it = p[1][0]; return `${p[0]} 依 ${it.vendor} ${fmtDate(it.date)} 採購「${it.name}」${it.price} 元`; }).join('；');
          notes.length = 0; notes.push(`【比照類似品項】${why0}，採同類配件中規格最接近者計價。根據：${basis}`); C.forced = (C.forced || 0) + 1;
        }
        if (!parts.length) notes.push('1/2" 以上不用 Union、3/4" 未滿不用彎頭 → 配件 0');
        const f = parts.length ? parts.map(p => `${p[1][0].price}*${p[2]}`).join('+') : 0;
        writes.push(parts.length ? Object.assign({ cell: 'X' + r, kind: 'f', v: f }, forced ? { mark: 'guess' } : {}) : { cell: 'X' + r, kind: 'n', v: 0 }); nsNote();
        // 台灣的配件數是「每 12m 一組」：Y ＝ 組數 ＝ 長度 ÷ Z15，無條件進位（24M → 2 組，3M → 1 組）
        const flen = parseFloat(String(row.len || '').replace(/M$/i, ''));
        const sets = isFinite(flen) && flen > 0 ? Math.ceil(flen / cfg.unit) : null;
        if (free('Y')) writes.push(sets ? { cell: 'Y' + r, kind: 'f', v: `ROUNDUP(${flen}/${UNIT},0)` } : { cell: 'Y' + r, kind: 'n', v: 1 });
        if (free('Z')) writes.push({ cell: 'Z' + r, kind: 'f', v: `X${r}*Y${r}*${RATE}*${SHIP}` });
        if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
        C.filled++; if (parts.some(p => p[1].length > 1)) C.multi++;
        const setTxt = sets ? sets + ' 組（' + flen + 'm ÷ ' + cfg.unit + 'm 進位）' : '1 組（長度不明）';
        if (!parts.length) log.push(Object.assign({}, base, { 結果: '填入', 說明: `${sp.size} ${sp.fin}：1/2" 以上不用 Union、3/4" 未滿不用彎頭 → 配件 0` }));
        for (const p of parts) log.push(Object.assign({}, base, { 結果: forced ? '比照類似品項' : p[4] ? '相近尺寸' : (p[1].length > 1 ? '多筆，已取一筆' : '填入'), 說明: `${p[0]} × ${p[3]}／組 × ${setTxt}` + (p[4] ? `；相近尺寸 ${p[4]} 代替` : ''), 其他候選: others(p[1]) }, src(p[1][0])));
      } else if (row.item === 'Support & piping clamp') {
        // Calvin 12/3：報價一律 80,000（Z12）；已經有其他數字的照用；成本＝報價 ×0.7（80,000 → 56,000），成本一定要有
        if (row.has.AA) {
          if (free('Z')) writes.push({ cell: 'Z' + r, kind: 'f', v: `AA${r}*0.7` });
          if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: 'Support：報價沿用已填數字；成本 ＝ 報價 × 0.7' });
          C.filled++; log.push(Object.assign({}, base, { 結果: '填入', 說明: 'Support 報價沿用已填數字，成本 = 報價 × 0.7' })); continue;
        }
        if (row.nNum != null) {
          writes.push({ cell: 'AA' + r, kind: 'n', v: row.nNum });
          if (free('Z')) writes.push({ cell: 'Z' + r, kind: 'f', v: `AA${r}*0.7` });
          if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: `Support：報價沿用 N 欄已填的 ${row.nNum}；成本 ＝ 報價 × 0.7` });
          C.filled++; log.push(Object.assign({}, base, { 結果: '填入', 說明: `Support 報價沿用 N 欄 ${row.nNum}，成本 = 報價 × 0.7` })); continue;
        }
        const len = parseFloat(String(row.len || '').replace(/M$/i, ''));
        const prop = isFinite(len) && len > 0 && len !== 24;
        writes.push({ cell: 'AA' + r, kind: 'f', v: prop ? `ROUND(${SUP}/24*${len},0)` : SUP });
        if (free('Z')) writes.push({ cell: 'Z' + r, kind: 'f', v: `AA${r}*0.7` });
        const q = prop ? Math.round(cfg.support / 24 * len) : cfg.support;
        if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: `Support：24m 點報價 ${cfg.support.toLocaleString()}（Z12）${prop ? `，${len}m 按長度換算 ＝ ${q.toLocaleString()}` : ''}；成本 ＝ 報價 × 0.7（${Math.round(q * 0.7).toLocaleString()}）` });
        C.filled++; log.push(Object.assign({}, base, { 結果: '填入', 說明: `Support 報價 = Z12 × ${prop ? len + '/24 m' : '1'}，成本 = 報價 × 0.7` }));
      } else if (row.item === 'Design/Isometrics') {
        if (row.has.Z) { skip('日本成本欄已有值，未覆蓋'); continue; }
        const a = sizeToA(sp.size) || 25, k = Math.max(1, Math.round(a / 25 * 100) / 100);
        writes.push({ cell: 'Z' + r, kind: 'f', v: k === 1 ? DES : `${DES}*${k}` });
        if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
        C.filled++; log.push(Object.assign({}, base, { 結果: '填入', 說明: `設計成本 = 25A 基準 × ${k}（${sp.size || '尺寸不明，以 25A 計'} ≈ ${a}A）` }));
      } else if (LABOR.test(row.item)) {
        let vs = vendor && vendor[row.pou + '|' + row.item];
        if (!vs) { if (OLD && free('Z')) mark('沒有同工程類型的下包報價'); continue; } // 沒有下包：有 3 月報價就參考，沒有就空著
        vs = [].concat(vs).slice().sort((a, b) => a.price - b.price);
        const v = vs[0], many = vs.length > 1;
        if (row.has.Z) { skip('日本成本欄已有值，未覆蓋'); continue; }
        writes.push({ cell: 'Z' + r, kind: 'n', v: v.price });
        if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${MULT}` });
        C.filled++; if (many) C.multi++;
        log.push(Object.assign({}, base, { 結果: many ? '多家下包，已取最便宜' : '填入', 說明: '下包報價', 廠商: v.file, 單價: v.price, 下包檔位置: v.where,
          其他候選: vs.slice(1).map(o => `${o.price}（${o.where}）`).join('；') }));
      } else {
        if (row.has.Z || row.has.AA) { skip('已有值，未覆蓋'); continue; }
        if (row.type === 'STICK' && row.item === 'Fitting') { // 3 月報價所有 STICK 的 Fitting 都是 0（含在 Pipe 列）→ 比照
          writes.push({ cell: 'Z' + r, kind: 'f', v: '0' }); if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: '0' });
          if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: '比照 3 月報價：STICK 的配件費用含在同組 Pipe 列，此列 0' });
          C.filled++; C.old = (C.old || 0) + 1; log.push(Object.assign({}, base, { 結果: '參考3月報價', 說明: 'STICK 配件含在 Pipe 列（3 月報價所有 STICK 的 Fitting 都是 0）' }));
          continue;
        }
        mark(`「${row.item}」沒有計價規則`);
      }

      function res(c, what) {
        C.filled++; if (c.length > 1) C.multi++;
        log.push(Object.assign({}, base, { 結果: c.length > 1 ? '多筆，已取一筆' : '填入', 說明: what, 其他候選: others(c) }, src(c[0])));
      }
      function mark(why, parts, cmp) {
        let o = OLD && (OLD.get(`${row.item}|${row.desc}|${row.len}`) || OLD.get(`${row.item}|${row.desc}`));
        if (o && o.n === 0) {
          // 3 月的做法：STICK 閥件列填 0，閥件＋配管的材料價都算在同一 POU 的 Pipe 列。我們的 Pipe 列已參考那個價，這列填 0 避免重複
          const pp = row.type === 'STICK' && (OLD.get(`Pipe|${row.desc}|${row.len}`) || OLD.get(`Pipe|${row.desc}`));
          if (pp && pp.n > 0 && free('Z')) {
            writes.push({ cell: 'Z' + r, kind: 'f', v: '0' });
            if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: '0' });
            if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: `閥件價格含在 Pipe 列（同 3 月報價：${o.sheet} 第 ${o.row} 列為 0，第 ${pp.row} 列 Pipe 単価 ${pp.n}）` });
            C.filled++; C.old = (C.old || 0) + 1;
            log.push(Object.assign({}, base, { 結果: '參考3月報價', 說明: `閥件價格含在 Pipe 列（3 月報價 ${o.sheet} 第 ${o.row} 列為 0，閥件＋配管算在第 ${pp.row} 列 Pipe 単価 ${pp.n}）`, 下包檔位置: `${o.file} ${o.sheet} 第 ${pp.row} 列` }));
            return;
          }
          if (free('Z')) { // 3 月報價這一列本來就是 0（費用含在同組其他項目）→ 比照填 0
            writes.push({ cell: 'Z' + r, kind: 'f', v: '0' });
            if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: '0' });
            if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: `比照 3 月報價：此項目 3 月報價亦為 0（費用含在同組 Pipe 等項目；${o.sheet} 第 ${o.row} 列）` });
            C.filled++; C.old = (C.old || 0) + 1;
            log.push(Object.assign({}, base, { 結果: '參考3月報價', 說明: `3 月報價此列為 0（${o.sheet} 第 ${o.row} 列），費用含在同組其他項目`, 下包檔位置: `${o.file} ${o.sheet} 第 ${o.row} 列` }));
            return;
          }
          o = null;
        }
        if (o && free('Z')) {
          writes.push({ cell: 'Z' + r, kind: 'f', v: `${o.n}/${OLDR}` });
          if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${OLDM}` });
          if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: `參考 3 月報價（${o.sheet} 第 ${o.row} 列 単価 ${o.n}）：成本 ＝ ÷${cfg.oldRatio}（Z7），報價 ＝ 成本 × ${cfg.oldMult}（Z8）。原因：${why || '單價表找不到'}` });
          C.filled++; C.old = (C.old || 0) + 1;
          log.push(Object.assign({}, base, { 結果: '參考3月報價', 說明: `${why || '單價表找不到'} → 參考 3 月報價 ${o.sheet} 第 ${o.row} 列（単価 ${o.n}，成本 ÷${cfg.oldRatio}，倍率 ${cfg.oldMult}）`, 下包檔位置: `${o.file} ${o.sheet} 第 ${o.row} 列` }));
          return;
        }
        const fz = fuzzyOld(OLD, row);
        if (fz && free('Z')) {
          writes.push({ cell: 'Z' + r, kind: 'f', v: `${fz.n}/${OLDR}` });
          if (free('AA')) writes.push({ cell: 'AA' + r, kind: 'f', v: `Z${r}*${OLDM}` });
          writes.push({ cell: 'X' + r, kind: null, mark: 'guess' });
          if (!row.has.R) writes.push({ cell: 'R' + r, kind: 's', v: `【比照類似品項】單價表、3 月報價、台灣過去報價皆無此組合，比照規格最接近的 3 月報價項目計價。根據：3 月報價（RC2026033001A）「${fz.desc}」${fz.item} 単価 ${fz.n}（成本 ÷${cfg.oldRatio}，報價 ×${cfg.oldMult}）` });
          C.filled++; C.forced = (C.forced || 0) + 1;
          log.push(Object.assign({}, base, { 結果: '比照類似品項', 說明: `${why || '單價表找不到'} → 比照類似品項：3 月報價 ${fz.sheet} 第 ${fz.row} 列「${fz.desc}」（${fz.item}，単価 ${fz.n}）`, 下包檔位置: `${fz.file} ${fz.sheet} 第 ${fz.row} 列` }));
          return;
        }
        C.notfound++;
        const really = row.type === 'STICK' && cfg.tw && cfg.tw.length;
        if (really) { C.red = (C.red || 0) + 1; why = '真的沒有（單價表、3 月報價、台灣過去報價都找不到）：' + (why || ''); }
        writes.push({ cell: 'X' + r, kind: null, mark: really ? 'red' : 'nf' });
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
    // 同廠商・同品名，價格差超過 30% 的（用到的那幾筆才檢查）
    const grp = new Map(); for (const it of items) { const k = it.vendor + '|' + it.name; (grp.get(k) || grp.set(k, []).get(k)).push(it.price); }
    const gaps = new Map();
    for (const l of log) {
      if (l.廠商 == null || !l.品名規格) continue;
      const ps = grp.get(l.廠商 + '|' + l.品名規格) || []; if (ps.length < 2) continue;
      const lo = Math.min(...ps), hi = Math.max(...ps);
      if (hi / lo > 1.3 && !gaps.has(l.廠商 + '|' + l.品名規格)) gaps.set(l.廠商 + '|' + l.品名規格, { 廠商: l.廠商, 品名: l.品名規格, 最低: lo, 最高: hi, 用了: l.單價 });
    }
    return { writes, log, count: C, gaps: [...gaps.values()] };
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

    // 樣式：X〜AA 的數字一律「同字型、#,##0、不上色、不加框」；找不到的才紅底
    let sty = await zip.file('xl/styles.xml').async('string');
    const fillsM = sty.match(/<fills count="(\d+)">([\s\S]*?)<\/fills>/);
    const nFill = +fillsM[1];
    sty = sty.replace(fillsM[0], `<fills count="${nFill + 2}">${fillsM[2]}<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFF7C80"/><bgColor indexed="64"/></patternFill></fill></fills>`);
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
    const ST = { num: mk(3, fontId, 0), numY: mk(3, fontId, nFill), numR: mk(3, fontId, nFill + 1), dec: mk(4, fontId, 0), text: mk(0, fontId, 0), title: mk(0, boldId, 0) };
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
        else if (NUMCOLS.has(w.col) && (dataRows.has(r) || w.kind === 'n')) s = (w.mark === 'red' || w.mark === 'nf' || w.mark === 'guess') ? ST.numR : (w.dec ? ST.dec : ST.num);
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
      // 資料列的 X〜AA 原本就有的數字也統一格式（找不到的紅底除外）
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
    cfg = Object.assign({}, DEFAULTS, cfg || {});
    const w = [];
    if (calc.settingsFree) {
      w.push({ cell: 'X9', kind: 's', v: '【參數】改這裡，整張表跟著變', st: 'title' });
      w.push({ cell: 'X7', kind: 's', v: '3 月報價→成本（÷）', st: 'text' }); w.push({ cell: 'Z7', kind: 'n', v: cfg.oldRatio, st: 'dec' });
      w.push({ cell: 'X8', kind: 's', v: '3 月參考倍率', st: 'text' }); w.push({ cell: 'Z8', kind: 'n', v: cfg.oldMult, st: 'dec' });
      const L = [['X10', '匯率（台幣→日圓）', 'Z10', cfg.rate, 'dec'], ['X11', '運費・稅', 'Z11', cfg.ship, 'dec'], ['X12', 'Support（24m／點）', 'Z12', cfg.support, 'num'], ['X13', '設計成本（≦25A／點）', 'Z13', cfg.design, 'num'], ['X14', '彎頭顆數（3/4"以上／組）', 'Z14', cfg.elbow, 'num'], ['X15', '配件每組長度（m）', 'Z15', cfg.unit, 'num']];
      for (const [a, t, b, v, f] of L) { w.push({ cell: a, kind: 's', v: t, st: 'text' }); w.push({ cell: b, kind: 'n', v, st: f }); }
      w.push({ cell: 'Z16', kind: 's', v: '報價倍率', st: 'text' });
    }
    w.push({ cell: 'AA16', kind: 'n', v: cfg.mult, st: 'dec' }); // 網頁填多少就用多少
    // 右邊說明欄（AC16〜）：空的、或是原本那張 Fitting／設計費的小表，就換成整理過的規則
    if (calc.noteArea !== 'other') {
      for (let r = 16; r <= 34; r++) for (const c of ['AC', 'AD', 'AE', 'AF']) w.push({ cell: c + r, kind: 'del' });
      RULES.forEach((t, k) => w.push({ cell: 'AC' + (16 + k), kind: 's', v: t, st: k ? 'text' : 'title' }));
    }
    return w;
  }
  const RULES = [
    '【計算規則】',
    '① 日本成本 ＝ 台灣價格 × 匯率(Z10) × 運費・稅(Z11)',
    '② 報價 ＝ 日本成本 × 報價倍率(AA16)；N 単価 ＝ 報價',
    '③ Pipe：同尺寸・材質・BA/EP/AP，一律無縫；厚度取最常買的；彰京優先→最新',
    '　　沒有的尺寸用相近尺寸（先大一號）；雙套管・異徑管 ＝ 兩支相加',
    '④ Fittings 每組：1/2" 未滿 BA/AP ＝ Union × 4；EP ＝ (Gland＋Nut＋Gasket) × 3',
    '　　3/4" 以上加 90° Elbow × Z14（雙套 ×2）；Y ＝ 長度 ÷ Z15(12m) 進位',
    '⑤ Support：24m 點報價 ＝ Z12（80,000），其他長度按米換算，已有數字照用；成本 ＝ 報價 × 0.7',
    '⑥ 設計：25A 以下 ＝ Z13；以上按 A 數等比（50A × 2、100A × 4）',
    '⑦ 焊接・測試・管理・交通住宿 ＝ 同工程類型的下包報價（多家取最便宜）',
    '⑧ 非不鏽鋼（SGP、HIVP、Nylon…）＝同尺寸 AP 管；mm 尺寸用 1/4" AP',
    '⑨ STICK 閥件：台灣過去報價沒有時，拆成 Ball／Diaphragm Valve＋PRV＋PI 加總（推測，紅底）',
    '⑩ 還是找不到 → 參考 3 月報價：成本 ＝ 単価 ÷ Z7(1.8)，報價 ＝ 成本 × Z8(1.6)',
    '⑪ STICK 閥件先找台灣過去報價（日期新的優先）；全部都沒有 → 紅底「真的沒有」',
    '⑫ 紅底 ＝ 都找不到或推測，請人工確認（原因在 R 欄）',
    '⑬ 每格的出處、比對的儲存格、對照表、判斷基準 → 另一個「出處」Excel'
  ];

  // 問題分類：找不到／推測的原因分大類，同一類問一次就好
  const CATS = { // 12/2 會議後：已解決的規則不再問，只列「全部來源都找不到」的
    A: ['A 非不鏽鋼，AP 管也找不到', '已比照 AP 管、相近尺寸、3 月報價都找不到。請台灣詢價。'],
    B: ['B 尺寸找不到', '單價表、相近尺寸、3 月報價都沒有。請台灣詢價。'],
    C: ['C 異徑管／雙套管寫法看不懂', '描述格式跟一般不同，無法拆成內管＋外管，請人工判斷。'],
    D: ['D 接頭找不到', '管有找到，但接頭在單價表、相近尺寸、3 月報價都沒有。請台灣詢價。'],
    E: ['E STICK 閥件真的沒有', '單價表、3 月報價、台灣過去報價都沒有（EVANS、Aptech、Penetration…）。請台灣詢價。'],
    F: ['F STICK 底下的 Pipe', '3 月報價也沒有，請台灣確認怎麼算。'],
    G: ['G STICK 閥件推測', '台灣過去報價缺零件（例：3/4" Check Valve），用單價表拆零件推算。請台灣確認。'],
    H: ['H 其他', '長度或資料不足，無法計算。']
  };
  function catOf(l) {
    const w = String(l.說明 || '').replace(/^真的沒有（[^）]*）：/, ''), s = String(l.計算表規格 || '');
    if (l.結果 === '推測・待確認') return 'G';
    if (l.結果 !== '找不到') return '';
    if (/EVANS|Aptech|Penetration|沒有對應/.test(w) || /^STICK：單價表找不到/.test(w)) return 'E';
    if (/STICK 的 Pipe/.test(w)) return 'F';
    if (/異徑|雙套/.test(w)) return 'C';
    if (/非 BA\/AP\/EP/.test(w) || (/SGP|HIVP|PFA|NYLON|\bPE\b|FLEX|CRYO|PVC/i.test(s) && !/SUS3/i.test(s))) return 'A';
    if (/已找到/.test(w)) return 'D';
    if (/的管材|的 Union|Gland|Gasket|Elbow/.test(w)) return 'B';
    return 'H';
  }
  const ref = l => l.廠商 == null ? '' : [l.廠商, l.品名規格, l.單價 != null ? l.單價 + ' 元/' + (l.單位 || '') : '', l.採購日期, l.採購單號 ? 'PO ' + l.採購單號 : '', l.單價表列 ? '單價表第 ' + l.單價表列 + ' 列' : (l.下包檔位置 || '')].filter(Boolean).join('｜');

  // 寫法對照表：每一筆都列（找到／找不到／推測），同一種寫法合成一列
  function mapping(log) {
    const m = new Map();
    for (const l of log) {
      if (l.結果 === '略過' || !(/^(Pipe|Fittings)$/.test(l.項目) || /^SUD/i.test(l.項目))) continue;
      const nf = l.結果 === '找不到', guess = l.結果 === '推測・待確認';
      const part = !nf && (l.項目 === 'Fittings' || guess) ? l.說明.replace(/（.*$/, '') : '';
      const key = l.項目 + '|' + l.計算表規格 + '|' + part + '|' + (l.品名規格 || l.說明);
      let e = m.get(key);
      if (!e) {
        const c = catOf(l);
        e = { 狀態: nf ? '找不到' : guess ? '推測' : l.結果 === '相近尺寸' ? '找到（相近尺寸）' : l.結果 === '參考3月報價' ? '參考3月報價' : l.結果 === '台灣過去報價' ? '台灣過去報價' : '找到', 問題分類: c ? CATS[c][0] : '',
          客戶項目: (/^SUD/i.test(l.項目) ? 'STICK 閥件' : l.項目) + (part ? '（' + part + '）' : ''), 客戶寫法: l.計算表規格,
          我方品名: nf ? '（單價表沒有）' : l.品名規格,
          '原因・出處': nf ? l.說明 : judge(l) + '｜' + ref(l), 出現列數: 0, 計算表列: [] };
        m.set(key, e);
      }
      e.出現列數++; if (e.計算表列.length < 6) e.計算表列.push(l.計算表列);
    }
    const ord = { 找不到: 0, 推測: 1, 找到: 2 };
    return [...m.values()].sort((a, b) => ord[a.狀態] - ord[b.狀態] || a.問題分類.localeCompare(b.問題分類) || a.客戶項目.localeCompare(b.客戶項目) || String(a.客戶寫法).localeCompare(String(b.客戶寫法)))
      .map(e => Object.assign(e, { 計算表列: e.計算表列.join('、') + (e.出現列數 > 6 ? '…' : '') }));
  }
  function judge(l) {
    if (l.結果 === '推測・待確認') return l.說明;
    const out = [];
    if (l.項目 === 'Pipe') {
      out.push('尺寸・材質・BA/EP/AP 相同的管（每 M）');
      const r = (l.說明.match(/選 (.*)）$/) || [])[1]; if (r) out.push('選 ' + r);
    } else out.push(l.說明.replace(/（Z14.*）/, '') + '：' + (/Union|Nut|Gasket/.test(l.說明) ? '尺寸・材質相同' : '尺寸・材質・BA/EP 相同'));
    if (/^多/.test(l.結果)) out.push('好幾筆，取' + (String(l.廠商).includes(PREFER) ? PREFER + '的' : '') + '最新 ' + (l.採購日期 || ''));
    return out.join('；');
  }
  // 待確認問題總結：每一類一個問題＋缺哪些
  function questions(log) {
    const g = {};
    for (const l of log) {
      const c = catOf(l); if (!c) continue;
      const e = g[c] || (g[c] = { rs: new Set(), what: new Map(), rows: [] });
      if (!e.rs.has(l.計算表列)) { e.rs.add(l.計算表列); if (e.rows.length < 8) e.rows.push(l.計算表列); } else if (c === 'G') continue;
      const what = c === 'G' ? `${l.計算表規格}` : c === 'A' || c === 'C' || c === 'E' || c === 'F' ? `${l.計算表規格}（${l.項目}）` : String(l.說明).replace(/^單價表找不到 /, '').replace(/（已找到.*$/, '');
      e.what.set(what, (e.what.get(what) || 0) + 1);
    }
    return Object.keys(g).sort().map(c => ({ 分類: CATS[c][0], 要確認的問題: CATS[c][1], 格數: g[c].rs.size,
      '缺什麼／涉及項目': [...g[c].what.entries()].map(([k, n]) => n > 1 ? `${k} ×${n}` : k).join('\n'), 計算表列例: g[c].rows.join('、') + (g[c].rs.size > 8 ? '…' : '') }));
  }
  const CRITERIA = [
    ['客戶寫法怎麼看', '「1/4\"-xxx-SUS316L BA」＝ 尺寸－xxx－材質 表面處理。尺寸看 H 欄、材質 I 欄、表面處理 J 欄，空白才看 E 欄。', '客戶的表就是這樣寫，xxx 是沒用到的欄位。', '「1/4\"-xxx-SUS316L BA」＝ サイズ－xxx－材質 表面処理。H・I・J 列優先、空欄なら E 列。'],
    ['成本和報價怎麼算', '成本＝台灣單價（未稅）× 匯率 5 × 運費稅 1.25；報價＝成本 × 倍率（AA16）。', '材料從台灣買來日本，要換成日圓再加運費和稅；倍率是我們的利潤。', '原価＝台湾単価（税抜）× 為替 5 × 運賃税 1.25；見積＝原価 × 倍率（AA16）。'],
    ['非不鏽鋼材質', 'SGP、HIVP、PFA、Nylon、PE、Flex 等，一律比照同尺寸不鏽鋼 AP 管（和 AP 接頭）的價格。', '台灣沒有買這些材質，用 AP 管的價格報價。', 'SGP・HIVP・Nylon 等は同サイズのステンレス AP 管の単価で見積。'],
    ['相近尺寸', '單價表沒有這個尺寸時，用相近尺寸（先往大一號找，再不行用小一號、大兩號）。', '沒時間逐一詢價，抓相近尺寸的安全數字。', '単価表にないサイズは近いサイズ（まず1サイズ上）で代用。'],
    ['Union 用到哪個尺寸', 'BA/AP 只有 1/2" 未滿（1/4"、3/8"）用 Union × 4；1/2" 以上不算 Union。', '1/2"（4 分）以上是焊接，不用 Union。', 'BA/AP の Union は 1/2" 未満のみ。1/2" 以上は溶接で Union なし。'],
    ['雙套管・異徑管', '內管和外管分開找價格再相加；3/4" 以上的雙套彎頭 ＝ 內管彎頭 × 2。', '雙套管是兩支管一起用，相加比較安全。', '二重管・異径管は内管＋外管の合計。二重エルボ ＝ 内管エルボ × 2。'],
    ['mm 尺寸的非不鏽鋼管', 'Nylon 等 mm 尺寸，用最小的 AP 管（1/4"）報。', '這類管很便宜，用最小 AP 管報一定夠。', 'mm サイズの Nylon 等は最小の AP 管（1/4"）で見積。'],
    ['3M 的點', '3M（Hookup）的配件算 1 組。', '互掛的需求可能不同，抓 1 組比較保險。', '3M（Hookup）の継手は 1 組。'],
    ['單價表都找不到', '參考 3 月報價（RC2026033001A）同項目・同寫法：成本 ＝ 当時単価 ÷ 1.8（Z7），報價 ＝ 成本 × 1.6（Z8）。', '沒時間全部問台灣；3 月報價是 ITI 成本 × 1.8，這次要抓多一點利潤（35% 以上）。', '単価表にない場合は 3 月見積を参照：原価 ＝ 単価 ÷ 1.8、見積 ＝ 原価 × 1.6。'],
    ['客戶寫 Pipe，單價表叫 Tube', 'Tube（英吋）和 Pipe（A 尺寸）都算，單位要是 M。', '同樣是管子，台灣的叫法不同。', 'Tube（インチ）も Pipe（A サイズ）も対象、単位 M。'],
    ['SUS316 和 SUS316L', '視為一樣。', 'Hookup 用的都是 316L，客戶有時省略 L。', '同じとみなす。'],
    ['有縫還是無縫', 'BA/EP 一律選「無縫」。', 'Hookup 管都是無縫。', 'BA/EP は全て「無縫（シームレス）」。'],
    ['厚度（1.0T、1.24T、5S）', '客戶沒寫厚度，選台灣最常買的那種厚度。', '台灣實際最常用的就是標準規格；1/4" 只有 1.0T 一種。', '客先は肉厚を書かないので、台湾で最も多く購入している肉厚。'],
    ['同一品名有好幾筆', '先找彰京，彰京裡取最新日期；彰京沒有才取其他廠商最新的。', '彰京有日本品牌的貨；日期越新價格越準。', '彰京を優先し、その中で最新日付。彰京がなければ他社の最新。'],
    ['配件組數', '配件數以 12m 為一組（Z15），組數 ＝ 長度 ÷ 12 無條件進位：24M ＝ 2 組，3M ＝ 1 組。', '台灣的配件數量是用 12m 抓的，24M 的點要 ×2。', '継手数は 12m で1組（Z15）。組数 ＝ 長さ ÷ 12 切上げ（24M ＝ 2組、3M ＝ 1組）。'],
    ['BA/AP 的接頭', '1/2" 未滿每組 Union × 4。', 'BA/AP 管用 Union（卡套式）接，12m 大約要 4 個。', '1組あたり Union × 4。'],
    ['EP 的接頭', '每組 (Gland＋Nut＋Gasket) × 3 組。', 'EP 是高潔淨管，只能用 VCR（金屬墊片）接，一組要這 3 個零件。', '1点あたり (Gland＋Nut＋Gasket) × 3 組。'],
    ['彎頭', '3/4" 以上每組加 90° Elbow × 彎頭顆數（Z14，預設 6）。', '3/4" 以上現場彎不了要用彎頭；客戶建議 4〜6 顆，先抓 6。1/4"〜1/2" 現場可以彎，不用算。', '3/4" 以上は 90° Elbow × 個数（Z14、初期値 6）。'],
    ['接頭品名沒寫 BA/EP', 'Union、Nut、Gasket 只比尺寸和材質；Gland、Elbow 要比 BA/EP。', '台灣的 Union 等品名常常不寫表面處理。', 'Union・Nut・Gasket はサイズと材質のみ照合。'],
    ['尺寸對錯', '1/4" 不會對到 1-1/4"；有「*」「×」的是異徑件，不用。', '避免抓到別的尺寸或轉接頭。', '1/4" と 1-1/4" は区別、「*」「×」入りは使わない。'],
    ['Support', '24M 的點放 Z12（預設 80,000），其他長度按米換算。', 'Support 的成本算法還沒定，先用接近年初舊報價（77,760）的數字。', '24M の点は Z12（80,000）、他はメートル換算。'],
    ['設計費', '25A 以下每點 Z13（196,000），以上按 A 數等比（50A ×2、100A ×4）。', '設計是我們自己做，依 TK 報價回推出 25A 一單位的價格。', '25A 以下は Z13、それ以上は A 数に比例。'],
    ['焊接・測試・管理・交通住宿', '下包報價就是成本，再乘倍率；只用同工程類型的下包檔，同類型好幾家才取最便宜。', '這幾項是下包（ITI、TK）報的人工；Exhaust、Drains 的點名稱也叫 PIPE 1-1，混用會抓錯。', '下請け見積＝原価、同じ工事種別のファイルのみ使用。'],
    ['STICK 閥件（推測）', '把描述拆成 Ball／Diaphragm Valve、PRV（減壓閥）、PI（壓力錶 1/4"）、Check Valve，各找一筆加總。HIGH PURITY → EP＋VCR，其他 → BA＋SWG。', '客戶只寫閥件組合，沒有零件價；等級對應是推測，所以標紅待確認。', 'Ball／Diaphragm Valve・PRV・PI・Check Valve に分解して合計。HIGH PURITY → EP＋VCR、他 → BA＋SWG（推定）。'],
    ['ST07 是什麼', 'S 欄的 ST07 是 Data Sheet 編號，不是厚度。', '常被誤看成厚度。', 'S 列の ST07 はデータシート番号。'],
    ['紅底', '找不到或推測的格子才上紅底（原本表格已有黃色，看不出來），原因寫在 R 欄。', '數字一律不上色，只標要人工確認的。', '未検出・推定のみ黄色、理由は R 列。']
  ].map(([q, r, why, ja], k) => ({ 編號: k + 1, 問題: q, 規則: r, 為什麼: why, '規則（日本語）': ja }));

  // 出處檔
  function sourceBook(XLSX, log, gaps) {
    const cmpCells = l => l.比對儲存格 || (/^(Pipe|Fittings)$/.test(l.項目) ? `E${l.計算表列}、H${l.計算表列}、I${l.計算表列}、J${l.計算表列}` : l.說明 === '下包報價' ? `A${l.計算表列}、D${l.計算表列}` : `H${l.計算表列}、K${l.計算表列}`);
    const st = l => l.結果 === '找不到' ? (/^真的沒有/.test(l.說明 || '') ? '真的沒有' : '找不到') : l.結果 === '推測・待確認' ? '推測' : l.結果 === '相近尺寸' ? '找到（相近尺寸）' : l.結果 === '參考3月報價' ? '參考3月報價' : l.結果 === '台灣過去報價' ? '台灣過去報價' : l.結果 === '比照類似品項' ? '比照類似品項' : '找到';
    const row = l => ({ 列: l.計算表列, POU: l.POU, 項目: l.項目, 規格: l.計算表規格, 比對儲存格: cmpCells(l), 狀態: st(l), 問題分類: catOf(l) ? CATS[catOf(l)][0] : '', 說明: l.說明, '出處（單價表）': ref(l), 其他候選: l.其他候選 || '' });
    const wb = XLSX.utils.book_new();
    const add = (rows, name, cols, wrap) => {
      const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{ 說明: '沒有資料' }]);
      ws['!cols'] = cols.map(w => ({ wch: w }));
      ws['!autofilter'] = { ref: ws['!ref'] };
      XLSX.utils.book_append_sheet(wb, ws, name);
    };
    const qs = questions(log); if (qs.length) add(qs, '待確認問題總結', [26, 60, 8, 70, 30]); // 全部都解決了就不產生這頁
    add(mapping(log), '寫法對照表', [8, 26, 22, 30, 40, 70, 8, 26]);
    add(CRITERIA, '判斷基準', [6, 24, 60, 50, 50]);
    add(log.filter(l => l.結果 !== '略過').sort((a, b) => a.計算表列 - b.計算表列).map(row), '全部出處', [7, 12, 22, 28, 16, 8, 24, 40, 80, 60]);
    if (gaps && gaps.length) add(gaps.map(g => ({ 廠商: g.廠商, 品名: g.品名, 最低價: g.最低, 最高價: g.最高, 這次用的: g.用了, 差: Math.round((g.最高 / g.最低 - 1) * 100) + '%' })), '價格差異', [10, 50, 10, 10, 10, 8]);
    return XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  }

  root.QuoteEngine = { DEFAULTS, checks, systemOf, vendorSystem, sourceBook, loadPriceTable, readCalc, readVendor, plan, writeBack, settingsWrites, fmtDate, readOldQuote, readTwQuotes };
  if (typeof module !== 'undefined') module.exports = root.QuoteEngine;
})(typeof window !== 'undefined' ? window : globalThis);
