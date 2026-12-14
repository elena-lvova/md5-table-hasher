(function () {
  'use strict';

  // ---- Состояние только в памяти вкладки ----
  let state = { wb: null, fileBase: '', rows: [], headers: [], cols: [], result: null };

  const $ = (id) => document.getElementById(id);
  const TYPES = [
    ['phone', 'Телефон'], ['email', 'Email'], ['fio', 'ФИО / имя'], ['date', 'Дата'],
    ['digits', 'Только цифры (ИНН, СНИЛС)'], ['text', 'Текст'], ['raw', 'Без изменений']
  ];
  const ACTIONS = [['hash', 'Хэшировать'], ['keep', 'Оставить как есть'], ['drop', 'Исключить из хэш-файла']];

  // ---------- Нормализация ----------
  const LAT2CYR = { a: 'а', e: 'е', o: 'о', p: 'р', c: 'с', x: 'х', y: 'у', k: 'к', m: 'м', t: 'т', h: 'н', b: 'в',
    A: 'А', E: 'Е', O: 'О', P: 'Р', C: 'С', X: 'Х', Y: 'У', K: 'К', M: 'М', T: 'Т', H: 'Н', B: 'В' };

  function base(v) {
    let s = String(v);
    s = s.normalize('NFC');
    s = s.replace(/[\u200B-\u200D\u2060\uFEFF\u00AD]/g, '');
    s = s.replace(/[\u00A0\u2007\u202F\u2000-\u200A\t\r\n]+/g, ' ');
    s = s.replace(/ё/g, 'е').replace(/Ё/g, 'Е');
    s = s.replace(/[\u2010-\u2015\u2212]/g, '-');
    s = s.replace(/[«»„“”]/g, '"').replace(/[‘’`]/g, "'");
    s = s.replace(/ {2,}/g, ' ').trim();
    return s;
  }

  function applyCase(s, mode) {
    if (mode === 'lower') return s.toLowerCase();
    if (mode === 'upper') return s.toUpperCase();
    if (mode === 'title') return s.toLowerCase().replace(/(^|[\s\-'])(\p{L})/gu, (m, a, b) => a + b.toUpperCase());
    return s;
  }

  function splitMulti(s) {
    return s.split(/[;,\/\n|]+/).map((x) => x.trim()).filter(Boolean);
  }

  function normPhoneOne(s, fmt) {
    s = s.replace(/(доб\.?|добавочный|ext\.?|вн\.?)\s*\d+.*$/i, '');
    let d = s.replace(/\D/g, '');
    if (!d) return { v: '', ok: true };
    if (d.length === 11 && d[0] === '8') d = '7' + d.slice(1);
    else if (d.length === 10 && d[0] === '9') d = '7' + d;
    const ok = d.length === 11 && d[0] === '7';
    if (!ok) return { v: d, ok: false };
    let out = d;
    if (fmt === '+7') out = '+' + d;
    else if (fmt === '8') out = '8' + d.slice(1);
    else if (fmt === '10') out = d.slice(1);
    return { v: out, ok: true };
  }

  function normPhone(v, o) {
    const s = base(v);
    if (!s) return { v: '', ok: true };
    // разделяем только по явным разделителям, чтобы «+7 (916) 123-45-67» не дробился
    const parts = s.split(/[;,\/\n|]+/).map((x) => x.trim()).filter(Boolean);
    const res = parts.map((p) => normPhoneOne(p, o.phone)).filter((r) => r.v);
    if (!res.length) return { v: '', ok: false };
    if (o.multi === 'first' || res.length === 1) return { v: res[0].v, ok: res[0].ok, multi: res.length > 1 };
    return { v: res.map((r) => r.v).join(';'), ok: res.every((r) => r.ok), multi: true };
  }

  const EMAIL_RE = /^[^@\s]+@[^@\s]+\.[^@\s]{2,}$/;
  function normEmail(v, o) {
    let s = base(v).toLowerCase().replace(/^mailto:/, '').replace(/[<>]/g, '');
    if (!s) return { v: '', ok: true };
    let parts = s.split(/[;,\s]+/).map((x) => x.replace(/^[."']+|[."']+$/g, '')).filter(Boolean);
    if (!parts.length) return { v: '', ok: false };
    if (o.multi === 'first') parts = [parts[0]];
    return { v: parts.join(';'), ok: parts.every((p) => EMAIL_RE.test(p)), multi: s.split(/[;,\s]+/).filter(Boolean).length > 1 };
  }

  function normFio(v, o) {
    let s = base(v);
    if (!s) return { v: '', ok: true };
    s = s.replace(/[^\p{L}\s\-']/gu, ' ');
    s = s.split(' ').map((w) => (/[а-яА-Я]/.test(w) ? w.replace(/[aeopcxykmthbAEOPCXYKMTHB]/g, (c) => LAT2CYR[c]) : w)).join(' ');
    s = s.replace(/\s*-\s*/g, '-').replace(/\s{2,}/g, ' ').trim();
    s = applyCase(s, o.caseMode);
    return { v: s, ok: /\p{L}/u.test(s) };
  }

  function pad(n) { return String(n).padStart(2, '0'); }
  function fmtDate(y, m, d, fmt) { return fmt === 'ru' ? `${pad(d)}.${pad(m)}.${y}` : `${y}-${pad(m)}-${pad(d)}`; }
  function validYMD(y, m, d) {
    if (!(y > 1900 && y < 2200 && m >= 1 && m <= 12 && d >= 1)) return false;
    return d <= new Date(Date.UTC(y, m, 0)).getUTCDate();
  }
  function normDate(v, o) {
    if (v && typeof v === 'object' && v.__date) {
      const { y, m, d } = v.__date;
      return { v: fmtDate(y, m, d, o.date), ok: validYMD(y, m, d) };
    }
    if (typeof v === 'number' && v > 0 && v < 80000) {
      const p = XLSX.SSF.parse_date_code(v);
      if (p) return { v: fmtDate(p.y, p.m, p.d, o.date), ok: validYMD(p.y, p.m, p.d) };
    }
    const s = base(v).replace(/\s*г\.?$/i, '');
    if (!s) return { v: '', ok: true };
    let m, y, mo, d;
    if ((m = s.match(/^(\d{4})[-.\/](\d{1,2})[-.\/](\d{1,2})/))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
    else if ((m = s.match(/^(\d{1,2})[-.\/](\d{1,2})[-.\/](\d{2,4})/))) {
      d = +m[1]; mo = +m[2]; y = +m[3];
      if (m[3].length === 2) { const cy = new Date().getFullYear() % 100; y += y > cy ? 1900 : 2000; }
    }
    if (y && validYMD(y, mo, d)) return { v: fmtDate(y, mo, d, o.date), ok: true };
    return { v: s, ok: false };
  }

  function normDigits(v) {
    const s = base(v);
    if (!s) return { v: '', ok: true };
    const d = s.replace(/\D/g, '');
    return { v: d, ok: d.length > 0 };
  }

  function normText(v, o) {
    const s = base(v);
    return { v: applyCase(s, o.caseMode), ok: true };
  }

  function rawStr(v) {
    if (v && typeof v === 'object' && v.__date) { const { y, m, d } = v.__date; return fmtDate(y, m, d, 'ru'); }
    return v == null ? '' : String(v);
  }

  function normalize(type, v, o) {
    if (v === '' || v == null) return { v: '', ok: true };
    switch (type) {
      case 'phone': return normPhone(rawStr(v), o);
      case 'email': return normEmail(rawStr(v), o);
      case 'fio': return normFio(rawStr(v), o);
      case 'date': return normDate(v, o);
      case 'digits': return normDigits(rawStr(v));
      case 'text': return normText(rawStr(v), o);
      default: return { v: rawStr(v), ok: true };
    }
  }

  // ---------- Определение типа столбца ----------
  function detectType(header, samples) {
    const h = String(header || '').toLowerCase().replace(/ё/g, 'е');
    if (/(e-?mail|почт|емейл|имейл|мейл)/.test(h)) return 'email';
    if (/(тел|phone|моб|mobile|сотов|whatsapp|ватсап)/.test(h)) return 'phone';
    if (/(дата|рожд|date|birth|dob|д\.р)/.test(h)) return 'date';
    if (/(инн|снилс|огрн|кпп|паспорт|полис|inn|snils)/.test(h)) return 'digits';
    if (/^(id|№|n|no|#)$|^ид$|(^|\s)(код|номер)(\s|$)/.test(h)) return 'raw';
    if (/(фио|ф\.и\.о|фамил|имя|отчеств|name|surname|сотрудник|врач|клиент|пациент)/.test(h)) return 'fio';
    const s = samples.filter((x) => x !== '' && x != null).slice(0, 50);
    if (!s.length) return 'text';
    const share = (fn) => s.filter(fn).length / s.length;
    if (share((x) => /@/.test(String(x))) > 0.6) return 'email';
    if (share((x) => x && typeof x === 'object' && x.__date) > 0.6) return 'date';
    if (share((x) => { const d = String(x).replace(/\D/g, ''); return /^[\d\s()+\-.]+$/.test(String(x)) && (d.length === 10 || d.length === 11); }) > 0.6) return 'phone';
    return 'text';
  }
  const defaultAction = (t) => (t === 'raw' || t === 'text' ? 'keep' : 'hash');

  // ---------- Чтение файла ----------
  function readSheet(ws) {
    if (!ws || !ws['!ref']) return [];
    const r = XLSX.utils.decode_range(ws['!ref']);
    const out = [];
    for (let R = r.s.r; R <= r.e.r; R++) {
      const row = [];
      let any = false;
      for (let C = r.s.c; C <= r.e.c; C++) {
        const cell = ws[XLSX.utils.encode_cell({ r: R, c: C })];
        let v = '';
        if (cell && cell.v != null) {
          if (cell.t === 'n' && cell.z && XLSX.SSF.is_date(cell.z)) {
            const p = XLSX.SSF.parse_date_code(cell.v);
            v = p ? { __date: { y: p.y, m: p.m, d: p.d } } : cell.v;
          } else if (cell.t === 'd' && cell.v instanceof Date) {
            const dt = cell.v; v = { __date: { y: dt.getFullYear(), m: dt.getMonth() + 1, d: dt.getDate() } };
          } else if (cell.t === 'e') {
            v = '';
          } else if (cell.t === 'b') {
            v = cell.v ? 'ИСТИНА' : 'ЛОЖЬ';
          } else {
            v = cell.v;
          }
        }
        if (v !== '' && !(typeof v === 'string' && v.trim() === '')) any = true;
        row.push(v);
      }
      if (any) out.push(row);
    }
    return out;
  }

  function loadFile(file) {
    if (!file) return;
    toast('Читаю файл…');
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const isCsv = /\.csv$/i.test(file.name);
        let wb;
        if (isCsv) {
          let text = new TextDecoder('utf-8').decode(data);
          if (text.includes('\uFFFD')) text = new TextDecoder('windows-1251').decode(data);
          wb = XLSX.read(text, { type: 'string', raw: true, cellNF: true });
        } else {
          wb = XLSX.read(data, { type: 'array', cellNF: true, cellDates: false });
        }
        state.wb = wb;
        state.fileBase = file.name.replace(/\.[^.]+$/, '');
        $('fileName').textContent = file.name;
        const sel = $('sheet');
        sel.innerHTML = '';
        wb.SheetNames.forEach((n, i) => { const op = document.createElement('option'); op.value = i; op.textContent = n; sel.appendChild(op); });
        $('sheetWrap').hidden = wb.SheetNames.length < 2;
        $('fileRow').hidden = false;
        $('drop').hidden = true;
        prepareSheet();
        hideToast();
      } catch (err) {
        console.error(err);
        toast('Не удалось прочитать файл. Проверьте, что это Excel или CSV.', 4000);
      }
    };
    reader.onerror = () => toast('Не удалось прочитать файл.', 4000);
    reader.readAsArrayBuffer(file);
  }

  function prepareSheet() {
    const ws = state.wb.Sheets[state.wb.SheetNames[+$('sheet').value || 0]];
    const all = readSheet(ws);
    const hasHeader = $('hasHeader').checked;
    const width = all.reduce((m, r) => Math.max(m, r.length), 0);
    let headers = [];
    let rows = all;
    if (hasHeader && all.length) {
      headers = all[0].map((h, i) => (rawStr(h).trim() || `Столбец ${i + 1}`));
      rows = all.slice(1);
    }
    for (let i = headers.length; i < width; i++) headers.push(`Столбец ${i + 1}`);
    // уникальные имена
    const seen = {};
    headers = headers.map((h) => { if (seen[h]) { seen[h]++; return `${h} (${seen[h]})`; } seen[h] = 1; return h; });
    rows = rows.map((r) => { const x = r.slice(); while (x.length < width) x.push(''); return x; });
    state.headers = headers;
    state.rows = rows;
    state.cols = headers.map((h, i) => {
      const samples = rows.slice(0, 200).map((r) => r[i]);
      const t = detectType(h, samples);
      const example = samples.find((x) => x !== '' && x != null);
      return { name: h, type: t, action: defaultAction(t), example: example == null ? '' : rawStr(example) };
    });
    $('fileMeta').textContent = `${rows.length.toLocaleString('ru-RU')} строк · ${headers.length} столбцов`;
    renderCols();
    $('step2').hidden = rows.length === 0;
    $('step3').hidden = true;
    state.result = null;
    if (!rows.length) toast('На листе нет данных.', 3000);
  }

  function opts(list, cur) {
    return list.map(([v, l]) => `<option value="${v}"${v === cur ? ' selected' : ''}>${l}</option>`).join('');
  }
  function esc(s) { return String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }

  function renderCols() {
    const tb = $('colsTable').querySelector('tbody');
    tb.innerHTML = state.cols.map((c, i) => `
      <tr data-i="${i}" class="${c.action === 'drop' ? 'excluded' : ''}">
        <td>${esc(c.name)}</td>
        <td class="ex" title="${esc(c.example)}">${esc(c.example) || '—'}</td>
        <td><select data-k="type" aria-label="Тип: ${esc(c.name)}">${opts(TYPES, c.type)}</select></td>
        <td><select data-k="action" aria-label="Действие: ${esc(c.name)}">${opts(ACTIONS, c.action)}</select></td>
      </tr>`).join('');
  }

  $('colsTable').addEventListener('change', (e) => {
    const sel = e.target.closest('select'); if (!sel) return;
    const tr = sel.closest('tr'); const c = state.cols[+tr.dataset.i];
    c[sel.dataset.k] = sel.value;
    tr.classList.toggle('excluded', c.action === 'drop');
  });

  // ---------- Обработка ----------
  function getOpts() {
    return { caseMode: $('optCase').value, phone: $('optPhone').value, date: $('optDate').value,
      multi: $('optMulti').value, prefix: $('optPrefix').value.trim(), hex: $('optHex').value };
  }

  function run() {
    const o = getOpts();
    const cols = state.cols;
    const btn = $('run'); btn.disabled = true; btn.textContent = 'Обрабатываю…';
    setTimeout(() => {
      try {
        const n = state.rows.length;
        const idW = Math.max(1, String(n).length);
        const norm = [], hashed = [], bad = [], issuesNote = [];
        const colStat = cols.map(() => ({ filled: 0, bad: 0, multi: 0 }));
        const anyIssue = { v: false };
        for (let r = 0; r < n; r++) {
          const src = state.rows[r];
          const id = o.prefix ? o.prefix + String(r + 1).padStart(idW, '0') : r + 1;
          const nr = [id], hr = [id], br = [];
          const notes = [];
          for (let c = 0; c < cols.length; c++) {
            const col = cols[c];
            const res = normalize(col.type, src[c], o);
            if (res.v !== '') colStat[c].filled++;
            if (!res.ok) { colStat[c].bad++; notes.push(`${col.name}: проверьте значение`); br.push(c); }
            if (res.multi) colStat[c].multi++;
            nr.push(res.v);
            if (col.action === 'hash') {
              let h = res.v === '' ? '' : md5(res.v);
              if (o.hex === 'upper') h = h.toUpperCase();
              hr.push(h);
            } else if (col.action === 'keep') hr.push(res.v);
          }
          if (notes.length) anyIssue.v = true;
          nr.push(notes.join('; '));
          norm.push(nr); hashed.push(hr); bad.push(br);
        }
        const normHeaders = ['id', ...cols.map((c) => c.name), 'Проверка'];
        const hashHeaders = ['id'];
        cols.forEach((c) => { if (c.action === 'hash') hashHeaders.push(c.name + '_md5'); else if (c.action === 'keep') hashHeaders.push(c.name); });
        if (!anyIssue.v) { normHeaders.pop(); norm.forEach((r) => r.pop()); }
        state.result = { normHeaders, norm, hashHeaders, hashed, bad, colStat, o };
        renderResult();
      } catch (err) {
        console.error(err);
        toast('Ошибка при обработке: ' + err.message, 5000);
      } finally {
        btn.disabled = false; btn.textContent = 'Нормализовать и захэшировать';
      }
    }, 30);
  }

  let curTab = 'hashed';
  function renderResult() {
    const R = state.result; const cols = state.cols;
    const hashedCount = cols.filter((c) => c.action === 'hash').length;
    const totalBad = R.colStat.reduce((s, x) => s + x.bad, 0);
    const rowsBad = R.bad.filter((b) => b.length).length;
    $('stats').innerHTML = [
      [R.norm.length.toLocaleString('ru-RU'), 'строк, id присвоены'],
      [hashedCount, 'столбцов захэшировано'],
      [cols.filter((c) => c.action === 'keep').length, 'оставлено без хэша'],
      [rowsBad.toLocaleString('ru-RU'), 'строк требуют проверки']
    ].map(([v, l]) => `<div class="stat"><div class="v">${v}</div><div class="l">${l}</div></div>`).join('');

    const items = [];
    cols.forEach((c, i) => {
      const s = R.colStat[i];
      if (s.bad) items.push(`<li><b>${esc(c.name)}</b>: ${plural(s.bad,'значение не похоже','значения не похожи','значений не похожи')} на ${typeLabel(c.type)} — такие строки отмечены в столбце «Проверка».</li>`);
      if (s.multi) items.push(`<li><b>${esc(c.name)}</b>: в ${plural(s.multi,'ячейке','ячейках','ячейках')} несколько значений — ${R.o.multi === 'first' ? 'оставлено первое' : 'объединены через «;»'}.</li>`);
    });
    $('issues').hidden = !items.length;
    $('issues').innerHTML = items.length ? `Обратите внимание:<ul>${items.join('')}</ul>` : '';
    $('step3').hidden = false;
    renderPreview();
    $('step3').scrollIntoView({ behavior: 'smooth', block: 'start' });
    if (!totalBad) toast('Готово. Можно скачивать файлы.', 2500);
  }

  function plural(n, one, few, many) {
    const a = n % 10, b = n % 100;
    const w = a === 1 && b !== 11 ? one : (a >= 2 && a <= 4 && (b < 12 || b > 14) ? few : many);
    return n.toLocaleString('ru-RU') + ' ' + w;
  }
  function typeLabel(t) {
    return { phone: 'телефон', email: 'email', fio: 'ФИО', date: 'дату', digits: 'числовой код', text: 'текст', raw: 'значение' }[t];
  }

  function renderPreview() {
    const R = state.result; if (!R) return;
    const LIMIT = 50;
    const isH = curTab === 'hashed';
    const heads = isH ? R.hashHeaders : R.normHeaders;
    const body = (isH ? R.hashed : R.norm).slice(0, LIMIT);
    // карта: индекс столбца в выводе → индекс исходного столбца
    const map = [null];
    state.cols.forEach((c, i) => { if (!isH || c.action !== 'drop') map.push(i); });
    let html = '<thead><tr>' + heads.map((h) => `<th>${esc(h)}</th>`).join('') + '</tr></thead><tbody>';
    body.forEach((row, r) => {
      html += '<tr>' + row.map((v, j) => {
        const src = map[j];
        const isBad = src != null && R.bad[r].includes(src);
        const cls = v === '' ? 'empty' : (isBad ? 'bad' : '');
        return `<td class="${cls}">${v === '' ? '—' : esc(v)}</td>`;
      }).join('') + '</tr>';
    });
    $('preview').innerHTML = html + '</tbody>';
    const total = R.norm.length;
    $('previewNote').textContent = total > LIMIT ? `Показаны первые ${LIMIT} из ${total.toLocaleString('ru-RU')} строк` : `Все ${total.toLocaleString('ru-RU')} строк`;
  }

  document.querySelectorAll('.tab').forEach((t) => t.addEventListener('click', () => {
    curTab = t.dataset.tab;
    document.querySelectorAll('.tab').forEach((x) => { const a = x === t; x.classList.toggle('active', a); x.setAttribute('aria-selected', a); });
    renderPreview();
  }));

  // ---------- Выгрузка ----------
  function buildSheet(headers, rows) {
    const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    // все значения, кроме числового id, — текст, чтобы Excel не «съел» ведущие нули и длинные номера
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let R = 1; R <= range.e.r; R++) {
      for (let C = 1; C <= range.e.c; C++) {
        const a = XLSX.utils.encode_cell({ r: R, c: C });
        if (ws[a]) { ws[a].t = 's'; ws[a].v = String(ws[a].v); }
      }
    }
    ws['!cols'] = headers.map((h, i) => {
      let w = String(h).length;
      for (let r = 0; r < Math.min(rows.length, 300); r++) w = Math.max(w, String(rows[r][i] ?? '').length);
      return { wch: Math.min(60, Math.max(6, w + 2)) };
    });
    ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: 0, c: headers.length - 1 } }) };
    return ws;
  }

  function download(kind) {
    const R = state.result; if (!R) return;
    const wb = XLSX.utils.book_new();
    const isH = kind === 'hashed';
    XLSX.utils.book_append_sheet(wb, buildSheet(isH ? R.hashHeaders : R.normHeaders, isH ? R.hashed : R.norm), isH ? 'MD5' : 'Нормализовано');
    const name = `${state.fileBase}_${isH ? 'md5' : 'normalized'}.xlsx`;
    try {
      const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
      const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url; a.download = name; a.rel = 'noopener';
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 4000);
      toast(`Файл «${name}» сохранён на ваш компьютер.`, 3000);
    } catch (err) {
      console.error(err);
      toast('Не удалось сформировать файл: ' + err.message, 5000);
    }
  }
  $('dlHashed').addEventListener('click', () => download('hashed'));
  $('dlNorm').addEventListener('click', () => download('norm'));

  // ---------- Интерфейс ----------
  let toastT;
  function toast(msg, ms) {
    const t = $('toast'); t.textContent = msg; t.hidden = false;
    clearTimeout(toastT); if (ms) toastT = setTimeout(hideToast, ms);
  }
  function hideToast() { $('toast').hidden = true; }

  function clearAll() {
    state = { wb: null, fileBase: '', rows: [], headers: [], cols: [], result: null };
    $('file').value = '';
    $('preview').innerHTML = ''; $('colsTable').querySelector('tbody').innerHTML = '';
    $('fileRow').hidden = true; $('drop').hidden = false; $('step2').hidden = true; $('step3').hidden = true;
    toast('Данные удалены из памяти страницы.', 2500);
  }

  const drop = $('drop');
  $('file').addEventListener('change', (e) => loadFile(e.target.files[0]));
  drop.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); $('file').click(); } });
  ['dragenter', 'dragover'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
  drop.addEventListener('drop', (e) => loadFile(e.dataTransfer.files[0]));
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => e.preventDefault());
  $('sheet').addEventListener('change', prepareSheet);
  $('hasHeader').addEventListener('change', () => state.wb && prepareSheet());
  $('clear').addEventListener('click', clearAll);
  $('run').addEventListener('click', run);
  ['optCase', 'optPhone', 'optDate', 'optMulti', 'optPrefix', 'optHex'].forEach((id) =>
    $(id).addEventListener('change', () => { if (state.result) run(); }));

  // для проверки
  window.__hasher = { normalize, base, md5: (s) => md5(s) };
})();
