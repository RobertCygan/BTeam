/* Vannmålerstand — avlesning av vannmålere (Bolig Team Steigen). */
(function () {
  'use strict';

  /* ---------- Kolonner ----------
   * Excel-filen har faste kolonner A–T (se COLUMNS). Ved import finnes kolonnene ut fra overskriften
   * (også de eldre navnene), ellers brukes plasseringen. Ved eksport skrives de i samme rekkefølge,
   * med «Merknad» til slutt.
   */
  const FIELDS = [
    { key: 'avt',     header: 'Avtalenr.',       headers: ['avtalenr.', 'avtalenr', 'avtlnr'],             label: 'Avtalenr.',       kind: 'int',     width: 9 },
    { key: 'punkt',   header: 'Punktnr.',        headers: ['punktnr.', 'punktnr'],                         label: 'Punktnr.',        kind: 'int',     width: 9 },
    { key: 'gnr',     header: 'Gnr',             headers: ['gnr'],                                         label: 'Gnr',             kind: 'int',     width: 6 },
    { key: 'bnr',     header: 'Bnr',             headers: ['bnr'],                                         label: 'Bnr',             kind: 'int',     width: 6 },
    { key: 'fnr',     header: 'Fnr',             headers: ['fnr'],                                         label: 'Fnr',             kind: 'int',     width: 6 },
    { key: 'snr',     header: 'Snr',             headers: ['snr'],                                         label: 'Snr',             kind: 'int',     width: 6 },
    { key: 'key',     header: 'G/B/F/S',         headers: ['g/b/f/s', 'key'],                              label: 'Gnr/Bnr/Fnr/Snr', kind: 'text',    width: 12 },
    { key: 'adr',     header: 'Måleradresse',    headers: ['måleradresse'],                                label: 'Måleradresse',    kind: 'text',    width: 20 },
    { key: 'hus',     header: 'Hus Nr.',         headers: ['husnr.', 'husnr'],                             label: 'Husnr.',          kind: 'int',     width: 8 },
    { key: 'vann',    header: 'vann%',           headers: ['vann%'],                                       label: 'Vann %',          kind: 'int',     width: 7 },
    { key: 'avlop',   header: '% avløp',         headers: ['%avløp', 'avløp%'],                            label: 'Avløp %',         kind: 'int',     width: 8 },
    { key: 'eier',    header: 'Eier navn',       headers: ['eiernavn', 'eier'],                            label: 'Eier',            kind: 'text',    width: 28 },
    { key: 'mobil',   header: 'Mobil.nr.',       headers: ['mobil.nr.', 'mobilnr.', 'mobilnr', 'mobil'],   label: 'Mobilnr.',        kind: 'phone',   width: 14 },
    { key: 'kilde',   header: 'Kilde.',          headers: ['kilde.', 'kilde'],                             label: 'Kilde',           kind: 'text',    width: 9 },
    { key: 'forbruk', header: 'Forrige forbruk', headers: ['forrigeforbruk', 'sist.forbruk'],              label: 'Forrige forbruk', kind: 'reading', width: 14 },
    { key: 'sist',    header: 'Forrige stand',   headers: ['forrigestand', 'sist.avles.stand'],            label: 'Forrige stand',   kind: 'reading', width: 13 },
    { key: 'ny',      header: 'Ny stand',        headers: ['nystand', 'ny.avles.stand2', 'ny.avles.stand'], label: 'Ny stand',       kind: 'reading', width: 11 },
    { key: 'saldo',   header: 'Saldo',           headers: ['saldo'],                                       label: 'Saldo',           kind: 'reading', width: 11 },
  ];
  const FIELD = Object.fromEntries(FIELDS.map((f) => [f.key, f]));
  // Kolonner som ikke er vanlige felt: beregnet forbruk, dato for avlesning og merknad.
  const SPECIAL_COLS = {
    nytt:    { header: 'Nytt forbruk', headers: ['nyttforbruk'],              width: 12 },
    avlest:  { header: 'Avlest',       headers: ['avlest', 'avlestdato'],     width: 12 },
    merknad: { header: 'Merknad',      headers: ['merknad'],                  width: 30 },
  };
  // Rekkefølgen i Excel-filen (A–T) + Merknad.
  const COLUMNS = ['avt', 'punkt', 'gnr', 'bnr', 'fnr', 'snr', 'key', 'adr', 'hus', 'vann', 'avlop', 'eier',
    'mobil', 'kilde', 'forbruk', 'sist', 'ny', 'nytt', 'saldo', 'avlest', 'merknad'];
  const colSpec = (k) => FIELD[k] || SPECIAL_COLS[k];
  const MATR = ['gnr', 'bnr', 'fnr', 'snr'];

  const SHOW_OPTIONS = [
    { id: 'eier',  label: 'Eier' },
    { id: 'adr',   label: 'Adresse' },
    { id: 'key',   label: 'Gnr/Bnr/Fnr/Snr' },
    { id: 'avt',   label: 'Avtalenr.' },
    { id: 'punkt', label: 'Punktnr.' },
  ];
  const DEFAULT_SHOW = ['eier', 'adr', 'key', 'avt', 'punkt'];

  // «Søk i»: hvor søket leter. Tallfeltene søkes nøyaktig.
  const SEARCH_IN = [
    { id: 'alle',  label: 'Alle felt' },
    { id: 'eier',  label: 'Eier (navn)' },
    { id: 'mobil', label: 'Mobilnr.' },
    { id: 'avt',   label: 'Avtalenr.' },
    { id: 'gnr',   label: 'Gnr' },
    { id: 'bnr',   label: 'Bnr' },
    { id: 'fnr',   label: 'Fnr' },
    { id: 'snr',   label: 'Snr' },
    { id: 'key',   label: 'Gnr/Bnr/Fnr/Snr' },
    { id: 'adr',   label: 'Adresse' },
    { id: 'punkt', label: 'Punktnr.' },
  ];
  const NUM_SCOPES = ['avt', 'punkt', 'gnr', 'bnr', 'fnr', 'snr'];
  const NUM_IN_ALL = ['avt', 'punkt', 'gnr', 'bnr', 'hus'];
  const TEXT_IN_ALL = ['eier', 'adr', 'key', 'merknad'];

  const STATUS = {
    missing: { label: 'Uavlest',           hint: 'ny målerstand er ikke registrert ennå' },
    done:    { label: 'Avlest',            hint: 'ny målerstand er registrert' },
  };
  const WARN = {
    lavere:  { label: 'Negativt forbruk',   hint: 'ny stand er lavere enn forrige stand' },
    hoy:     { label: 'Høyt forbruk',       hint: 'forbruket er mer enn tre ganger forrige forbruk' },
    uendret: { label: 'Uendret',            hint: 'ny stand er lik forrige stand (null forbruk)' },
  };

  const SORTS = ['file', 'eier', 'avt', 'gbnr', 'adr', 'missing'];
  const STORE_KEY = 'vannapp.data.v2';
  const OLD_STORE_KEY = 'vannapp.data.v1'; // kryptert lagring fra versjonen med innlogging
  const PREF = 'vannapp.';

  /* ---------- Tilstand ---------- */

  const state = {
    meta: {},
    records: [],
    nextUid: 1,
    show: loadPref('show', DEFAULT_SHOW).filter((id) => SHOW_OPTIONS.some((o) => o.id === id)),
    sort: loadPref('sort', 'file'),
    scope: loadPref('scope', 'alle'),
    hideDone: loadPref('hideDone', false),
    view: loadPref('view', 'alle') === 'vei' ? 'vei' : 'alle',
    street: null,
    filters: new Set(),
    query: '',
    matcher: null,
    openId: null,
    editingUid: null,   // kort der en lagret avlesning endres
    confirm: null,      // { uid, value } — advarsel som må bekreftes
    flash: new Set(),
    undo: [],
    hasStore: false,
  };
  if (!state.show.length) state.show = DEFAULT_SHOW.slice();
  if (!SORTS.includes(state.sort)) state.sort = 'file';
  if (!SEARCH_IN.some((s) => s.id === state.scope)) state.scope = 'alle';

  let EMBEDDED = null;

  const $ = (id) => document.getElementById(id);
  const els = {
    subtitle: $('subtitle'), source: $('source'),
    fileInput: $('fileInput'), importBtn: $('importBtn'), exportBtn: $('exportBtn'),
    moreBtn: $('moreBtn'), moreMenu: $('moreMenu'), resetCmd: $('resetCmd'),
    search: $('search'), scope: $('scope'), searchHint: $('searchHint'), searchClear: $('searchClear'),
    showBtn: $('showBtn'), showValue: $('showValue'), showMenu: $('showMenu'),
    sort: $('sort'), hideDone: $('hideDone'), count: $('count'),
    overview: $('overview'), panel: $('panel'), viewAlle: $('viewAlle'), viewVei: $('viewVei'),
    crumbs: $('crumbs'), addBtn: $('addBtn'),
    grid: $('grid'), empty: $('empty'), emptyText: $('emptyText'), clearSearch: $('clearSearch'),
    loader: $('loader'), loaderTitle: $('loaderTitle'), loaderText: $('loaderText'), pickBtn: $('pickBtn'),
    toolbar: $('toolbar'), toast: $('toast'),
    editor: $('editor'), editorForm: $('editorForm'), editorTitle: $('editorTitle'), editorSub: $('editorSub'),
    editorBody: $('editorBody'), clearBtn: $('clearBtn'), deleteBtn: $('deleteBtn'), cancelBtn: $('cancelBtn'),
    editorClose: $('editorClose'), saveBtn: $('saveBtn'),
  };

  function loadPref(key, fallback) {
    try {
      const raw = localStorage.getItem(PREF + key);
      return raw == null ? fallback : JSON.parse(raw);
    } catch (e) { return fallback; }
  }
  function savePref(key, value) {
    try { localStorage.setItem(PREF + key, JSON.stringify(value)); } catch (e) { /* ingen lagring */ }
  }

  /* ---------- Formatering ---------- */

  const numFmt = new Intl.NumberFormat('nb-NO', { maximumFractionDigits: 3 });
  const collator = new Intl.Collator('nb', { numeric: true, sensitivity: 'base' });
  const pad = (n) => String(n).padStart(2, '0');
  const plural = (n, one, many) => (n === 1 ? one : many);
  const isNum = (v) => typeof v === 'number' && isFinite(v);
  const isBlank = (v) => v == null || (typeof v === 'string' && v.trim() === '');

  // «-----» i Excel betyr «ingen verdi».
  const isDashes = (v) => typeof v === 'string' && /^\s*-+\s*$/.test(v);
  const fmtNum = (v) => (isNum(v) ? numFmt.format(v) : (isBlank(v) || isDashes(v) ? '—' : String(v)));

  // 4712345678 → «+47 123 45 678», 12345678 → «123 45 678». 0 og «-----» = ingen nummer.
  function phoneDigits(v) {
    if (v == null || isDashes(v)) return '';
    const d = String(v).replace(/\D/g, '');
    return d.length >= 5 ? d : '';
  }
  function fmtPhone(v) {
    const d = phoneDigits(v);
    if (!d) return '';
    const local = (x) => x.slice(0, 3) + ' ' + x.slice(3, 5) + ' ' + x.slice(5);
    if (d.length === 10 && d.startsWith('47')) return '+47 ' + local(d.slice(2));
    if (d.length === 8) return local(d);
    return String(v).trim();
  }
  const telHref = (v) => {
    const d = phoneDigits(v);
    return d ? 'tel:' + (d.length === 10 && d.startsWith('47') ? '+' + d : d) : null;
  };
  const fmtDiff = (v) => (isNum(v) ? (v > 0 ? '+' : v < 0 ? '−' : '') + numFmt.format(Math.abs(v)) : '—');

  // Tidspunkt («2026-12-08T10:32:00Z») eller bare dato («2026-12-08», fra Excel).
  const isDayOnly = (iso) => /^\d{4}-\d{2}-\d{2}$/.test(String(iso));

  function localParts(iso) {
    if (isDayOnly(iso)) {
      const [y, m, d] = iso.split('-').map(Number);
      return { y, m, d, time: null };
    }
    const t = new Date(iso);
    if (isNaN(t)) return null;
    return { y: t.getFullYear(), m: t.getMonth() + 1, d: t.getDate(), time: pad(t.getHours()) + ':' + pad(t.getMinutes()) };
  }

  function formatDay(iso) {
    const p = localParts(iso);
    return p ? pad(p.d) + '.' + pad(p.m) + '.' + p.y : '';
  }

  function formatStamp(iso) {
    const p = localParts(iso);
    if (!p) return '';
    return pad(p.d) + '.' + pad(p.m) + '.' + p.y + (p.time ? ' kl. ' + p.time : '');
  }

  // «1 700», «1700», «1 700,5» → tall; ellers null.
  function parseNumber(s) {
    const t = String(s).replace(/[\s ]/g, '').replace(',', '.');
    if (!t || !/^-?\d+(\.\d+)?$/.test(t)) return null;
    return Number(t);
  }

  /* ---------- Søk (felles hjelpere) ---------- */

  const SPECIAL = { 'æ': 'ae', 'ø': 'o', 'å': 'a', 'ß': 'ss', 'ł': 'l', 'đ': 'd', 'œ': 'oe' };

  function foldChar(ch) {
    const lower = ch.toLowerCase();
    if (SPECIAL[lower]) return SPECIAL[lower];
    return lower.normalize('NFD').replace(/[̀-ͯ]/g, '');
  }

  function foldWithMap(text, dropSpaces) {
    let out = '';
    const map = [];
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (dropSpaces && /\s/.test(ch)) continue;
      const f = foldChar(ch);
      for (let k = 0; k < f.length; k++) { out += f[k]; map.push(i); }
    }
    return { out, map };
  }

  const fold = (text) => foldWithMap(text, false).out;
  const foldCompact = (text) => foldWithMap(text, true).out;
  const searchIndex = (hay) => ({ folded: fold(hay), compact: foldCompact(hay) });

  function matchRanges(text, tokens) {
    if (!text || !tokens.length) return [];
    const ranges = [];
    for (const dropSpaces of [false, true]) {
      const { out, map } = foldWithMap(text, dropSpaces);
      for (const t of tokens) {
        let i = out.indexOf(t);
        while (i !== -1) {
          ranges.push([map[i], map[i + t.length - 1] + 1]);
          i = out.indexOf(t, i + 1);
        }
      }
    }
    ranges.sort((a, b) => a[0] - b[0]);
    const merged = [];
    for (const r of ranges) {
      const last = merged[merged.length - 1];
      if (last && r[0] <= last[1]) last[1] = Math.max(last[1], r[1]);
      else merged.push(r.slice());
    }
    return merged;
  }

  function fieldHas(rec, key, token) {
    const s = rec.search[key];
    return !!s && (s.folded.includes(token) || s.compact.includes(token));
  }

  // «21/151» → Gnr 21 og Bnr 151 (Fnr og Snr kan også angis). Tomme ledd hoppes over.
  function keyMatcher(str) {
    const segs = String(str).trim().split('/').map((s) => s.trim());
    if (segs.length > 4 || !segs.every((s) => s === '' || /^\d+$/.test(s)) || segs.every((s) => s === '')) return null;
    return (rec) => segs.every((s, i) => s === '' || rec.v[MATR[i]] === Number(s));
  }

  // Lager en funksjon som returnerer settet av treff-felt for en post (eller null).
  function buildMatcher(query, scope) {
    const raw = query.trim();
    if (!raw) return null;

    if (NUM_SCOPES.includes(scope)) {
      const nums = raw.split(/[\s,;]+/).filter(Boolean);
      if (!nums.every((n) => /^\d+$/.test(n))) return { error: 'Skriv et tall (flere tall kan skilles med mellomrom).', tokens: [], test: () => null };
      const set = new Set(nums.map(Number));
      return { tokens: [], test: (r) => (set.has(r.v[scope]) ? new Set([scope]) : null) };
    }
    if (scope === 'mobil') {
      const d = raw.replace(/\D/g, '');
      if (d.length < 2) return { error: 'Skriv minst to sifre av mobilnummeret.', tokens: [], test: () => null };
      return { tokens: [], test: (r) => (r.mobilDigits.includes(d) ? new Set(['mobil']) : null) };
    }
    if (scope === 'key') {
      const m = keyMatcher(raw);
      if (!m) return { error: 'Skriv Gnr/Bnr/Fnr/Snr, f.eks. 21/151 eller 21/151/0/3.', tokens: [], test: () => null };
      return { tokens: [], test: (r) => (m(r) ? new Set(['key']) : null) };
    }
    if (scope === 'eier' || scope === 'adr') {
      const tokens = fold(raw).split(/\s+/).filter(Boolean);
      return { tokens, test: (r) => (tokens.every((t) => fieldHas(r, scope, t)) ? new Set([scope]) : null) };
    }

    // Alle felt: tekst søkes i navn/adresse/merknad, tall i avtale-, punkt-, gårds-, bruks- og husnummer.
    const parts = raw.split(/\s+/).filter(Boolean).map((t) => {
      if (/^\d+(\/\d*)+$/.test(t)) return { type: 'key', m: keyMatcher(t) };
      if (/^\d+$/.test(t)) return { type: 'num', n: Number(t), s: t };
      return { type: 'text', f: fold(t) };
    });
    // Et tall som finnes nøyaktig et sted, søkes nøyaktig; ellers som begynnelsen av avtale-/punktnr.
    for (const p of parts) {
      if (p.type === 'num') p.exact = state.records.some((r) => NUM_IN_ALL.some((k) => r.v[k] === p.n));
    }
    const tokens = parts.filter((p) => p.type === 'text').map((p) => p.f);
    return {
      tokens,
      test(r) {
        const hits = new Set();
        for (const p of parts) {
          let ok = false;
          if (p.type === 'key') {
            if (p.m && p.m(r)) { hits.add('key'); ok = true; }
          } else if (p.type === 'num') {
            for (const k of NUM_IN_ALL) {
              const val = r.v[k];
              const hit = p.exact ? val === p.n : (k === 'avt' || k === 'punkt') && isNum(val) && String(val).startsWith(p.s);
              if (hit) { hits.add(k); ok = true; }
            }
            // Lange tall kan også være (en del av) et mobilnummer.
            if (p.s.length >= 5 && r.mobilDigits.includes(p.s)) { hits.add('mobil'); ok = true; }
          } else {
            for (const k of TEXT_IN_ALL) if (fieldHas(r, k, p.f)) { hits.add(k); ok = true; }
          }
          if (!ok) return null;
        }
        return hits;
      },
    };
  }

  /* ---------- Data ---------- */

  const normText = (v) => (typeof v === 'string' ? v.trim() : (v === 0 || v == null ? '' : String(v)));

  function keyOf(v) {
    if (MATR.every((k) => isNum(v[k]))) return MATR.map((k) => v[k]).join('/');
    return isBlank(v.key) ? '' : String(v.key).trim();
  }

  function initials(name) {
    if (isBlank(name)) return '';
    return String(name).split(/[\s\-–.]+/).filter((w) => /\p{L}/u.test(w)).slice(0, 3)
      .map((w) => w.match(/\p{L}/u)[0].toUpperCase()).join('');
  }

  function warnFor(v, ny) {
    if (!isNum(ny)) return null;
    if (isNum(v.sist) && ny < v.sist) return 'lavere';
    if (isNum(v.sist) && ny === v.sist) return 'uendret';
    if (isNum(v.sist) && isNum(v.forbruk) && v.forbruk >= 0) {
      const f = ny - v.sist;
      if (f > Math.max(v.forbruk * 3, v.forbruk + 100)) return 'hoy';
    }
    return null;
  }

  function derive(rec) {
    const v = rec.v;
    const base = normText(v.adr);
    const hus = isNum(v.hus) ? (v.hus > 0 ? String(v.hus) : '') : normText(v.hus);
    rec.adrText = base ? base + (hus ? ' ' + hus : '') : '';
    rec.street = base || 'Uten adresse';
    rec.streetKey = base ? fold(base) : '~';
    rec.house = hus;
    rec.keyText = keyOf(v);
    rec.eierText = normText(v.eier);
    rec.done = isNum(v.ny);
    rec.nytt = rec.done && isNum(v.sist) ? v.ny - v.sist : null;
    rec.warn = rec.done ? warnFor(v, v.ny) : null;
    rec.search = {
      eier: searchIndex(rec.eierText),
      adr: searchIndex(rec.adrText),
      key: searchIndex(rec.keyText),
      merknad: rec.merknad ? searchIndex(rec.merknad) : null,
    };
    rec.mobilText = fmtPhone(v.mobil);
    rec.mobilDigits = phoneDigits(v.mobil);
    return rec;
  }

  const byUid = (uid) => state.records.find((r) => r.uid === uid);

  function emptyValues() {
    const v = {};
    for (const f of FIELDS) v[f.key] = null;
    return v;
  }

  function toPlain(rec) {
    return { uid: rec.uid, values: Object.assign({}, rec.v), avlest: rec.avlest || null, merknad: rec.merknad || '', changed: rec.changed || null };
  }

  function fromPlain(p) {
    const v = emptyValues();
    for (const f of FIELDS) {
      const val = p.values ? p.values[f.key] : null;
      v[f.key] = val === undefined || val === '' ? null : val;
    }
    return derive({ uid: p.uid, v, avlest: p.avlest || null, merknad: p.merknad || '', changed: p.changed || null });
  }

  function snapshot() {
    return JSON.stringify({ meta: state.meta, records: state.records.map(toPlain) });
  }

  function applyData(data) {
    state.meta = Object.assign({ title: '', sheetName: 'Vannmålere', source: '', headers: null, savedAt: null, exportedAt: null }, data.meta || {});
    state.records = (data.records || []).map(fromPlain);
    let next = state.records.reduce((m, r) => Math.max(m, Number(r.uid) || 0), 0) + 1;
    const seen = new Set();
    for (const r of state.records) {
      if (!r.uid || seen.has(r.uid)) r.uid = next++;
      seen.add(r.uid);
    }
    state.nextUid = next;
  }

  /* ---------- Lagring i nettleseren ---------- */

  // Hver endring lagres straks i nettleserens lokale lagring (localStorage). Den blir liggende
  // når fanen lukkes eller maskinen startes på nytt, men gjelder bare denne nettleseren på denne maskinen.
  let storeChain = Promise.resolve();
  const queueStore = (op) => (storeChain = storeChain.then(op).catch(() => {}));
  let lastWritten = null;

  function persist() {
    state.hasStore = true;
    const text = JSON.stringify({ version: 2, meta: state.meta, records: state.records.map(toPlain) });
    return queueStore(() => {
      try {
        localStorage.setItem(STORE_KEY, text);
        lastWritten = text;
      } catch (e) {
        toast('Endringene kunne ikke lagres i nettleseren – bruk «Eksporter» for å ta vare på dem.');
      }
    });
  }

  const validStore = (data) => (data && Array.isArray(data.records) ? data : null);

  async function readStore() {
    let raw = null;
    try { raw = localStorage.getItem(STORE_KEY); } catch (e) { return null; }
    if (raw) {
      try { return validStore(JSON.parse(raw)); } catch (e) { return null; }
    }
    return readOldStore();
  }

  // Endringer fra versjonen med innlogging ligger kryptert under den gamle nøkkelen. De hentes inn én gang
  // med nøkkelen som er bygget inn i filen, lagres på nytt uten kryptering, og den gamle kopien slettes.
  async function readOldStore() {
    let raw = null;
    try { raw = localStorage.getItem(OLD_STORE_KEY); } catch (e) { return null; }
    if (!raw) return null;
    try {
      const node = document.getElementById('legacy');
      const legacy = node && JSON.parse(node.textContent);
      if (!legacy || !legacy.key || !(window.crypto && crypto.subtle)) throw new Error('ingen nøkkel');
      const bytes = (b64) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
      const blob = JSON.parse(raw);
      const key = await crypto.subtle.importKey('raw', bytes(legacy.key), { name: 'AES-GCM' }, false, ['decrypt']);
      const plain = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: bytes(blob.iv) }, key, bytes(blob.ct));
      const data = validStore(JSON.parse(new TextDecoder().decode(plain)));
      if (!data) return null;
      state.migrated = true;
      return data;
    } catch (e) {
      toast('Lagrede endringer fra den forrige versjonen kunne ikke hentes inn.');
      return null;
    }
  }

  function clearStore() {
    state.hasStore = false;
    lastWritten = null;
    return queueStore(() => {
      localStorage.removeItem(STORE_KEY);
      localStorage.removeItem(OLD_STORE_KEY);
    });
  }

  // Er filen åpen i flere faner, hentes endringer fra de andre fanene inn her, så ingen
  // avlesninger blir overskrevet av en fane som viser eldre data.
  window.addEventListener('storage', (e) => {
    if (e.key !== STORE_KEY || !EMBEDDED || els.editor.open) return;
    if (e.newValue == null) return;
    if (e.newValue === lastWritten) return;
    let data = null;
    try { data = validStore(JSON.parse(e.newValue)); } catch (err) { return; }
    if (!data) return;
    const openId = state.openId;
    applyData(data);
    state.hasStore = true;
    lastWritten = e.newValue;
    state.openId = state.records.some((r) => r.uid === openId) ? openId : null;
    if (state.records.length) showData();
  });

  function mutate(message, fn) {
    const before = snapshot();
    const now = new Date().toISOString();
    const result = fn(now);
    state.meta.savedAt = now;
    state.undo.push(before);
    if (state.undo.length > 40) state.undo.shift();
    persist();
    renderAll();
    toast(typeof message === 'function' ? message(result) : message, { action: 'Angre', run: undo, ms: 8000 });
    return result;
  }

  function undo() {
    const before = state.undo.pop();
    if (!before) return;
    applyData(JSON.parse(before));
    if (state.openId != null && !byUid(state.openId)) state.openId = null;
    state.editingUid = null;
    state.confirm = null;
    persist();
    renderAll();
    toast('Endringen er angret.');
  }

  /* ---------- Import fra Excel ---------- */

  const headerKey = (v) => (typeof v === 'string' ? v.toLowerCase().replace(/\s+/g, '') : '');

  function cleanValue(f, v) {
    if (v instanceof Date) v = null;
    if (typeof v === 'string') v = v.trim() || null;
    if (v == null) return null;
    if (f.key === 'adr' && v === 0) return null;
    if (f.kind === 'phone') return v;
    if ((f.kind === 'int' || f.kind === 'reading') && typeof v === 'string' && /^-?\d+([.,]\d+)?$/.test(v)) {
      return Number(v.replace(',', '.'));
    }
    return v;
  }

  function recordsFromSheet(sheet) {
    const rows = sheet.rows;
    const isHeaderRow = (r) => r.some((v) => headerKey(v) === 'eiernavn') &&
      r.some((v) => ['avtalenr.', 'avtalenr', 'avtlnr'].includes(headerKey(v)));
    const h = rows.findIndex((r, i) => i < 30 && isHeaderRow(r));
    if (h < 0) throw new Error('Fant ikke kolonnene «Avtalenr.» og «Eier navn» i arket.');
    const headerRow = rows[h];

    // Kolonnene finnes ut fra overskriften; ellers brukes plasseringen (A–T).
    const colOf = {};
    const headers = {};
    COLUMNS.forEach((k, i) => {
      const spec = colSpec(k);
      let idx = headerRow.findIndex((v) => spec.headers.includes(headerKey(v)));
      if (idx < 0 && k !== 'merknad') idx = i;
      colOf[k] = idx;
      if (idx >= 0 && typeof headerRow[idx] === 'string' && headerRow[idx].trim()) headers[k] = headerRow[idx];
    });

    const plain = [];
    for (let r = h + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const values = {};
      for (const f of FIELDS) values[f.key] = cleanValue(f, row[colOf[f.key]]);
      if (FIELDS.every((f) => values[f.key] == null)) continue;
      let avlest = null;
      const d = colOf.avlest >= 0 ? row[colOf.avlest] : null;
      if (d instanceof Date && !isNaN(d)) avlest = d.toISOString().slice(0, 10);
      const note = colOf.merknad >= 0 ? row[colOf.merknad] : null;
      plain.push({
        uid: plain.length + 1,
        values,
        avlest: isNum(values.ny) ? avlest : null,
        merknad: !isBlank(note) ? String(note).trim() : '',
        changed: null,
      });
    }
    if (!plain.length) throw new Error('Fant ingen målere i arket.');
    return { meta: { sheetName: sheet.sheetName, headers }, records: plain };
  }

  // Samme måler i den nye filen? Punktnr. er unikt per måler; ellers avtalenr. + matrikkel.
  const identity = (v) => (isNum(v.punkt) ? 'p' + v.punkt : 'a' + v.avt + '|' + keyOf(v));
  const sameVal = (a, b) => (a == null && b == null) || a === b;

  // Oppdaterer dataene fra en ny Excel-fil med samme kolonner.
  function mergeData(data) {
    const old = new Map(state.records.map((r) => [identity(r.v), r]));
    const stats = { total: 0, added: 0, updated: 0, removed: 0, kept: 0 };
    const next = [];
    for (const p of data.records) {
      const rec = fromPlain(p);
      const prev = old.get(identity(rec.v));
      if (prev) {
        old.delete(identity(rec.v));
        rec.uid = prev.uid;
        // Avlesning registrert i appen beholdes når filen gjelder samme periode (samme forrige stand).
        if (!isNum(rec.v.ny) && isNum(prev.v.ny) && sameVal(prev.v.sist, rec.v.sist)) {
          rec.v.ny = prev.v.ny;
          rec.avlest = prev.avlest;
          stats.kept++;
        } else if (isNum(rec.v.ny) && rec.v.ny === prev.v.ny && !rec.avlest) {
          rec.avlest = prev.avlest;
        }
        if (!rec.merknad && prev.merknad) rec.merknad = prev.merknad;
        rec.changed = prev.changed;
        if (FIELDS.some((f) => !sameVal(prev.v[f.key], rec.v[f.key]))) stats.updated++;
      } else {
        rec.uid = state.nextUid++;
        stats.added++;
      }
      derive(rec);
      next.push(rec);
    }
    stats.removed = old.size;
    stats.total = next.length;
    state.records = next;
    state.meta = Object.assign({}, state.meta, data.meta);
    return stats;
  }

  async function loadFile(file) {
    if (!file) return;
    try {
      const sheet = await XlsxReader.read(await file.arrayBuffer());
      const data = recordsFromSheet(sheet);
      data.meta.source = file.name;
      if (!state.records.length) {
        applyData(data);
        persist();
        showData();
        toast('Lastet inn: ' + file.name);
        return;
      }
      mutate((s) => mergeSummary(s, file.name),
      () => {
        const stats = mergeData(data);
        state.openId = null;
        state.editingUid = null;
        if (state.street != null && !state.records.some((r) => r.streetKey === state.street)) state.street = null;
        return stats;
      });
    } catch (err) {
      if (!state.records.length) showLoader('Kunne ikke lese filen', err.message || String(err));
      else toast('Kunne ikke lese filen: ' + (err.message || err));
    }
  }

  /* ---------- Eksport til Excel (samme kolonner som originalen) ---------- */

  // Avlesningsdato som Excel-dato (uten klokkeslett).
  function dayUtc(iso) {
    const p = localParts(iso);
    return p ? new Date(Date.UTC(p.y, p.m - 1, p.d)) : null;
  }

  function exportExcel() {
    const stored = state.meta.headers && !Array.isArray(state.meta.headers) ? state.meta.headers : {};
    const headers = COLUMNS.map((k) => stored[k] || colSpec(k).header);
    const rows = state.records.map((r) => COLUMNS.map((k) => {
      if (k === 'nytt') return isNum(r.nytt) ? r.nytt : null;
      if (k === 'avlest') return r.avlest ? dayUtc(r.avlest) : null;
      if (k === 'merknad') return r.merknad || null;
      return r.v[k];
    }));
    const blob = XlsxWriter.write({
      sheetName: state.meta.sheetName || 'Vannmålere',
      title: null,
      headerRow: 1,
      headers,
      rows,
      colWidths: COLUMNS.map((k) => colSpec(k).width),
    });
    const now = new Date();
    const name = 'Vannavlesning ' + now.getFullYear() + '-' + pad(now.getMonth() + 1) + '-' + pad(now.getDate()) + '.xlsx';
    const url = URL.createObjectURL(blob);
    const a = el('a');
    a.href = url;
    a.download = name;
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    state.meta.exportedAt = now.toISOString();
    if (state.hasStore) persist();
    updateSource();
    toast('Eksportert: ' + name);
  }

  /* ---------- Oppstart ---------- */

  async function init() {
    const stored = await readStore();
    let notice = null;
    if (stored) {
      applyData(stored);
      state.hasStore = true;
      if (state.migrated) {
        // Lagre de innhentede endringene på nytt (ukryptert) og fjern den krypterte kopien.
        await persist();
        try { localStorage.removeItem(OLD_STORE_KEY); } catch (e) { /* ingenting */ }
        notice = 'Endringene fra den forrige versjonen er hentet inn.';
      }
      // Filen er bygget med en nyere liste: oppdater de lagrede dataene med den (avlesninger
      // registrert her beholdes når listen gjelder samme periode).
      const base = EMBEDDED && EMBEDDED.meta && EMBEDDED.meta.baseId;
      if (base && state.meta.baseId !== base) {
        const stats = mergeData(EMBEDDED);
        state.meta.baseId = base;
        state.meta.savedAt = new Date().toISOString();
        persist();
        notice = (notice ? notice + ' ' : '') + mergeSummary(stats, EMBEDDED.meta.source || 'den nye listen');
      }
    } else if (EMBEDDED) {
      applyData(EMBEDDED);
    }
    if (!state.records.length) {
      showLoader('Ingen data', 'Last opp Excel-filen med vannmålere, eller dra den hit.');
      return;
    }
    showData();
    if (notice) toast(notice, { ms: 8000 });
  }

  function mergeSummary(s, source) {
    return 'Oppdatert fra ' + source + ': ' + s.total + ' målere · ' + s.updated + ' endret · ' +
      s.added + ' nye · ' + s.removed + ' fjernet' + (s.kept ? ' · ' + s.kept + ' avlesninger beholdt' : '') + '.';
  }

  function showData() {
    els.loader.hidden = true;
    document.body.classList.add('has-data');
    renderAll();
  }

  function showLoader(title, text) {
    els.loaderTitle.textContent = title;
    els.loaderText.textContent = text;
    els.loader.hidden = false;
  }

  /* ---------- DOM-hjelpere ---------- */

  function el(tag, cls, text) {
    const n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text != null) n.textContent = text;
    return n;
  }

  // Tekst med uthevede søketreff. `key` er feltet teksten kommer fra.
  function hl(text, cls, key, rec) {
    const span = el('span', cls);
    const hits = rec && rec._hits;
    if (!hits || !hits.has(key)) { span.textContent = text; return span; }
    if (NUM_IN_ALL.includes(key) || NUM_SCOPES.includes(key) || key === 'mobil' || (key === 'key' && !state.matcher.tokens.length)) {
      span.append(el('mark', null, text));
      return span;
    }
    const ranges = matchRanges(text, state.matcher.tokens);
    let pos = 0;
    for (const [a, b] of ranges) {
      if (a > pos) span.append(text.slice(pos, a));
      span.append(el('mark', null, text.slice(a, b)));
      pos = b;
    }
    if (pos < text.length) span.append(text.slice(pos));
    return span;
  }

  const ICONS = {
    copy: '<rect x="9" y="9" width="11" height="11" rx="2"/><path d="M5 15V6a2 2 0 0 1 2-2h9"/>',
    check: '<path d="M5 12.5l4.5 4.5L19 7.5"/>',
    close: '<path d="M6 6l12 12M18 6L6 18"/>',
    note: '<path d="M5 4h14v12l-4 4H5z"/><path d="M15 20v-4h4"/>',
    alert: '<path d="M12 4l9 16H3z"/><path d="M12 10v4M12 17v.2"/>',
    pencil: '<path d="M4 20h4L19 9a2.8 2.8 0 0 0-4-4L4 16z"/><path d="M13.5 6.5l4 4"/>',
    plus: '<path d="M12 5v14M5 12h14"/>',
    back: '<path d="M15 5l-7 7 7 7"/>',
    drop: '<path d="M12 3.5s-6 6.6-6 10.6a6 6 0 0 0 12 0c0-4-6-10.6-6-10.6z"/>',
    undo: '<path d="M9 14L4 9l5-5"/><path d="M4 9h10a6 6 0 0 1 0 12h-3"/>',
    pin: '<path d="M12 21s-6.5-6.2-6.5-11.2a6.5 6.5 0 0 1 13 0C18.5 14.8 12 21 12 21z"/><circle cx="12" cy="9.8" r="2.3"/>',
    phone: '<path d="M6.6 3h3l1.6 4.2-2 1.3a11 11 0 0 0 6.3 6.3l1.3-2 4.2 1.6v3a2 2 0 0 1-2.2 2A17 17 0 0 1 4.6 5.2 2 2 0 0 1 6.6 3z"/>',
  };

  function iconSvg(name, cls) {
    const span = el('span', 'icon' + (cls ? ' ' + cls : ''));
    span.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true">' + ICONS[name] + '</svg>';
    return span;
  }

  const recordName = (rec) => rec.eierText || rec.adrText || ('Avtale ' + fmtNum(rec.v.avt));

  /* ---------- Utvalg ---------- */

  function scopeRecords() {
    let list = state.records;
    if (state.matcher) {
      list = list.filter((r) => (r._hits = state.matcher.test(r)));
    } else {
      for (const r of list) r._hits = null;
    }
    if (state.view === 'vei' && state.street != null) list = list.filter((r) => r.streetKey === state.street);
    return list;
  }

  function passesFilters(rec) {
    if (!state.filters.size) return true;
    for (const f of state.filters) {
      const [kind, val] = f.split(':');
      if (kind === 'st' && (val === 'done') === rec.done) return true;
      if (kind === 'w' && rec.warn === val) return true;
    }
    return false;
  }

  function sortList(list) {
    const by = (fn) => list.slice().sort(fn);
    const num = (a, b) => (isNum(a) ? a : Infinity) - (isNum(b) ? b : Infinity);
    switch (state.sort) {
      case 'eier': return by((a, b) => collator.compare(a.eierText || '~', b.eierText || '~'));
      case 'avt': return by((a, b) => num(a.v.avt, b.v.avt) || num(a.v.punkt, b.v.punkt));
      case 'gbnr': return by((a, b) => MATR.reduce((acc, k) => acc || num(a.v[k], b.v[k]), 0));
      case 'adr': return by((a, b) => collator.compare(a.adrText || '~', b.adrText || '~'));
      case 'missing': return by((a, b) => Number(a.done) - Number(b.done));
      default: return list;
    }
  }

  /* ---------- Kort ---------- */

  function idChips(rec) {
    const box = el('span', 'vm-ids');
    const add = (key, label, value, title) => {
      if (isBlank(value)) return;
      const chip = el('span', 'vm-id');
      chip.title = title;
      if (label) chip.append(el('span', 'vm-id-label', label));
      chip.append(hl(String(value), 'vm-id-val', key, rec));
      box.append(chip);
    };
    // Rekkefølge: Gnr/Bnr/Fnr/Snr (bare tallene), avtalenr., punktnr. — på én linje.
    for (const o of SHOW_OPTIONS) {
      if (!state.show.includes(o.id)) continue;
      if (o.id === 'key') add('key', '', rec.keyText, 'Gnr/Bnr/Fnr/Snr');
      if (o.id === 'avt') add('avt', 'Avt.nr.', rec.v.avt, 'Avtalenr.');
      if (o.id === 'punkt') add('punkt', 'Pkt.', rec.v.punkt, 'Punktnr.');
    }
    return box.childNodes.length ? box : null;
  }

  function buildFace(rec) {
    const face = el('button', 'face vm-face');
    face.type = 'button';
    face.setAttribute('aria-expanded', 'false');
    face.setAttribute('aria-label', recordName(rec) + (rec.done ? ', avlest' : ', uavlest') + ' – vis detaljer');

    const main = el('span', 'face-main');
    let first = true;
    for (const o of SHOW_OPTIONS) {
      if (!state.show.includes(o.id)) continue;
      if (o.id === 'eier') {
        main.append(rec.eierText ? hl(rec.eierText, 'f-eier' + (first ? ' is-primary' : ''), 'eier', rec)
          : el('span', 'f-eier is-missing' + (first ? ' is-primary' : ''), 'Uten eier'));
        first = false;
      } else if (o.id === 'adr') {
        main.append(rec.adrText ? hl(rec.adrText, 'f-adr' + (first ? ' is-primary' : ''), 'adr', rec)
          : el('span', 'f-adr is-missing' + (first ? ' is-primary' : ''), 'Uten adresse'));
        first = false;
      }
    }
    const ids = idChips(rec);
    if (ids) {
      if (first) ids.classList.add('is-primary');
      main.append(ids);
    }
    if (rec._hits && rec._hits.has('merknad') && rec.merknad) {
      const snip = el('span', 'snippet');
      snip.append(el('span', 'snippet-label', 'Merknad: '), hl(rec.merknad, null, 'merknad', rec));
      main.append(snip);
    }
    const top = el('span', 'face-top');
    top.append(main);
    face.append(top);

    const prev = el('span', 'dates vm-prev');
    const line = el('span', 'date-row');
    line.append(el('span', 'date-label', 'Forrige'), el('span', 'date-val', fmtNum(rec.v.sist)));
    if (!isBlank(rec.v.forbruk)) line.append(el('span', 'vm-sub', 'forbruk ' + fmtNum(rec.v.forbruk)));
    prev.append(line);
    face.append(prev);

    face.addEventListener('click', () => toggle(rec.uid));
    return face;
  }

  // Feltet for ny målerstand — på kortet og i det utvidede kortet.
  function buildEntry(rec, big) {
    const editing = state.editingUid === rec.uid;
    if (rec.done && !editing) {
      const done = el('div', 'vm-done' + (big ? ' is-big' : ''));
      const row = el('span', 'date-row');
      row.append(el('span', 'date-label', 'Ny'), el('span', 'date-val vm-new', fmtNum(rec.v.ny)));
      if (isNum(rec.nytt)) row.append(el('span', 'vm-sub', 'forbruk ' + fmtDiff(rec.nytt)));
      done.append(row);
      const foot = el('span', 'vm-done-foot');
      if (rec.warn) foot.append(el('span', 'vm-warn', WARN[rec.warn].label));
      else foot.append(el('span', 'vm-ok-text', '✓ Avlest' + (rec.avlest ? ' ' + formatDay(rec.avlest) : '')));
      const change = el('button', 'vm-change', 'Endre');
      change.type = 'button';
      change.setAttribute('aria-label', 'Endre ny målerstand for ' + recordName(rec));
      change.addEventListener('click', (e) => {
        e.stopPropagation();
        state.editingUid = rec.uid;
        state.confirm = null;
        replaceTile(rec.uid, true);
      });
      foot.append(change);
      done.append(foot);
      return done;
    }

    const form = el('form', 'vm-entry' + (big ? ' is-big' : ''));
    form.noValidate = true;
    const id = 'ny-' + rec.uid + (big ? '-d' : '');
    const label = el('label', 'date-label', 'Ny stand');
    label.htmlFor = id;
    const input = el('input', 'vm-input');
    input.id = id;
    input.type = 'text';
    input.inputMode = 'decimal';
    input.autocomplete = 'off';
    input.placeholder = isNum(rec.v.sist) ? 'f.eks. ' + fmtNum(rec.v.sist) : 'målerstand';
    input.setAttribute('aria-label', 'Ny målerstand for ' + recordName(rec));
    if (editing) input.value = isNum(rec.v.ny) ? String(rec.v.ny).replace('.', ',') : '';
    const ok = el('button', 'vm-ok');
    ok.type = 'submit';
    ok.title = 'Godkjenn (Enter)';
    ok.setAttribute('aria-label', 'Godkjenn ny målerstand');
    ok.append(iconSvg('check'));
    const row = el('span', 'vm-entry-row');
    row.append(label, input, ok);
    if (editing) {
      const cancel = el('button', 'vm-cancel');
      cancel.type = 'button';
      cancel.title = 'Avbryt';
      cancel.setAttribute('aria-label', 'Avbryt endring');
      cancel.append(iconSvg('close'));
      cancel.addEventListener('click', () => {
        state.editingUid = null;
        state.confirm = null;
        replaceTile(rec.uid);
      });
      row.append(cancel);
    }
    form.append(row);
    const msg = el('p', 'vm-msg');
    msg.setAttribute('role', 'status');
    if (state.confirm && state.confirm.uid === rec.uid) {
      msg.textContent = state.confirm.text;
      msg.classList.add('is-warn');
      input.value = String(state.confirm.value).replace('.', ',');
    }
    form.append(msg);

    input.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && editing) {
        e.stopPropagation();
        state.editingUid = null;
        state.confirm = null;
        replaceTile(rec.uid);
      }
    });
    input.addEventListener('input', () => {
      if (state.confirm && state.confirm.uid === rec.uid) {
        state.confirm = null;
        msg.textContent = '';
        msg.classList.remove('is-warn', 'is-error');
      }
    });
    form.addEventListener('click', (e) => e.stopPropagation());
    form.addEventListener('submit', (e) => {
      e.preventDefault();
      submitReading(rec, input, msg);
    });
    return form;
  }

  function submitReading(rec, input, msg) {
    const raw = input.value.trim();
    const value = parseNumber(raw);
    const setMsg = (text, cls) => {
      msg.textContent = text;
      msg.classList.remove('is-warn', 'is-error');
      if (cls) msg.classList.add(cls);
    };
    if (!raw) { setMsg('Skriv inn målerstanden.', 'is-error'); input.focus(); return; }
    if (value == null || value < 0) { setMsg('Ugyldig tall – skriv bare sifre, f.eks. 1700.', 'is-error'); input.focus(); return; }

    const w = warnFor(rec.v, value);
    const confirmed = state.confirm && state.confirm.uid === rec.uid && state.confirm.value === value;
    if ((w === 'lavere' || w === 'hoy') && !confirmed) {
      const text = w === 'lavere'
        ? 'Negativt forbruk: lavere enn forrige stand (' + fmtNum(rec.v.sist) + '). Trykk ✓ igjen for å lagre likevel.'
        : 'Uvanlig høyt forbruk: ' + fmtDiff(value - rec.v.sist) + ' (forrige ' + fmtNum(rec.v.forbruk) + '). Trykk ✓ igjen for å lagre likevel.';
      state.confirm = { uid: rec.uid, value, text };
      setMsg(text, 'is-warn');
      input.focus();
      return;
    }

    const wasSearching = !!state.matcher;
    mutate(() => recordName(rec) + ': ny stand ' + fmtNum(value) +
      (isNum(rec.v.sist) ? ' (forbruk ' + fmtDiff(value - rec.v.sist) + ')' : '') + ' er lagret.',
    (now) => {
      rec.v.ny = value;
      rec.avlest = now;
      rec.changed = now;
      state.editingUid = null;
      state.confirm = null;
      derive(rec);
      state.flash.add(rec.uid);
    });
    // Klar for neste måler: på PC går markøren tilbake til søket.
    if (wasSearching && window.matchMedia('(pointer: fine)').matches) {
      els.search.focus();
      els.search.select();
    } else if (document.activeElement && document.activeElement.blur) {
      document.activeElement.blur();
    }
  }

  function editButton(rec, withText) {
    const b = el('button', withText ? 'btn btn-ghost btn-sm edit-text' : 'edit-btn');
    b.type = 'button';
    b.title = 'Rediger';
    b.setAttribute('aria-label', 'Rediger ' + recordName(rec));
    b.append(iconSvg('pencil'));
    if (withText) b.append(el('span', null, 'Rediger'));
    b.addEventListener('click', (e) => {
      e.stopPropagation();
      openEditor({ mode: 'edit', rec });
    });
    return b;
  }

  function copyButton(value, label) {
    const btn = el('button', 'copy');
    btn.type = 'button';
    btn.title = 'Kopier ' + label;
    btn.setAttribute('aria-label', 'Kopier ' + label);
    btn.append(iconSvg('copy'));
    btn.addEventListener('click', async (e) => {
      e.stopPropagation();
      try {
        await navigator.clipboard.writeText(value);
        btn.replaceChildren(iconSvg('check'));
        btn.classList.add('is-done');
        toast('Kopierte ' + label + ': ' + value);
        setTimeout(() => { btn.replaceChildren(iconSvg('copy')); btn.classList.remove('is-done'); }, 1400);
      } catch (err) {
        toast('Kunne ikke kopiere til utklippstavlen');
      }
    });
    return btn;
  }

  // Én rute med etikett og verdi (som «Avtalenr.»). Uten etikett vises bare verdien.
  function infoBox(rec, { label, title, value, key, copy, cls }) {
    const box = el('div', 'keynum vm-box' + (cls ? ' ' + cls : ''));
    if (title) box.title = title;
    box.append(el('span', 'keynum-label', label || '\u00a0'));
    const row = el('div', 'keynum-row');
    if (isBlank(value) || value === '—') {
      row.append(el('span', 'keynum-val is-missing', '—'));
    } else {
      row.append(key ? hl(String(value), 'keynum-val', key, rec) : el('span', 'keynum-val', String(value)));
      if (copy) row.append(copyButton(String(value), title || label));
    }
    box.append(row);
    return box;
  }

  function buildDetail(rec) {
    const d = el('div', 'detail');
    d.setAttribute('role', 'region');

    const back = el('button', 'detail-back');
    back.type = 'button';
    back.append(iconSvg('back'), el('span', null, 'Tilbake til listen'));
    back.addEventListener('click', goBack);
    d.append(back);

    const head = el('div', 'detail-head');
    const mono = el('div', 'monogram', initials(rec.eierText) || '—');
    mono.setAttribute('aria-hidden', 'true');
    // Navn, måleradresse og mobilnummer på én linje mellom initialene og knappene.
    const titles = el('div', 'detail-titles vm-headline');
    const h2 = el('h2', 'detail-name');
    h2.tabIndex = -1;
    h2.append(rec.eierText ? hl(rec.eierText, null, 'eier', rec) : 'Uten eier');
    const adr = el('span', 'vm-hl-item');
    adr.title = 'Måleradresse';
    adr.append(iconSvg('pin'), rec.adrText ? hl(rec.adrText, null, 'adr', rec) : el('span', 'is-missing', 'Uten adresse'));
    let tel;
    if (rec.mobilText) {
      tel = el('a', 'vm-hl-item vm-tel');
      tel.href = telHref(rec.v.mobil);
      tel.append(iconSvg('phone'), hl(rec.mobilText, null, 'mobil', rec));
    } else {
      tel = el('span', 'vm-hl-item');
      tel.append(iconSvg('phone'), el('span', 'is-missing', 'Ingen mobilnr.'));
    }
    tel.title = 'Mobilnr.';
    titles.append(h2, adr, tel);
    const actions = el('div', 'detail-actions');
    const close = el('button', 'close');
    close.type = 'button';
    close.setAttribute('aria-label', 'Lukk kortet');
    close.title = 'Lukk (Esc)';
    close.append(iconSvg('close'));
    close.addEventListener('click', () => toggle(rec.uid));
    actions.append(editButton(rec, true), close);
    head.append(mono, titles, actions);
    d.append(head);

    const alerts = el('div', 'alerts');
    const alert = (cls, icon, text) => {
      const a = el('div', 'alert ' + cls);
      a.append(iconSvg(icon), el('span', null, text));
      alerts.append(a);
    };
    if (!rec.done) alert('alert-missing', 'drop', 'Ikke avlest ennå – skriv inn ny målerstand nedenfor.');
    else alert('alert-done', 'check', 'Avlest' + (rec.avlest ? ' ' + formatStamp(rec.avlest) : '') + ': ny stand ' + fmtNum(rec.v.ny) +
      (isNum(rec.nytt) ? ', forbruk ' + fmtDiff(rec.nytt) : '') + '.');
    if (rec.warn) alert('alert-m2', 'alert', WARN[rec.warn].label + ' – ' + WARN[rec.warn].hint + '.');
    d.append(alerts);

    d.append(buildEntry(rec, true));

    // Linje 1: Gnr/Bnr/Fnr/Snr, avtalenr., punktnr., vann %, avløp %
    const row1 = el('div', 'vm-boxes vm-boxes-5');
    row1.append(
      infoBox(rec, { title: 'Gnr/Bnr/Fnr/Snr', value: rec.keyText, key: 'key', copy: true }),
      infoBox(rec, { label: 'Avtalenr.', value: rec.v.avt, key: 'avt', copy: true }),
      infoBox(rec, { label: 'Punktnr.', value: rec.v.punkt, key: 'punkt', copy: true }),
      infoBox(rec, { label: 'Vann %', value: fmtNum(rec.v.vann) }),
      infoBox(rec, { label: 'Avløp %', value: fmtNum(rec.v.avlop) }));
    d.append(row1);

    // Linje 2: avlesningene
    const row2 = el('div', 'vm-boxes vm-boxes-6');
    const avlestBox = infoBox(rec, { label: 'Avlest', value: rec.avlest ? formatStamp(rec.avlest) : '—', cls: 'is-text' });
    if (!isBlank(rec.v.kilde) && !isDashes(rec.v.kilde)) avlestBox.append(el('span', 'vm-box-sub', 'Kilde: ' + String(rec.v.kilde).trim()));
    row2.append(
      infoBox(rec, { label: 'Forrige stand', value: fmtNum(rec.v.sist) }),
      infoBox(rec, { label: 'Forrige forbruk', value: fmtNum(rec.v.forbruk) }),
      infoBox(rec, { label: 'Ny stand', value: fmtNum(rec.v.ny), cls: rec.done ? 'is-new' : '' }),
      infoBox(rec, { label: 'Nytt forbruk', value: isNum(rec.nytt) ? fmtDiff(rec.nytt) : '—' }),
      infoBox(rec, { label: 'Saldo', value: fmtNum(rec.v.saldo) }),
      avlestBox);
    d.append(row2);

    // Nederst: merknad
    const note = el('div', 'keynum vm-box vm-note');
    note.append(el('span', 'keynum-label', 'Merknad'));
    note.append(rec.merknad ? hl(rec.merknad, 'vm-note-text', 'merknad', rec) : el('span', 'vm-note-text is-missing', 'Ingen merknad'));
    d.append(note);

    const foot = el('div', 'detail-foot');
    foot.append(el('span', null, rec.changed ? 'Sist endret ' + formatStamp(rec.changed) : 'Ikke endret i appen'));
    const same = el('button', 'link-btn');
    same.type = 'button';
    same.append(iconSvg('plus'), el('span', null, 'Ny måler på samme adresse'));
    same.addEventListener('click', () => openEditor({ mode: 'new', prefill: { adr: rec.v.adr, hus: rec.v.hus, gnr: rec.v.gnr, bnr: rec.v.bnr, fnr: rec.v.fnr, snr: rec.v.snr, eier: rec.v.eier, avt: rec.v.avt, vann: rec.v.vann, avlop: rec.v.avlop } }));
    foot.append(same);
    d.append(foot);
    return d;
  }

  function buildTile(rec) {
    const li = el('li', 'tile vm-tile ' + (rec.done ? 'is-done' : 'is-missing'));
    li.dataset.uid = rec.uid;
    li.style.viewTransitionName = 'tile-' + rec.uid;
    if (rec.warn) li.classList.add('has-warn');
    if (state.flash.has(rec.uid)) li.classList.add('is-flash');
    if (state.openId === rec.uid) {
      li.classList.add('is-open');
      li.append(buildDetail(rec));
    } else {
      li.append(buildFace(rec), editButton(rec, false), buildEntry(rec, false));
    }
    return li;
  }

  function replaceTile(uid, focusInput) {
    const li = els.grid.querySelector('.tile[data-uid="' + uid + '"]');
    const rec = byUid(uid);
    if (!li || !rec) return;
    const fresh = buildTile(rec);
    li.replaceWith(fresh);
    if (focusInput) {
      const input = fresh.querySelector('.vm-input');
      if (input) { input.focus(); input.select(); }
    }
  }

  /* ---------- Gater ---------- */

  function groupStreets(list) {
    const groups = new Map();
    for (const r of list) {
      let g = groups.get(r.streetKey);
      if (!g) groups.set(r.streetKey, (g = { key: r.streetKey, name: r.street, units: [] }));
      g.units.push(r);
    }
    return [...groups.values()].sort((a, b) => (a.key === '~') - (b.key === '~') || collator.compare(a.name, b.name));
  }

  const slug = (s) => fold(s).replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '') || 'x';

  function progressBar(done, total) {
    const bar = el('span', 'vm-progress');
    bar.setAttribute('role', 'img');
    bar.setAttribute('aria-label', done + ' av ' + total + ' avlest');
    const fill = el('span', 'vm-progress-fill');
    fill.style.width = (total ? Math.round((done / total) * 100) : 0) + '%';
    bar.append(fill);
    return bar;
  }

  function buildStreetTile(g, index) {
    const li = el('li', 'tile street-tile');
    li.style.viewTransitionName = 'street-' + slug(g.key) + '-' + index;
    const done = g.units.filter((u) => u.done).length;
    const total = g.units.length;
    li.classList.add(done === total ? 'st-done' : done === 0 ? 'st-none' : 'st-some');

    const face = el('button', 'face street-face');
    face.type = 'button';
    face.setAttribute('aria-label', g.name + ', ' + total + ' ' + plural(total, 'måler', 'målere') + ', ' + done + ' avlest');
    const top = el('span', 'face-top');
    const main = el('span', 'face-main');
    main.append(el('span', 'street-name is-primary', g.name));
    main.append(el('span', 'street-sub', total + ' ' + plural(total, 'måler', 'målere') + ' · ' + done + ' avlest · ' + (total - done) + ' uavlest'));
    top.append(main, el('span', 'street-count', String(total)));
    face.append(top);
    const houses = [...new Set(g.units.map((u) => u.house).filter(Boolean))].sort(collator.compare);
    if (houses.length) face.append(el('span', 'street-houses', 'Nr. ' + houses.join(', ')));
    const prog = el('span', 'street-status');
    const row = el('span', 'street-status-row');
    row.append(progressBar(done, total), el('span', 'vm-progress-text', Math.round((done / total) * 100) + ' %'));
    prog.append(row);
    const warns = Object.keys(WARN).map((w) => [w, g.units.filter((u) => u.warn === w).length]).filter(([, n]) => n);
    if (warns.length) {
      const wrow = el('span', 'mini-chips');
      for (const [w, n] of warns) {
        const c = el('span', 'mini-chip');
        c.title = WARN[w].label;
        c.append(el('span', 'sw sw-w-' + w), WARN[w].label + ' ' + n);
        wrow.append(c);
      }
      prog.append(wrow);
    }
    face.append(prog);
    face.addEventListener('click', () => enterStreet(g.key));
    li.append(face);
    return li;
  }

  function enterStreet(key) {
    withTransition(() => {
      state.street = key;
      state.openId = null;
      render();
      navPush();
    }).then(() => {
      if (els.panel.getBoundingClientRect().top < 0) els.panel.scrollIntoView({ block: 'start', behavior: 'smooth' });
    });
  }

  function leaveStreet() {
    if (canPop((s) => s.street != null && s.open == null)) { history.back(); return; }
    withTransition(() => {
      state.street = null;
      state.openId = null;
      render();
      navReplace();
    });
  }

  function setView(view) {
    if (view === state.view && state.street == null) return;
    withTransition(() => {
      state.view = view;
      state.street = null;
      state.openId = null;
      savePref('view', view);
      render();
      navReplace();
    });
  }

  /* ---------- Navigasjon tilbake ----------
   * Hvert nivå (søk, åpent kort, en vei) får en oppføring i nettleserens historikk, så både
   * «Tilbake»-knappene, Esc, nettleserens tilbake-knapp og tilbake-bevegelsen på mobil går ett steg tilbake.
   */
  let navIdx = 0;
  const navState = () => ({ vm: 1, idx: navIdx, q: state.query, scope: state.scope, open: state.openId, street: state.street, view: state.view });
  function navPush() { navIdx++; try { history.pushState(navState(), ''); } catch (e) { navIdx--; } }
  function navReplace() { try { history.replaceState(navState(), ''); } catch (e) { /* ingen historikk */ } }
  const canPop = (pred) => navIdx > 0 && history.state && history.state.vm === 1 && pred(history.state);

  window.addEventListener('popstate', (e) => {
    const s = e.state;
    if (!s || s.vm !== 1) return;
    const wasOpen = state.openId;
    navIdx = s.idx || 0;
    withTransition(() => {
      state.query = s.q || '';
      els.search.value = state.query;
      if (s.scope && SEARCH_IN.some((x) => x.id === s.scope)) { state.scope = s.scope; els.scope.value = s.scope; }
      state.view = s.view === 'vei' ? 'vei' : 'alle';
      state.street = s.street != null ? s.street : null;
      state.openId = s.open != null && byUid(s.open) ? s.open : null;
      state.editingUid = null;
      state.confirm = null;
      render();
    }, [wasOpen, s.open]).then(() => {
      const target = state.openId != null ? state.openId : wasOpen;
      if (target != null) scrollToUid(target);
    });
  });

  // Ett steg tilbake uten historikk (f.eks. når siden er åpnet på nytt).
  function stepBack() {
    if (state.openId != null) { toggle(state.openId); return true; }
    if (state.query.trim()) { clearSearch(); return true; }
    if (state.view === 'vei' && state.street != null) { leaveStreet(); return true; }
    if (state.filters.size) { state.filters.clear(); render(); return true; }
    return false;
  }

  function goBack() {
    if (navIdx > 0) { history.back(); return true; }
    return stepBack();
  }

  // «Vis alle»: tilbake til hele listen.
  function showAll() {
    state.filters.clear();
    if (navIdx > 0) { history.go(-navIdx); return; }
    withTransition(() => {
      state.query = '';
      els.search.value = '';
      state.openId = null;
      state.street = null;
      render();
      navReplace();
    });
  }

  function clearSearch() {
    state.query = '';
    els.search.value = '';
    state.confirm = null;
    render();
    navReplace();
  }

  /* ---------- Panel: status og kontroll ---------- */

  function chip(id, swatch, label, n, title) {
    const c = el('button', 'chip');
    c.type = 'button';
    c.setAttribute('aria-pressed', String(state.filters.has(id)));
    c.disabled = !n && !state.filters.has(id);
    c.title = title + ' – klikk for å filtrere';
    c.append(el('span', 'sw ' + swatch), el('span', null, label), el('span', 'chip-n', '(ant. ' + n + ')'));
    c.addEventListener('click', () => {
      if (state.filters.has(id)) state.filters.delete(id);
      else state.filters.add(id);
      render();
    });
    return c;
  }

  function renderOverview(scope) {
    els.overview.replaceChildren();
    const done = scope.filter((r) => r.done).length;
    const total = scope.length;

    const g1 = el('div', 'ov-group');
    g1.append(el('span', 'ov-title', 'Avlesning'));
    g1.append(chip('st:missing', 'sw-missing', STATUS.missing.label, total - done, STATUS.missing.hint));
    g1.append(chip('st:done', 'sw-done', STATUS.done.label, done, STATUS.done.hint));
    const prog = el('span', 'vm-progress-wrap');
    prog.append(progressBar(done, total), el('span', 'vm-progress-text', done + ' av ' + total + ' · ' + (total ? Math.round((done / total) * 100) : 0) + ' %'));
    g1.append(prog);

    const g2 = el('div', 'ov-group');
    g2.append(el('span', 'ov-title', 'Kontroll'));
    for (const w of Object.keys(WARN)) {
      g2.append(chip('w:' + w, 'sw-w-' + w, WARN[w].label, scope.filter((r) => r.warn === w).length, WARN[w].hint));
    }
    if (state.filters.size) {
      const reset = el('button', 'ov-reset', 'Vis alle');
      reset.type = 'button';
      reset.addEventListener('click', () => { state.filters.clear(); render(); });
      g2.append(reset);
    }
    els.overview.append(g1, g2);
  }

  function renderPanel(scope, shown) {
    els.panel.hidden = false;
    els.viewAlle.setAttribute('aria-pressed', String(state.view === 'alle'));
    els.viewVei.setAttribute('aria-pressed', String(state.view === 'vei'));
    els.crumbs.replaceChildren();
    const inStreet = state.view === 'vei' && state.street != null;
    const query = state.query.trim();
    const active = inStreet || !!query || state.filters.size > 0;
    els.crumbs.hidden = !active;
    els.searchClear.hidden = !els.search.value;
    if (!active) return;

    const back = el('button', 'crumb-back');
    back.type = 'button';
    back.title = 'Tilbake (Esc)';
    back.append(iconSvg('back'), el('span', null, 'Tilbake'));
    back.addEventListener('click', goBack);
    els.crumbs.append(back, el('span', 'crumb-sep', '/'));

    if (inStreet) {
      const any = state.records.find((r) => r.streetKey === state.street);
      els.crumbs.append(el('span', 'crumb-cur', any ? any.street : ''));
    }
    if (query) {
      const q = el('span', 'crumb-cur crumb-query');
      q.append(el('span', 'crumb-dim', 'Søk: '), '«' + query + '»');
      els.crumbs.append(q);
    }
    if (state.filters.size && !query && !inStreet) els.crumbs.append(el('span', 'crumb-cur', 'Filter'));
    els.crumbs.append(el('span', 'crumb-n', '(ant. ' + shown + ' ' + plural(shown, 'treff', 'treff') + ')'));

    const all = el('button', 'crumb-reset');
    all.type = 'button';
    all.append(iconSvg('close'), el('span', null, 'Vis alle'));
    all.addEventListener('click', showAll);
    els.crumbs.append(all);
  }

  /* ---------- Tegning ---------- */

  function render() {
    state.matcher = buildMatcher(state.query, state.scope);
    els.searchHint.textContent = state.matcher && state.matcher.error ? state.matcher.error : '';
    els.searchHint.hidden = !els.searchHint.textContent;

    const scope = scopeRecords();
    const list = scope.filter(passesFilters).filter((r) => !state.hideDone || !r.done || r.uid === state.openId);
    renderOverview(scope);

    const frag = document.createDocumentFragment();
    const streetList = state.view === 'vei' && state.street == null;
    let shown;
    if (streetList) {
      const groups = groupStreets(list);
      groups.forEach((g, i) => frag.append(buildStreetTile(g, i)));
      shown = groups.length;
    } else {
      for (const rec of sortList(list)) frag.append(buildTile(rec));
      shown = list.length;
    }
    els.grid.replaceChildren(frag);
    els.grid.classList.toggle('streets', streetList);
    renderPanel(scope, streetList ? list.length : shown);

    const total = state.records.length;
    const active = !!(state.matcher || state.filters.size || state.street != null || state.hideDone);
    els.count.classList.toggle('is-active', active);
    els.count.textContent = streetList
      ? shown + ' ' + plural(shown, 'vei', 'veier') + ' · ' + list.length + ' ' + plural(list.length, 'måler', 'målere')
      : active ? 'Viser ' + shown + ' av ' + total : total + ' målere';

    const noResults = state.records.length > 0 && !shown;
    els.empty.hidden = !noResults;
    if (noResults) {
      els.emptyText.textContent = state.query.trim()
        ? 'Ingen treff for «' + state.query.trim() + '»' + (state.scope !== 'alle' ? ' i ' + SEARCH_IN.find((s) => s.id === state.scope).label.toLowerCase() : '') + '.'
        : state.hideDone && !state.filters.size ? 'Alle målerne her er avlest. 🎉' : 'Ingen målere passer til filteret.';
    }

    if (state.flash.size) {
      const ids = [...state.flash];
      setTimeout(() => ids.forEach((id) => state.flash.delete(id)), 50);
    }
  }

  function updateSource() {
    const total = state.records.length;
    const done = state.records.filter((r) => r.done).length;
    let origin;
    if (state.hasStore && state.meta.savedAt) origin = 'Lagret i denne nettleseren ' + formatStamp(state.meta.savedAt);
    else origin = 'Innebygde data' + (state.meta.source ? ' (' + state.meta.source + ')' : '');
    els.source.textContent = origin + ' · ' + total + ' ' + plural(total, 'måler', 'målere') + ' · ' +
      done + ' avlest (' + (total ? Math.round((done / total) * 100) : 0) + ' %)';
    const pending = state.hasStore && state.meta.savedAt && (!state.meta.exportedAt || state.meta.exportedAt < state.meta.savedAt);
    els.exportBtn.classList.toggle('has-dot', !!pending);
    els.exportBtn.title = pending ? 'Det finnes endringer som ikke er eksportert til Excel ennå' : 'Last ned alle data som Excel-fil';
    els.resetCmd.disabled = !state.hasStore || !EMBEDDED;
  }

  function renderAll() {
    updateSource();
    render();
  }

  const vtStyle = document.createElement('style');
  document.head.append(vtStyle);

  function withTransition(update, morphIds) {
    const reduce = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    if (!document.startViewTransition || reduce) {
      update();
      return Promise.resolve();
    }
    vtStyle.textContent = (morphIds || []).filter((id) => id != null).map((id) =>
      '::view-transition-old(tile-' + id + '){animation:vt-fade-out .14s ease-out both;mix-blend-mode:normal}' +
      '::view-transition-new(tile-' + id + '){animation:vt-fade-in .16s ease-out both;mix-blend-mode:normal}'
    ).join('');
    const vt = document.startViewTransition(update);
    return vt.finished.catch(() => {}).then(() => { vtStyle.textContent = ''; });
  }

  function toggle(uid) {
    const opening = state.openId !== uid;
    if (!opening && canPop((s) => s.open === uid)) { history.back(); return; }
    const prev = state.openId;
    if (opening && prev == null) navPush();
    withTransition(() => {
      state.openId = opening ? uid : null;
      for (const pid of [prev, uid]) if (pid != null) replaceTile(pid);
      navReplace();
    }, [prev, uid]).then(() => {
      const li = els.grid.querySelector('.tile[data-uid="' + uid + '"]');
      if (!li) return;
      if (opening) {
        li.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
        const input = li.querySelector('.vm-entry .vm-input');
        const h = li.querySelector('.detail-name');
        if (input && window.matchMedia('(pointer: fine)').matches) input.focus({ preventScroll: true });
        else if (h) h.focus({ preventScroll: true });
      } else {
        const face = li.querySelector('.face');
        if (face) face.focus({ preventScroll: true });
      }
    });
  }

  function scrollToUid(uid) {
    requestAnimationFrame(() => {
      const li = els.grid.querySelector('.tile[data-uid="' + uid + '"]');
      if (li) li.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    });
  }

  /* ---------- Redigering ---------- */

  const EDIT_SECTIONS = [
    { title: 'Eier', fields: [
      { key: 'eier', wide: true, placeholder: 'Etternavn Fornavn eller firmanavn' },
      { key: 'mobil', inputmode: 'tel', placeholder: 'f.eks. 4712345678' },
    ] },
    { title: 'Måler og adresse', cls: 'ed-sec-adr', fields: [
      { key: 'adr', wide: true, placeholder: 'Gatenavn, f.eks. Leinesveien' },
      { key: 'hus', inputmode: 'numeric' },
      { key: 'punkt', inputmode: 'numeric' },
      { key: 'avt', inputmode: 'numeric' },
    ] },
    { title: 'Matrikkel', fields: [
      { key: 'gnr', inputmode: 'numeric' }, { key: 'bnr', inputmode: 'numeric' },
      { key: 'fnr', inputmode: 'numeric' }, { key: 'snr', inputmode: 'numeric' },
    ] },
    { title: 'Andeler', fields: [{ key: 'vann', inputmode: 'numeric' }, { key: 'avlop', inputmode: 'numeric' }] },
    { title: 'Avlesning', fields: [
      { key: 'sist', inputmode: 'decimal' }, { key: 'forbruk', inputmode: 'decimal' }, { key: 'ny', inputmode: 'decimal' },
      { key: 'saldo', inputmode: 'decimal' }, { key: 'kilde', placeholder: 'Sms, Web, Massiv …' },
    ] },
    { title: 'Merknad', fields: [{ key: 'merknad', kind: 'textarea', wide: true, label: 'Merknad', placeholder: 'F.eks. «Måler byttet» eller «Ny eier fra 01.01.2027»' }] },
  ];

  const ed = { mode: null, rec: null, inputs: {} };

  function buildEditorForm() {
    for (const s of EDIT_SECTIONS) {
      const fs = el('fieldset', 'ed-section' + (s.cls ? ' ' + s.cls : ''));
      fs.append(el('legend', null, s.title));
      const grid = el('div', 'ed-grid');
      for (const f of s.fields) {
        const wrap = el('label', 'ed-field' + (f.wide ? ' is-wide' : ''));
        wrap.append(el('span', 'ed-label', f.label || FIELD[f.key].label));
        let input;
        if (f.kind === 'textarea') { input = el('textarea'); input.rows = 2; }
        else { input = el('input'); input.type = 'text'; }
        if (f.inputmode) input.inputMode = f.inputmode;
        if (f.placeholder) input.placeholder = f.placeholder;
        input.id = 'ed-' + f.key;
        input.name = f.key;
        input.autocomplete = 'off';
        const hint = el('span', 'ed-hint');
        hint.id = 'ed-' + f.key + '-hint';
        wrap.append(input, hint);
        ed.inputs[f.key] = input;
        grid.append(wrap);
      }
      fs.append(grid);
      els.editorBody.append(fs);
    }
    const updateKeyHint = () => {
      const vals = MATR.map((k) => ed.inputs[k].value.trim());
      setHint('snr', vals.every((v) => /^\d+$/.test(v)) ? 'KEY blir ' + vals.join('/') : '');
    };
    MATR.forEach((k) => ed.inputs[k].addEventListener('input', updateKeyHint));
    ed.updateKeyHint = updateKeyHint;
  }

  function setHint(key, text, isError) {
    const h = document.getElementById('ed-' + key + '-hint');
    if (!h) return;
    h.textContent = text || '';
    h.classList.toggle('is-error', !!isError);
    const input = ed.inputs[key];
    if (input) input.setAttribute('aria-invalid', isError ? 'true' : 'false');
  }

  const toInput = (v) => (v == null ? '' : typeof v === 'number' ? String(v).replace('.', ',') : String(v));

  function openEditor({ mode, rec, prefill }) {
    ed.mode = mode;
    ed.rec = rec || null;
    const v = rec ? rec.v : Object.assign(emptyValues(), prefill || {});
    els.editor.classList.toggle('is-create', mode === 'new');
    els.editorTitle.textContent = mode === 'new' ? 'Ny måler' : 'Rediger måler';
    els.editorSub.textContent = mode === 'new'
      ? 'Fyll inn eier, adresse og numre. Ny stand kan registreres senere.'
      : [rec.eierText, rec.adrText, rec.v.avt != null ? 'Avtale ' + rec.v.avt : ''].filter(Boolean).join(' · ');
    for (const f of FIELDS) {
      const input = ed.inputs[f.key];
      if (!input) continue;
      input.value = f.key === 'adr' ? normText(v.adr) : isDashes(v[f.key]) ? '' : toInput(v[f.key]);
      setHint(f.key, '');
    }
    ed.inputs.merknad.value = rec ? rec.merknad || '' : '';
    setHint('eier', mode === 'edit' ? 'Ved nytt navn noteres tidligere eier automatisk i merknaden.' : '');
    ed.updateKeyHint();
    els.clearBtn.hidden = mode === 'new' || !rec.done;
    els.deleteBtn.hidden = mode === 'new';
    els.saveBtn.textContent = mode === 'new' ? 'Opprett' : 'Lagre';
    setMoreMenu(false);
    setMenu(false);
    els.editor.showModal();
    els.editorBody.scrollTop = 0;
    if (!window.matchMedia('(pointer: coarse)').matches) requestAnimationFrame(() => ed.inputs.eier.focus());
  }

  const closeEditor = () => { if (els.editor.open) els.editor.close(); };

  function readForm() {
    const out = {};
    let firstError = null;
    const fail = (key, msg) => { setHint(key, msg, true); if (!firstError) firstError = key; };
    for (const f of FIELDS) {
      if (f.key === 'key') continue;
      const raw = ed.inputs[f.key].value.trim();
      const old = ed.rec ? ed.rec.v[f.key] : null;
      if (!raw) { out[f.key] = isDashes(old) ? old : null; continue; }
      if (isDashes(raw)) { out[f.key] = old != null ? old : raw; continue; }
      if (f.kind === 'phone') {
        const digits = raw.replace(/[\s\-()]/g, '');
        out[f.key] = /^\+?\d{5,15}$/.test(digits) ? Number(digits.replace('+', '')) : raw;
        continue;
      }
      if (f.kind === 'int' || f.kind === 'reading') {
        const n = parseNumber(raw);
        if (n == null) {
          // Tekst som «Ukjent» i forrige stand/forbruk beholdes uendret.
          if (f.kind === 'reading' && f.key !== 'ny' && raw === String(old)) { out[f.key] = old; continue; }
          fail(f.key, 'Skriv et tall.');
          continue;
        }
        if (f.kind === 'int' && !Number.isInteger(n)) { fail(f.key, 'Skriv et helt tall.'); continue; }
        out[f.key] = n;
        continue;
      }
      out[f.key] = raw;
    }
    out.key = MATR.every((k) => isNum(out[k])) ? MATR.map((k) => out[k]).join('/') : (ed.rec ? ed.rec.v.key : null);
    if (isBlank(out.eier) && isBlank(out.adr) && !isNum(out.avt)) fail('eier', 'Fyll inn minst eier, adresse eller avtalenr.');
    return { values: out, merknad: ed.inputs.merknad.value.trim(), firstError };
  }

  function saveEditor() {
    const form = readForm();
    if (form.firstError) { ed.inputs[form.firstError].focus(); return; }

    if (ed.mode === 'new') {
      const rec = mutate('Ny måler er opprettet.', (now) => {
        const r = derive({ uid: state.nextUid++, v: Object.assign(emptyValues(), form.values), avlest: isNum(form.values.ny) ? now : null, merknad: form.merknad, changed: now });
        state.records.push(r);
        state.flash.add(r.uid);
        state.filters.clear();
        if (state.view === 'vei') state.street = r.streetKey;
        return r;
      });
      closeEditor();
      if (state.matcher && !state.matcher.test(rec)) { els.search.value = ''; onSearch(); }
      scrollToUid(rec.uid);
      return;
    }

    const rec = ed.rec;
    mutate('Endringene for ' + recordName(rec) + ' er lagret.', (now) => {
      const oldOwner = rec.eierText;
      const oldNy = rec.v.ny;
      rec.v = Object.assign(emptyValues(), form.values);
      rec.merknad = form.merknad;
      // Ny eier: noter tidligere eier i merknaden.
      const newOwner = normText(rec.v.eier);
      if (oldOwner && newOwner && newOwner !== oldOwner && !rec.merknad.includes(oldOwner)) {
        const line = 'Eier endret fra «' + oldOwner + '» ' + formatDay(now) + '.';
        rec.merknad = rec.merknad ? line + '\n' + rec.merknad : line;
      }
      if (!isNum(rec.v.ny)) rec.avlest = null;
      else if (rec.v.ny !== oldNy) rec.avlest = now;
      rec.changed = now;
      derive(rec);
      state.flash.add(rec.uid);
      if (state.view === 'vei' && state.street != null && rec.streetKey !== state.street) state.street = rec.streetKey;
    });
    closeEditor();
    scrollToUid(rec.uid);
  }

  function clearReading() {
    const rec = ed.rec;
    if (!rec) return;
    mutate('Avlesningen for ' + recordName(rec) + ' er nullstilt.', (now) => {
      rec.v.ny = null;
      rec.avlest = null;
      rec.changed = now;
      derive(rec);
      state.flash.add(rec.uid);
    });
    closeEditor();
  }

  function removeRecord() {
    const rec = ed.rec;
    if (!rec) return;
    mutate(recordName(rec) + ' er slettet.', () => {
      state.records = state.records.filter((r) => r !== rec);
      if (state.openId === rec.uid) state.openId = null;
    });
    closeEditor();
  }

  /* ---------- Valg av felt på kortene ---------- */

  function buildShowMenu() {
    els.showMenu.replaceChildren();
    for (const o of SHOW_OPTIONS) {
      const label = el('label', 'menu-item');
      const cb = el('input');
      cb.type = 'checkbox';
      cb.value = o.id;
      cb.checked = state.show.includes(o.id);
      cb.addEventListener('change', () => {
        const next = SHOW_OPTIONS.map((x) => x.id).filter((id) => (id === o.id ? cb.checked : state.show.includes(id)));
        if (!next.length) { cb.checked = true; return; }
        withTransition(() => {
          state.show = next;
          savePref('show', next);
          updateShowValue();
          render();
        });
      });
      label.append(cb, el('span', 'menu-check'), el('span', null, o.label));
      els.showMenu.append(label);
    }
    els.showMenu.append(el('p', 'menu-hint', 'Forrige og ny målerstand vises alltid.'));
    updateShowValue();
  }

  function updateShowValue() {
    const chosen = SHOW_OPTIONS.filter((o) => state.show.includes(o.id));
    els.showValue.textContent = chosen.length <= 2 ? chosen.map((o) => o.label).join(' + ') : chosen.length + ' felt';
  }

  function setMenu(open) {
    els.showMenu.hidden = !open;
    els.showBtn.setAttribute('aria-expanded', String(open));
    if (open) {
      const first = els.showMenu.querySelector('input');
      if (first) first.focus();
    }
  }

  function setMoreMenu(open) {
    els.moreMenu.hidden = !open;
    els.moreBtn.setAttribute('aria-expanded', String(open));
    if (open) {
      const first = els.moreMenu.querySelector('button:not(:disabled)');
      if (first) first.focus();
    }
  }

  /* ---------- Melding ---------- */

  let toastTimer = null;
  function toast(msg, opts) {
    els.toast.replaceChildren(el('span', null, msg));
    if (opts && opts.action) {
      const b = el('button', 'toast-action', opts.action);
      b.type = 'button';
      b.addEventListener('click', () => {
        els.toast.classList.remove('is-visible');
        opts.run();
      });
      els.toast.append(b);
    }
    els.toast.classList.add('is-visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => els.toast.classList.remove('is-visible'), (opts && opts.ms) || 2600);
  }

  /* ---------- Hendelser ---------- */

  function onSearch() {
    const before = state.query.trim();
    state.query = els.search.value;
    state.confirm = null;
    render();
    if (!before && state.query.trim()) navPush();
    else navReplace();
  }

  els.search.addEventListener('input', onSearch);
  // Enter i søket: gå rett til feltet for ny stand når det bare er ett treff.
  els.search.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter') return;
    const inputs = els.grid.querySelectorAll('.vm-tile .vm-input');
    const tiles = els.grid.querySelectorAll('.vm-tile');
    if (tiles.length === 1 && inputs.length === 1) {
      e.preventDefault();
      inputs[0].focus();
    }
  });

  SEARCH_IN.forEach((s) => {
    const o = el('option', null, s.label);
    o.value = s.id;
    els.scope.append(o);
  });
  els.scope.value = state.scope;
  els.scope.addEventListener('change', () => {
    state.scope = els.scope.value;
    savePref('scope', state.scope);
    const ph = { alle: 'Søk: navn, avtalenr., 21/151 …', eier: 'Søk på eier (navn) …', key: 'Gnr/Bnr/Fnr/Snr, f.eks. 21/151', adr: 'Søk på adresse …' };
    els.search.placeholder = ph[state.scope] || 'Skriv ' + SEARCH_IN.find((s) => s.id === state.scope).label.toLowerCase() + ' …';
    onSearch();
    els.search.focus();
  });

  els.searchClear.addEventListener('click', () => {
    clearSearch();
    els.search.focus();
  });

  els.clearSearch.addEventListener('click', () => {
    els.search.value = '';
    state.filters.clear();
    if (state.hideDone && !state.query) { state.hideDone = false; els.hideDone.checked = false; savePref('hideDone', false); }
    onSearch();
    els.search.focus();
  });

  els.showBtn.addEventListener('click', () => setMenu(els.showMenu.hidden));
  els.moreBtn.addEventListener('click', () => setMoreMenu(els.moreMenu.hidden));
  document.addEventListener('click', (e) => {
    if (!els.showMenu.hidden && !e.target.closest('.show-picker')) setMenu(false);
    if (!els.moreMenu.hidden && !e.target.closest('.more')) setMoreMenu(false);
  });

  els.sort.value = state.sort;
  els.sort.addEventListener('change', () => {
    withTransition(() => {
      state.sort = els.sort.value;
      savePref('sort', state.sort);
      render();
    });
  });

  els.hideDone.checked = !!state.hideDone;
  els.hideDone.addEventListener('change', () => {
    state.hideDone = els.hideDone.checked;
    savePref('hideDone', state.hideDone);
    render();
  });

  els.viewAlle.addEventListener('click', () => setView('alle'));
  els.viewVei.addEventListener('click', () => setView('vei'));
  els.addBtn.addEventListener('click', () => {
    let prefill = {};
    if (state.view === 'vei' && state.street != null) {
      const any = state.records.find((r) => r.streetKey === state.street && r.streetKey !== '~');
      if (any) prefill = { adr: normText(any.v.adr) };
    }
    openEditor({ mode: 'new', prefill });
  });

  els.exportBtn.addEventListener('click', exportExcel);
  els.importBtn.addEventListener('click', () => els.fileInput.click());
  els.pickBtn.addEventListener('click', () => els.fileInput.click());
  els.fileInput.addEventListener('change', () => {
    loadFile(els.fileInput.files[0]);
    els.fileInput.value = '';
  });
  els.resetCmd.addEventListener('click', () => {
    setMoreMenu(false);
    if (!EMBEDDED) return;
    if (!confirm('Alle endringer og avlesninger som er gjort i denne nettleseren, forkastes, og de innebygde dataene lastes inn på nytt. Fortsette?')) return;
    state.undo.push(snapshot());
    applyData(EMBEDDED);
    state.openId = null;
    state.street = null;
    clearStore();
    renderAll();
    toast('De innebygde dataene er lastet inn på nytt.', { action: 'Angre', run: undo, ms: 8000 });
  });

  els.editorForm.addEventListener('submit', (e) => { e.preventDefault(); saveEditor(); });
  els.cancelBtn.addEventListener('click', closeEditor);
  els.editorClose.addEventListener('click', closeEditor);
  els.clearBtn.addEventListener('click', clearReading);
  els.deleteBtn.addEventListener('click', removeRecord);
  els.editor.addEventListener('click', (e) => { if (e.target === els.editor) closeEditor(); });

  document.addEventListener('keydown', (e) => {
    if (els.editor.open) return;
    if (e.key === 'Escape') {
      if (!els.showMenu.hidden) { setMenu(false); els.showBtn.focus(); return; }
      if (!els.moreMenu.hidden) { setMoreMenu(false); els.moreBtn.focus(); return; }
      goBack();
      return;
    }
    const typing = /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName);
    if (e.key === '/' && !typing && !e.ctrlKey && !e.metaKey) {
      e.preventDefault();
      els.search.focus();
      els.search.select();
    }
  });

  let dragDepth = 0;
  window.addEventListener('dragenter', (e) => {
    if (!e.dataTransfer || !Array.from(e.dataTransfer.types).includes('Files')) return;
    dragDepth++;
    document.body.classList.add('is-dragging');
  });
  window.addEventListener('dragleave', () => {
    dragDepth = Math.max(0, dragDepth - 1);
    if (!dragDepth) document.body.classList.remove('is-dragging');
  });
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => {
    e.preventDefault();
    dragDepth = 0;
    document.body.classList.remove('is-dragging');
    const file = e.dataTransfer && e.dataTransfer.files[0];
    if (file) loadFile(file);
  });

  if ('ResizeObserver' in window) {
    new ResizeObserver(() => {
      document.documentElement.style.setProperty('--toolbar-h', els.toolbar.offsetHeight + 'px');
    }).observe(els.toolbar);
  }

  buildShowMenu();
  buildEditorForm();
  try { EMBEDDED = JSON.parse(document.getElementById('payload').textContent); } catch (e) { EMBEDDED = null; }
  init().then(() => {
    updateSource();
    navReplace();
  });

  // For testing og feilsøking.
  window.__vann = { snapshot: () => JSON.parse(snapshot()), recordsFromSheet };
})();
