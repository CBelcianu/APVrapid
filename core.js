// Citirea CSV-ului, adunarea pe specii și calculul sortimentelor. Fără DOM, fără Excel.
(function (root) {
  'use strict';

  // Ordinea, abrevierile și etichetele sunt cele din „5. MODEL SORTIMENTATIE APV.xls”.
  // names: denumirile din CSV recunoscute automat (vezi normalize); restul se aleg de utilizator.
  const SPECIES = [
    { apv: 'BRAD', ab: 'Br', total: 'Total brad', conifer: true, names: ['BRAD'] },
    { apv: 'LARICE', ab: 'La', total: 'Total larice', conifer: true, names: ['LARICE'] },
    { apv: 'MOLID', ab: 'Mo', total: 'Total molid', conifer: true, names: ['MOLID'] },
    { apv: 'PIN', ab: 'Pi', total: 'Total pin silvestru', conifer: true, names: ['PIN', 'PIN SILVESTRU'] },
    { apv: 'FAG', ab: 'Fa', total: 'Total fag', small: 'Lemn CR  Fa (< 24 cm)', names: ['FAG'] },
    { apv: 'GORUN', ab: 'Go', total: 'Total gorun', names: ['GORUN'] },
    { apv: 'STEJAR', ab: 'St', total: 'Total stejar', small: 'Lemn CR St ( < 24 cm)', names: ['STEJAR'] },
    { apv: 'CARPEN', ab: 'Ca', total: 'Total carpen', names: ['CARPEN'] },
    { apv: 'CIRES', ab: 'Ci', total: 'Total cireș', small: 'Lemn rotund Ci < 24 cm', names: ['CIRES'] },
    { apv: 'FRASIN', ab: 'Fr', total: 'Total frasin', small: 'Lemn CR  Fr (< 24 cm)', names: ['FRASIN'] },
    { apv: 'JUGASTRU', ab: 'Ju', total: 'Total jugastru', names: ['JUGASTRU'] },
    { apv: 'MESTEACAN', ab: 'Me', total: 'Total mesteacăn', names: ['MESTEACAN'] },
    { apv: 'PALTIN DE CAMP', ab: 'Pac', total: 'Total paltin de câmp', names: ['PALTIN DE CAMP'] },
    { apv: 'PALTIN DE MUNTE', ab: 'Pam', total: 'Total paltin de munte', names: ['PALTIN DE MUNTE'] },
    { apv: 'SALCAM', ab: 'Sc', total: 'Total salcâm', small: 'Lemn CR Sc ( < 24 cm)', names: ['SALCAM'] },
    { apv: 'SCORUS', ab: 'Sr', total: 'Total scoruș', small: 'Lemn CR Sr < 24 cm', names: ['SCORUS'] },
    { apv: 'SORB', ab: 'Sb', total: 'Total sorb', names: ['SORB'] },
    { apv: 'ULM', ab: 'Ul', total: 'Total ulm de munte', names: ['ULM', 'ULM DE MUNTE'] },
    { apv: 'ANIN', ab: 'Ann', total: 'Total anin negru', names: ['ANIN', 'ANIN NEGRU'] },
    { apv: 'PLOP', ab: 'Plt', total: 'Total plop tremurător', names: ['PLOP', 'PLOP TREMURATOR'] },
    { apv: 'SALCIE', ab: 'Sac', total: 'Total salcie căprească', names: ['SALCIE', 'SALCIE CAPREASCA'] },
    { apv: 'TEI', ab: 'Te', total: 'Total tei', names: ['TEI'] },
  ];

  // Coloana din CSV pentru fiecare coloană din sheetul A.P.V.
  const VOLUMES = {
    B: 'G1', C: 'G2', D: 'G3', E: 'M1', F: 'M2', G: 'M3', H: 'Ls',
    J: 'Coaja (mc)', K: 'Lemn de foc total (mc)', L: 'Varfuri (mc)',
  };
  const CHECKS = { ll: 'Lemn de lucru (mc)', brut: 'Volum brut (mc)' };
  const INFO = ['Ocol', 'Cod UP', 'Denumire APV', 'UA - denumire', 'Tratament', 'Specia'];
  const TOLERANCE = 0.05;

  const normalize = (s) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\([^)]*\)/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase();
  const round = (x) => Math.round(x * 1e6) / 1e6;
  const sum = (xs) => round(xs.reduce((a, b) => a + b, 0));

  class CsvError extends Error {}

  function decode(buffer) {
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(buffer);
    } catch {
      return new TextDecoder('windows-1250').decode(buffer);
    }
  }

  function parseCsv(text) {
    text = text.replace(/^\uFEFF/, '');
    const head = text.split(/\r?\n/, 1)[0];
    // Dacă fișierul a fost salvat din Excel în română, separatorul devine ; și zecimala virgulă.
    const sep = [',', ';', '\t'].sort((a, b) => head.split(b).length - head.split(a).length)[0];
    const rows = [];
    let row = [], cell = '', quoted = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (quoted) {
        if (ch !== '"') cell += ch;
        else if (text[i + 1] === '"') { cell += '"'; i++; }
        else quoted = false;
      } else if (ch === '"') quoted = true;
      else if (ch === sep) { row.push(cell); cell = ''; }
      else if (ch === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
      else if (ch !== '\r') cell += ch;
    }
    if (cell || row.length) { row.push(cell); rows.push(row); }
    return rows.filter((r) => r.some((c) => c.trim()));
  }

  function toNumber(raw, line, column) {
    let s = raw.trim();
    if (!s) return 0;
    if (s.includes(',')) {
      s = s.lastIndexOf(',') > s.lastIndexOf('.') ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
    }
    const n = Number(s);
    if (!Number.isFinite(n) || n < 0) {
      throw new CsvError(`Rândul ${line}, coloana „${column}”: „${raw}” nu este un volum valid.`);
    }
    return n;
  }

  function readApv(text) {
    const [head, ...body] = parseCsv(text);
    if (!head) throw new CsvError('Fișierul este gol.');
    const at = new Map(head.map((h, i) => [h.trim(), i]));
    const missing = [...INFO, ...Object.values(VOLUMES), ...Object.values(CHECKS)].filter((c) => !at.has(c));
    if (missing.length) {
      throw new CsvError(`Nu pare să fie exportul CSV al unui APV. Lipsesc coloanele: ${missing.join(', ')}.`);
    }
    if (!body.length) throw new CsvError('Fișierul are doar antetul, fără nicio specie.');

    const rows = body.map((cells, i) => {
      const get = (c) => (cells[at.get(c)] ?? '').trim();
      const num = (c) => toNumber(get(c), i + 2, c);
      const pick = (map) => Object.fromEntries(Object.entries(map).map(([k, c]) => [k, num(c)]));
      return { info: Object.fromEntries(INFO.map((c) => [c, get(c)])), v: pick(VOLUMES), check: pick(CHECKS) };
    });
    const apvs = [...new Set(rows.map((r) => r.info['Denumire APV']))];
    if (apvs.length > 1) {
      throw new CsvError(`Fișierul conține mai multe APV-uri: ${apvs.join('; ')}. Încarcă un CSV cu un singur APV.`);
    }
    return { rows, header: readHeader(rows) };
  }

  function readHeader(rows) {
    const first = rows[0].info;
    const distinct = (c) => [...new Set(rows.map((r) => r.info[c]))].filter(Boolean);
    return {
      ocol: first.Ocol.replace(/MANASTIREA CASIN/i, 'M. CAȘIN'),
      partida: (first['Denumire APV'].match(/^\s*(\d+)/) || ['', first['Denumire APV']])[1],
      up: toRoman(first['Cod UP']),
      ua: joinPlots(distinct('UA - denumire')),
      tratament: distinct('Tratament').join('; '),
    };
  }

  function toRoman(s) {
    let n = Number(s);
    if (!Number.isInteger(n) || n < 1 || n > 89) return s;
    let out = '';
    for (const [v, r] of [[50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']]) {
      while (n >= v) { out += r; n -= v; }
    }
    return out;
  }

  // „28 A”, „28 B”, „30” → „28A,B; 30”
  function joinPlots(plots) {
    const groups = new Map();
    for (const p of plots) {
      const [, no, letter] = p.match(/^(\d+)\s*(.*)$/) || [null, p, ''];
      if (!groups.has(no)) groups.set(no, []);
      if (letter) groups.get(no).push(letter);
    }
    return [...groups].map(([no, letters]) => no + letters.join(',')).join('; ');
  }

  // choices: { denumire din CSV: denumirea din A.P.V. } pentru speciile nerecunoscute.
  function calculate(rows, choices = {}) {
    const byName = new Map(SPECIES.flatMap((s) => s.names.map((n) => [n, s])));
    const byApv = new Map(SPECIES.map((s) => [s.apv, s]));
    const groups = new Map();
    const unknown = new Set();
    for (const r of rows) {
      if (!r.check.brut && !Object.values(r.v).some(Boolean)) continue;
      const name = r.info.Specia;
      const s = byName.get(normalize(name)) || byApv.get(choices[name]);
      if (!byName.has(normalize(name))) unknown.add(name);
      if (!s) continue;
      if (!groups.has(s)) groups.set(s, []);
      groups.get(s).push(r);
    }

    const warnings = [];
    const species = SPECIES.filter((s) => groups.has(s)).map((s) => {
      const list = groups.get(s);
      const v = Object.fromEntries(Object.keys(VOLUMES).map((k) => [k, sum(list.map((r) => r.v[k]))]));
      v.I = sum([v.B, v.C, v.D, v.E, v.F, v.G, v.H]);
      v.M = sum([v.I, v.J, v.K]);
      for (const [key, col, label] of [['I', 'll', 'lemn de lucru'], ['M', 'brut', 'volum brut']]) {
        const expected = sum(list.map((r) => r.check[col]));
        if (Math.abs(expected - v[key]) > TOLERANCE) {
          warnings.push(`${s.apv}: ${label} calculat ${fmt(v[key])} mc, dar în CSV este ${fmt(expected)} mc.`);
        }
      }
      const lost = s.conifer ? ['G', 'M3'] : ['D', 'G3'];
      if (v[lost[0]]) {
        warnings.push(`${s.apv}: ${lost[1]} este ${fmt(v[lost[0]])} mc. Modelul nu ia în calcul ${lost[1]} la ${s.conifer ? 'rășinoase' : 'foioase'}, deci acest volum lipsește din sortimentație.`);
      }
      return { ...s, v, lines: lines(s, v) };
    });
    const totals = species.map((s) => s.lines.at(-1));
    const grand = { label: 'Total general', ...addUp(totals) };
    return {
      species, grand, warnings,
      unknown: [...unknown],
      unresolved: [...unknown].filter((n) => !byApv.has(choices[n])),
      csvTotal: sum(rows.map((r) => r.check.brut)),
    };
  }

  const addUp = (ls) => Object.fromEntries(['ll', 'coaja', 'foc', 'craci', 'total'].map((k) => [k, sum(ls.map((l) => l[k]))]));

  function lines(s, v) {
    const wood = s.conifer
      ? [[`Bușteni gater ${s.ab} > 24 cm`, v.B + v.C, 'B+C'],
        [`Bușteni gater ${s.ab} 18 - 24 cm`, v.D + v.E / 3, 'D+E/3'],
        [`Bile, manele, prăjini ${s.ab}`, (v.E / 3) * 2 + v.F + v.H, 'E/3*2+F+H']]
      : [[`Bușteni gater ${s.ab} > 24 cm`, v.B + v.C, 'B+C'],
        [s.small || `Lemn CR ${s.ab} (< 24 cm)`, v.E + v.F + v.G + v.H, 'E+F+G+H']];
    const out = wood.map(([label, ll, formula]) => {
      const coaja = v.I ? (v.J / v.I) * ll : 0;
      return { label, formula, ll, coaja, foc: 0, craci: 0, total: ll + coaja };
    });
    out.push({ label: `Lemn foc ${s.ab}`, ll: 0, coaja: 0, foc: round(v.K - v.L), craci: 0, total: round(v.K - v.L) });
    out.push({ label: `Crăci ${s.ab}`, ll: 0, coaja: 0, foc: 0, craci: v.L, total: v.L });
    out.push({ label: s.total, ...addUp(out) });
    return out;
  }

  const fmt = (n) => n.toLocaleString('ro-RO', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

  root.Apv = { SPECIES, CsvError, decode, readApv, calculate, fmt };
})(globalThis);
