// Construiește fișierul Excel (sheeturile A.P.V. și Sortimente) cu aceleași formule și același aspect ca modelul.
(function (root) {
  'use strict';
  const FIRST_APV_ROW = 5;
  const M = 'medium', T = 'thin';

  function put(ws, ref, value, { size, bold = false, h, v = 'bottom', wrap = false, shrink = false, nf, bd } = {}) {
    const c = ws.getCell(ref);
    if (value !== undefined) c.value = value;
    c.font = { name: 'Calibri', size, bold };
    c.alignment = { horizontal: h, vertical: v, wrapText: wrap, shrinkToFit: shrink };
    if (nf) c.numFmt = nf;
    if (bd) {
      const side = (s) => (s ? { style: s } : undefined);
      c.border = { left: side(bd[0]), right: side(bd[1]), top: side(bd[2]), bottom: side(bd[3]) };
    }
  }
  const calc = (formula, result) => ({ formula, result });

  function apvSheet(wb, result) {
    const ws = wb.addWorksheet('A.P.V.', {
      pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0,
        margins: { left: 0.58, right: 0.28, top: 1, bottom: 1, header: 0.5, footer: 0.5 } },
    });
    ws.getColumn('A').width = 17;
    for (const c of 'BCDEFGHIJKL') ws.getColumn(c).width = 7.7;
    ws.getColumn('M').width = 12.6;

    const head = { size: 10, bold: true, h: 'center' };
    const names = ['SPECIA', 'G1', 'G2', 'G3', 'M1', 'M2', 'M3', 'S', 'L.L.', 'COAJA', 'L.FOC', undefined, 'VOLUM BRUT'];
    names.forEach((n, i) => {
      const c = String.fromCharCode(65 + i);
      put(ws, `${c}3`, n, { ...head, bd: [M, M, M, 'KL'.includes(c) ? M : null] });
      put(ws, `${c}4`, { K: 'TOTAL', L: 'CRACI' }[c], { ...head, bd: [M, M, null, M] });
    });
    ws.mergeCells('K3:L3');

    const values = new Map(result.species.map((s) => [s.apv, s.v]));
    const sums = {};
    const last = FIRST_APV_ROW + root.Apv.SPECIES.length - 1;
    root.Apv.SPECIES.forEach((s, i) => {
      const r = FIRST_APV_ROW + i;
      const v = values.get(s.apv) || {};
      put(ws, `A${r}`, s.apv, { size: 10, bd: [M, T, T, T] });
      for (const c of 'BCDEFGHIJKLM') {
        let value = v[c] || undefined;
        if (c === 'I') value = calc(`SUM(B${r}:H${r})`, v.I || 0);
        if (c === 'M') value = calc([...'BCDEFGHJK'].map((x) => x + r).join('+'), v.M || 0);
        put(ws, `${c}${r}`, value, { size: 10, nf: '0.00', bd: [T, c === 'M' ? M : T, T, T] });
        sums[c] = (sums[c] || 0) + (v[c] || 0);
      }
    });
    put(ws, `A${last + 1}`, 'TOTAL', { size: 10, bold: true, bd: [M, M, M, M] });
    for (const c of 'BCDEFGHIJKLM') {
      put(ws, `${c}${last + 1}`, calc(`SUM(${c}${FIRST_APV_ROW}:${c}${last})`, sums[c]),
        { size: 10, bold: true, nf: '0.00', bd: [M, M, M, M] });
    }
  }

  function sortimenteSheet(wb, result, header) {
    const ws = wb.addWorksheet('Sortimente', {
      properties: { defaultRowHeight: 15.75 },
      pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0,
        margins: { left: 0.9, right: 0.39, top: 0.98, bottom: 0.98, header: 0.5, footer: 0.5 } },
    });
    ws.getColumn('A').width = 28.1;
    ws.getColumn('B').width = 7;
    for (const c of 'CDEF') ws.getColumn(c).width = 10.7;
    ws.getColumn('G').width = 12.6;

    const text = { size: 12 }, strong = { size: 12, bold: true };
    put(ws, 'A1', header.ocol, strong);
    put(ws, 'C3', 'SORTIMENTATIE', { ...text, h: 'center' });
    ws.mergeCells('A4:G4');
    put(ws, 'A4', 'ANEXA1', { ...strong, h: 'center' });
    put(ws, 'C5', 'PARTIDA', { ...strong, h: 'right' });
    put(ws, 'C6', 'UP', { ...strong, h: 'right' });
    put(ws, 'C7', 'u.a.', { ...strong, h: 'right' });
    put(ws, 'D5', /^\d+$/.test(header.partida) ? Number(header.partida) : header.partida, { ...strong, h: 'right', nf: '0' });
    put(ws, 'D6', header.up, { ...strong, h: 'right' });
    put(ws, 'D7', header.ua, { ...strong, h: 'right' });
    ws.mergeCells('E7:F7');
    put(ws, 'E7', header.tratament, { size: 10, h: 'right', shrink: true });
    put(ws, 'G7', 'mc', { ...text, h: 'right' });

    const box = [M, M, M, M];
    for (const c of 'ABCDEFG') {
      put(ws, `${c}8`, undefined, { ...text, h: 'center', v: 'middle', wrap: true, bd: box });
      put(ws, `${c}9`, { C: 'L.L.', D: 'Coaja', E: 'Lemn foc', F: 'Crăci', G: 'TOTAL' }[c],
        { ...text, h: 'center', v: 'middle', wrap: true, bd: box });
    }
    ws.getCell('A8').value = 'Denumire produs';
    ws.getCell('B8').value = 'U.M.';
    ws.getCell('C8').value = 'Cantitate A.P.V';
    ws.mergeCells('A8:A9');
    ws.mergeCells('B8:B9');
    ws.mergeCells('C8:G8');
    [...'ABCDEFG'].forEach((c, i) => {
      put(ws, `${c}10`, i, { ...strong, h: 'center', nf: '0', bd: [c === 'A' ? M : T, c === 'G' ? M : T, M, M] });
    });

    const cols = { C: 'll', D: 'coaja', E: 'foc', F: 'craci' };
    const writeRow = (r, line, cells, style, borders) => {
      put(ws, `A${r}`, line.label, { ...style, bd: borders('A') });
      put(ws, `B${r}`, 'mc', { ...style, h: 'center', bd: borders('B') });
      for (const [c, value] of Object.entries(cells)) {
        put(ws, `${c}${r}`, value, { ...style, h: 'center', nf: '0.00', bd: borders(c) });
      }
      put(ws, `G${r}`, calc(`SUM(C${r}:F${r})`, line.total), { ...style, h: 'center', nf: '0.00', bd: borders('G') });
    };

    let r = 11;
    const totalRows = [];
    for (const s of result.species) {
      const a = FIRST_APV_ROW + root.Apv.SPECIES.findIndex((x) => x.apv === s.apv);
      const ref = (c) => `'A.P.V.'!${c}${a}`;
      const start = r;
      s.lines.slice(0, -1).forEach((line) => {
        const cells = { C: 0, D: 0, E: 0, F: 0 };
        if (line.formula) {
          cells.C = calc(line.formula.replace(/[A-H]/g, ref), line.ll);
          // Fără lemn de lucru, raportul coajă / L.L. ar da #DIV/0!.
          if (s.v.I) cells.D = calc(`${ref('J')}/${ref('I')}*Sortimente!C${r}`, line.coaja);
        } else if (line.label.startsWith('Lemn foc')) cells.E = calc(`${ref('K')}-${ref('L')}`, line.foc);
        else cells.F = calc(`${ref('L')}+0`, line.craci);
        writeRow(r, line, cells, text, (c) => [c === 'A' ? M : T, c === 'G' ? M : T, T, T]);
        r++;
      });
      const line = s.lines.at(-1);
      const cells = Object.fromEntries(Object.entries(cols).map(([c, k]) => [c, calc(`SUM(${c}${start}:${c}${r - 1})`, line[k])]));
      writeRow(r, line, cells, strong, (c) => ['AB'.includes(c) ? M : T, 'ABG'.includes(c) ? M : T, M, M]);
      totalRows.push(r++);
    }
    const cells = Object.fromEntries(Object.entries(cols).map(([c, k]) => [c, calc(totalRows.map((x) => c + x).join('+'), result.grand[k])]));
    writeRow(r, result.grand, cells, strong, () => box);

    put(ws, `A${r + 3}`, 'ȘEF OCOL,', { ...text, h: 'center' });
    put(ws, `A${r + 4}`, header.sef, { ...text, h: 'center' });
    put(ws, `E${r + 3}`, 'ÎNTOCMIT,', { ...text, h: 'center' });
    ws.mergeCells(`D${r + 4}:F${r + 4}`);
    put(ws, `D${r + 4}`, header.intocmit, { ...text, h: 'center' });
    for (let i = 1; i <= r + 4; i++) ws.getRow(i).height = 15.75;
  }

  root.buildWorkbook = function (result, header) {
    const wb = new root.ExcelJS.Workbook();
    apvSheet(wb, result);
    sortimenteSheet(wb, result, header);
    wb.views = [{ activeTab: 1, firstSheet: 0, visibility: 'visible' }];
    wb.calcProperties.fullCalcOnLoad = true;
    return wb;
  };
})(globalThis);
