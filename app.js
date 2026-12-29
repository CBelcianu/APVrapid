(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const form = $('form');
  const { fmt } = Apv;
  const REMEMBERED = ['sef', 'intocmit'];
  let rows = null;     // rândurile din CSV
  let result = null;   // calculul curent
  let choices = {};    // specii nerecunoscute → specia din model

  const storage = {
    get(k) { try { return localStorage.getItem(`apv.${k}`) || ''; } catch { return ''; } },
    set(k, v) { try { localStorage.setItem(`apv.${k}`, v); } catch { /* stocare blocată: numele nu se țin minte */ } },
  };
  const el = (tag, props = {}, ...children) => {
    const node = Object.assign(document.createElement(tag), props);
    node.append(...children);
    return node;
  };

  async function open(file) {
    $('error').hidden = true;
    try {
      const data = Apv.readApv(Apv.decode(await file.arrayBuffer()));
      rows = data.rows;
      choices = {};
      for (const [k, v] of Object.entries(data.header)) form.elements[k].value = v;
      $('drop').classList.add('loaded');
      $('drop-main').textContent = file.name;
      $('drop-sub').textContent = 'Apasă aici ca să alegi alt fișier.';
      $('work').hidden = false;
      renderUnknown(Apv.calculate(rows).unknown);
      update();
    } catch (e) {
      // Fără date vechi pe ecran: altfel s-ar putea descărca APV-ul anterior.
      rows = result = null;
      $('work').hidden = true;
      $('drop').classList.remove('loaded');
      $('drop-main').textContent = 'Alege fișierul CSV al APV-ului';
      $('drop-sub').textContent = 'sau trage-l aici. Fișierul rămâne pe calculatorul tău.';
      showError(e instanceof Apv.CsvError ? e.message : `Fișierul „${file.name}” nu a putut fi citit. (${e.message})`);
    }
  }

  function showError(message) {
    $('error').textContent = message;
    $('error').hidden = false;
  }

  function renderUnknown(names) {
    const fields = names.map((name) => {
      const select = el('select', {}, el('option', { value: '', textContent: 'Alege specia din model' }),
        ...Apv.SPECIES.map((s) => el('option', { value: s.apv, textContent: s.apv })));
      select.addEventListener('change', () => { choices[name] = select.value; update(); });
      return el('label', {}, `„${name}” se trece la`, select);
    });
    $('unknown').replaceChildren(el('fieldset', {}, el('legend', { textContent: 'Specii care nu sunt în model' }), ...fields));
    $('unknown').hidden = !names.length;
  }

  function update() {
    result = Apv.calculate(rows, choices);
    renderStatus();
    renderTable();
    $('download').disabled = result.unresolved.length > 0;
    updateFilename();
  }

  function renderStatus() {
    const { unresolved, warnings, grand, csvTotal } = result;
    const box = $('status');
    box.classList.toggle('bad', unresolved.length > 0 || warnings.length > 0);
    if (unresolved.length) {
      box.replaceChildren(el('strong', { textContent: 'Mai e nevoie de un pas' }),
        `Alege mai jos unde se trec: ${unresolved.join(', ')}.`);
    } else if (warnings.length) {
      box.replaceChildren(el('strong', { textContent: 'Verifică înainte de folosire' }),
        el('ul', {}, ...warnings.map((w) => el('li', { textContent: w }))));
    } else {
      box.replaceChildren(el('strong', { textContent: `Total general: ${fmt(grand.total)} mc` }),
        `Se potrivește cu volumul brut din CSV (${fmt(csvTotal)} mc).`);
    }
  }

  function renderTable() {
    const row = (line, cls) => el('tr', { className: cls }, el('th', { scope: 'row', textContent: line.label }),
      ...['ll', 'coaja', 'foc', 'craci', 'total'].map((k) =>
        el('td', { className: line[k] ? '' : 'zero', textContent: fmt(line[k]) })));
    $('rows').replaceChildren(
      ...result.species.flatMap((s) => s.lines.map((l, i) => row(l, i === s.lines.length - 1 ? 'sub' : ''))),
      row(result.grand, 'grand'));
  }

  const filename = () => `SORTIMENTATIE APV ${form.elements.partida.value.trim().replace(/[\\/:*?"<>|]/g, '-')}.xlsx`;
  function updateFilename() { $('filename').textContent = filename(); }

  async function download() {
    const header = Object.fromEntries([...new FormData(form)].map(([k, v]) => [k, v.trim()]));
    const buffer = await buildWorkbook(result, header).xlsx.writeBuffer();
    const url = URL.createObjectURL(new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const a = el('a', { href: url, download: filename() });
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }

  $('file').addEventListener('change', (e) => {
    const [file] = e.target.files;
    e.target.value = ''; // permite reîncărcarea aceluiași fișier
    if (file) open(file);
  });
  addEventListener('dragover', (e) => { e.preventDefault(); $('drop').classList.add('over'); });
  addEventListener('dragleave', (e) => { if (!e.relatedTarget) $('drop').classList.remove('over'); });
  addEventListener('drop', (e) => {
    e.preventDefault();
    $('drop').classList.remove('over');
    const [file] = e.dataTransfer.files;
    if (file) open(file);
  });
  form.elements.partida.addEventListener('input', updateFilename);
  for (const k of REMEMBERED) {
    form.elements[k].value = storage.get(k);
    form.elements[k].addEventListener('input', (e) => storage.set(k, e.target.value));
  }
  form.addEventListener('submit', (e) => {
    e.preventDefault();
    download().catch((err) => showError(`Fișierul Excel nu a putut fi creat. (${err.message})`));
  });
})();
