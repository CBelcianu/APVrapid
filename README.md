# Sortimentație APV

Pagină statică: încarci CSV-ul unui APV și descarci `SORTIMENTATIE APV <partida>.xlsx`, cu sheeturile
`A.P.V.` și `Sortimente` (formule active). Totul rulează în browser; fișierele nu sunt trimise nicăieri.

- `core.js`: citirea CSV-ului, lista celor 22 de specii și calculul
- `workbook.js`: fișierul Excel (formule și formatare)
- `app.js`, `index.html`, `style.css`: pagina
- `vendor/exceljs.min.js`: ExcelJS 4.4.0 (MIT)
- `despre.html`: informații despre proiect și confidențialitate

Proiect personal, fără legătură oficială cu Romsilva. Licență: [MIT](LICENSE).

Nu are pas de build. Pe GitHub Pages: Settings → Pages → Deploy from a branch → `main`, `/ (root)`.
Nu pune în repository CSV-uri sau sortimentații reale: site-ul și repository-ul pot fi publice.
