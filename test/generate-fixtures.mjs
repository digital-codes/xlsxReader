// Generates the regression fixtures in assets/.
// Run: node test/generate-fixtures.mjs   (from the repo root)
// The generated .xlsx files are committed alongside this script; rerun only
// when changing the fixture layout deliberately. New fixtures are added
// alongside the old ones; existing files must keep their exact bytes.
import JSZip from 'jszip';
import fs from 'fs';
import path from 'path';

const assetsDir = path.resolve(process.cwd(), 'assets');

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RELS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WORKSHEET_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';

const workbookXml = (sheets) => `${XML_DECL}
<workbook xmlns="${MAIN_NS}" xmlns:r="${RELS_NS}">
  <sheets>
${sheets.map((s) => `    <sheet name="${s.name}" sheetId="${s.sheetId}"${s.rId ? ` r:id="${s.rId}"` : ''}/>`).join('\n')}
  </sheets>
</workbook>`;

const relsXml = (rels) => `${XML_DECL}
<Relationships xmlns="${PKG_RELS_NS}">
${rels.map((r) => `  <Relationship Id="${r.id}" Type="${WORKSHEET_TYPE}" Target="${r.target}"/>`).join('\n')}
</Relationships>`;

const sheetXml = (cells) => {
  const rows = cells
    .map((row, i) => {
      const cs = row
        .map((v, j) => `        <c r="${String.fromCharCode(65 + j)}${i + 1}" t="inlineStr"><is><t>${v}</t></is></c>`)
        .join('');
      return `      <row r="${i + 1}">${cs}</row>`;
    })
    .join('\n');
  return `${XML_DECL}
<worksheet xmlns="${MAIN_NS}">
  <sheetData>
${rows}
  </sheetData>
</worksheet>`;
};

// Fixed entry timestamp so reruns produce byte-identical files (JSZip would
// otherwise stamp "now" into every entry and churn the committed assets).
const FIXED_DATE = new Date(Date.UTC(2026, 11, 17));

async function writeFixture(filename, builder) {
  const zip = new JSZip();
  const file = (path, data) => zip.file(path, data, { date: FIXED_DATE });
  builder(file);
  const buffer = await zip.generateAsync({ type: 'nodebuffer' });
  fs.writeFileSync(path.join(assetsDir, filename), buffer);
  console.log('wrote assets/' + filename, buffer.length, 'bytes');
}

// Distinct content per sheet so a wrong-part resolution is detectable.
const ALPHA = 'Alpha';
const BETA = 'Beta';

await writeFixture('mismatched-sheetids.xlsx', (file) => {
  // sheetId 2/3 with parts sheet1.xml/sheet3.xml: the legacy sheetId-derived
  // name for "Sheet Alpha" (sheet2.xml) does not exist in the package.
  file('xl/workbook.xml', workbookXml([
    { name: 'Sheet Alpha', sheetId: 2, rId: 'rId1' },
    { name: 'Sheet Beta', sheetId: 3, rId: 'rId2' },
  ]));
  file('xl/_rels/workbook.xml.rels', relsXml([
    { id: 'rId1', target: 'worksheets/sheet1.xml' },
    { id: 'rId2', target: 'worksheets/sheet3.xml' },
  ]));
  file('xl/worksheets/sheet1.xml', sheetXml([[ALPHA + ' H1'], [ALPHA + ' R1C1']]));
  file('xl/worksheets/sheet3.xml', sheetXml([[BETA + ' H1'], [BETA + ' R1C1']]));
});

await writeFixture('pack-absolute-target.xlsx', (file) => {
  // Some writers emit pack-absolute relationship targets.
  file('xl/workbook.xml', workbookXml([{ name: 'AbsTarget', sheetId: 1, rId: 'rId1' }]));
  file('xl/_rels/workbook.xml.rels', relsXml([
    { id: 'rId1', target: '/xl/worksheets/sheet1.xml' },
  ]));
  file('xl/worksheets/sheet1.xml', sheetXml([['Abs H1'], ['Abs R1C1']]));
});

await writeFixture('no-rels-fallback.xlsx', (file) => {
  // Package without xl/_rels/workbook.xml.rels: must fall back to the legacy
  // sheetId-derived part name.
  file('xl/workbook.xml', workbookXml([{ name: 'Fallback', sheetId: 1 }]));
  file('xl/worksheets/sheet1.xml', sheetXml([['Legacy H1'], ['Legacy R1C1']]));
});

// ------- empty-row / empty-column culling fixtures -------

// Low-level cell builders: text cells (incl. whitespace-only text), and
// styled-but-valueless cells (no <v>/<is> child, they must parse as empty).
const cellInline = (ref, text) =>
  `        <c r="${ref}" t="inlineStr"><is><t>${text}</t></is></c>`;
const cellStyledEmpty = (ref) => `        <c r="${ref}" s="1"/>`;
const rowXml = (r, cells) => `      <row r="${r}">${cells}</row>`;

const sheetFromRows = (rows) => `${XML_DECL}
<worksheet xmlns="${MAIN_NS}">
  <sheetData>
${rows.join('\n')}
  </sheetData>
</worksheet>`;

await writeFixture('empty-rows-columns.xlsx', (file) => {
  // Each sheet isolates one culling pattern from the spec.
  file('xl/workbook.xml', workbookXml([
    { name: 'TrailingRows', sheetId: 1, rId: 'rId1' },
    { name: 'Interleaved', sheetId: 2, rId: 'rId2' },
    { name: 'EmptyFirstRow', sheetId: 3, rId: 'rId3' },
    { name: 'StyledHeaderTail', sheetId: 4, rId: 'rId4' },
    { name: 'WideData', sheetId: 5, rId: 'rId5' },
    { name: 'WhitespaceMix', sheetId: 6, rId: 'rId6' },
    { name: 'AllEmpty', sheetId: 7, rId: 'rId7' },
  ]));
  file('xl/_rels/workbook.xml.rels', relsXml([
    { id: 'rId1', target: 'worksheets/sheet1.xml' },
    { id: 'rId2', target: 'worksheets/sheet2.xml' },
    { id: 'rId3', target: 'worksheets/sheet3.xml' },
    { id: 'rId4', target: 'worksheets/sheet4.xml' },
    { id: 'rId5', target: 'worksheets/sheet5.xml' },
    { id: 'rId6', target: 'worksheets/sheet6.xml' },
    { id: 'rId7', target: 'worksheets/sheet7.xml' },
  ]));

  // Trailing rows carry no cells at all (styled sheets often emit them).
  file('xl/worksheets/sheet1.xml', sheetFromRows([
    rowXml(1, cellInline('A1', 'T H1') + cellInline('B1', 'T H2') + cellInline('C1', 'T H3')),
    rowXml(2, cellInline('A2', 'T a1') + cellInline('B2', 'T b1') + cellInline('C2', 'T c1')),
    rowXml(3, ''),
    rowXml(4, ''),
  ]));

  // Valueless rows between data rows must be compacted out, order preserved.
  file('xl/worksheets/sheet2.xml', sheetFromRows([
    rowXml(1, cellInline('A1', 'I H1') + cellInline('B1', 'I H2')),
    rowXml(2, cellInline('A2', 'I a1') + cellInline('B2', 'I b1')),
    rowXml(3, ''),
    rowXml(4, cellInline('A4', 'I a2') + cellInline('B4', 'I b2')),
  ]));

  // The real header sits below empty leading rows: it is promoted to row 0.
  file('xl/worksheets/sheet3.xml', sheetFromRows([
    rowXml(1, ''),
    rowXml(2, cellInline('A2', 'E H1') + cellInline('B2', 'E H2')),
    rowXml(3, cellInline('A3', 'E a1') + cellInline('B3', 'E b1')),
  ]));

  // Header tail holds styled-but-valueless cells, data stops at column B:
  // columns C/D never hold a value and must not appear.
  file('xl/worksheets/sheet4.xml', sheetFromRows([
    rowXml(1, cellInline('A1', 'S H1') + cellInline('B1', 'S H2') + cellStyledEmpty('C1') + cellStyledEmpty('D1')),
    rowXml(2, cellInline('A2', 'S a1') + cellInline('B2', 'S b1')),
    rowXml(3, cellInline('A3', 'S a2') + cellInline('B3', 'S b2')),
  ]));

  // Header row is shorter than the data rows: the wide data columns survive.
  file('xl/worksheets/sheet5.xml', sheetFromRows([
    rowXml(1, cellInline('A1', 'W H1')),
    rowXml(2, cellInline('A2', 'W x') + cellInline('B2', 'W y') + cellInline('C2', 'W z')),
    rowXml(3, cellInline('A3', 'W p') + cellInline('B3', 'W q') + cellInline('C3', 'W r')),
  ]));

  // Whitespace-only values count as empty for row/column decisions but are
  // kept verbatim inside kept rows/columns: B has a non-empty header and
  // whitespace data, C a whitespace header and data, D no header cell at all
  // (kept with null header), E is whitespace everywhere (culled).
  file('xl/worksheets/sheet6.xml', sheetFromRows([
    rowXml(1, cellInline('A1', 'M H1') + cellInline('B1', 'M H2') + cellInline('C1', ' ') + cellInline('E1', ' ')),
    rowXml(2, cellInline('A2', '1') + cellInline('B2', '   ') + cellInline('C2', '3') + cellInline('D2', '9') + cellInline('E2', ' ')),
  ]));

  // No value anywhere in the sheet: the table is empty ([]).
  file('xl/worksheets/sheet7.xml', sheetFromRows([
    rowXml(1, cellStyledEmpty('A1')),
    rowXml(2, cellStyledEmpty('B2')),
  ]));
});
