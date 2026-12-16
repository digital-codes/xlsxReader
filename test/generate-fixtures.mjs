// Generates the sheet-resolution regression fixtures in assets/.
// Run: node test/generate-fixtures.mjs   (from the repo root)
// The generated .xlsx files are committed alongside this script; rerun only
// when changing the fixture layout deliberately.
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

async function writeFixture(filename, builder) {
  const zip = new JSZip();
  builder(zip);
  const buffer = await zip.generateAsync({ type: 'nodebuffer' });
  fs.writeFileSync(path.join(assetsDir, filename), buffer);
  console.log('wrote assets/' + filename, buffer.length, 'bytes');
}

// Distinct content per sheet so a wrong-part resolution is detectable.
const ALPHA = 'Alpha';
const BETA = 'Beta';

await writeFixture('mismatched-sheetids.xlsx', (zip) => {
  // sheetId 2/3 with parts sheet1.xml/sheet3.xml: the legacy sheetId-derived
  // name for "Sheet Alpha" (sheet2.xml) does not exist in the package.
  zip.file('xl/workbook.xml', workbookXml([
    { name: 'Sheet Alpha', sheetId: 2, rId: 'rId1' },
    { name: 'Sheet Beta', sheetId: 3, rId: 'rId2' },
  ]));
  zip.file('xl/_rels/workbook.xml.rels', relsXml([
    { id: 'rId1', target: 'worksheets/sheet1.xml' },
    { id: 'rId2', target: 'worksheets/sheet3.xml' },
  ]));
  zip.file('xl/worksheets/sheet1.xml', sheetXml([[ALPHA + ' H1'], [ALPHA + ' R1C1']]));
  zip.file('xl/worksheets/sheet3.xml', sheetXml([[BETA + ' H1'], [BETA + ' R1C1']]));
});

await writeFixture('pack-absolute-target.xlsx', (zip) => {
  // Some writers emit pack-absolute relationship targets.
  zip.file('xl/workbook.xml', workbookXml([{ name: 'AbsTarget', sheetId: 1, rId: 'rId1' }]));
  zip.file('xl/_rels/workbook.xml.rels', relsXml([
    { id: 'rId1', target: '/xl/worksheets/sheet1.xml' },
  ]));
  zip.file('xl/worksheets/sheet1.xml', sheetXml([['Abs H1'], ['Abs R1C1']]));
});

await writeFixture('no-rels-fallback.xlsx', (zip) => {
  // Package without xl/_rels/workbook.xml.rels: must fall back to the legacy
  // sheetId-derived part name.
  zip.file('xl/workbook.xml', workbookXml([{ name: 'Fallback', sheetId: 1 }]));
  zip.file('xl/worksheets/sheet1.xml', sheetXml([['Legacy H1'], ['Legacy R1C1']]));
});
