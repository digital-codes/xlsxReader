import JSZip from 'jszip';

async function getWorksheetNames(input: Blob | ArrayBuffer): Promise<string[]> {
    const zip = new JSZip();
    const buffer = input instanceof Blob ? await input.arrayBuffer() : input; // Convert Blob to ArrayBuffer if needed
    const zipContent = await zip.loadAsync(buffer);

    const workbookXML = await zipContent.file('xl/workbook.xml')?.async('string');
    if (!workbookXML) throw new Error('Workbook metadata not found.');
    //console.log("XML:",workbookXML)
    const parser = new DOMParser();
    const workbookDoc = parser.parseFromString(workbookXML, 'application/xml');
    const sheets = workbookDoc.getElementsByTagName('sheet');

    const sheetNames: string[] = [];
    for (let i = 0; i < sheets.length; i++) {
        const sheet = sheets[i];
        const name = sheet.getAttribute('name');
        if (name) sheetNames.push(name);
    }

    return sheetNames;
}


const getColumnIndex = (cellRef: string): number => {
    const match = cellRef.match(/[A-Z]+/);
    if (!match) return -1;
    const letters = match[0];
    let colNum = 0;
    for (let i = 0; i < letters.length; i++) {
        colNum = colNum * 26 + (letters.charCodeAt(i) - 64);
    }
    return colNum - 1; // zero-based index
};

const parseSheetData = (rows: HTMLCollectionOf<Element>, sharedStrings: string[]): any[][] => {
    const sheetData: any[][] = [];

    // take the first row as header
    const headerRow = rows[0];
    const headerCells = headerRow.getElementsByTagName('c');
    const expectedColumnCount = headerCells.length;
    const header: string[] = [];
    for (let j = 0; j < headerCells.length; j++) {
        const cell = headerCells[j];
        const cellRef = cell.getAttribute('r');
        if (!cellRef) continue;
        const colIndex = getColumnIndex(cellRef);
        const type = cell.getAttribute('t');
        const valueElement = cell.getElementsByTagName('v')[0];
        let value: any = valueElement ? valueElement.textContent : null;
        if (type === 's' && value !== null) {
            const sharedIndex = parseInt(value, 10);
            value = sharedStrings[sharedIndex] || null;
        } else if (type === 'inlineStr') {
            const inlineStrElement = cell.getElementsByTagName('t')[0];
            value = inlineStrElement ? inlineStrElement.textContent : null;
        }
        if (colIndex >= 0 && colIndex < expectedColumnCount) {
            header[colIndex] = value;
        }
    }
    sheetData.push(header);

    for (let i = 1; i < rows.length; i++) {
        const row = rows[i];
        const rowData: any[] = new Array(expectedColumnCount).fill(null);
        const cells = row.getElementsByTagName('c');

        for (let j = 0; j < cells.length; j++) {
            const cell = cells[j];
            const cellRef = cell.getAttribute('r');
            if (!cellRef) continue;

            const colIndex = getColumnIndex(cellRef);
            const type = cell.getAttribute('t');
            const valueElement = cell.getElementsByTagName('v')[0];
            let value: any = valueElement ? valueElement.textContent : null;

            if (type === 's' && value !== null) {
                const sharedIndex = parseInt(value, 10);
                value = sharedStrings[sharedIndex] || null;
            } else if (type === 'inlineStr') {
                const inlineStrElement = cell.getElementsByTagName('t')[0];
                value = inlineStrElement ? inlineStrElement.textContent : null;
            }

            if (colIndex >= 0 && colIndex < expectedColumnCount) {
                rowData[colIndex] = value;
            }
        }

        sheetData.push(rowData);
    }

    return sheetData;
};


// Relationship targets are relative to the relationship's base ("xl/");
// normalize the observed writer variants so both "worksheets/sheet1.xml" and
// "/xl/worksheets/sheet1.xml" resolve to the same package part.
const normalizeRelsTarget = (target: string): string => {
    const parts: string[] = [];
    for (const segment of target.replace(/^\//, '').split('/')) {
        if (segment === '..') {
            parts.pop(); // walking up from "xl/" reaches the package root
        } else if (segment !== '.' && segment !== '') {
            parts.push(segment);
        }
    }
    const normalized = parts.join('/');
    return normalized.startsWith('xl/') ? normalized : `xl/${normalized}`;
};

async function readWorksheetByName(input: Blob | ArrayBuffer, sheetName: string): Promise<any[]> {
    const zip = new JSZip();
    const buffer = input instanceof Blob ? await input.arrayBuffer() : input; // Convert Blob to ArrayBuffer if needed
    const zipContent = await zip.loadAsync(buffer);
    const zipFiles = Object.keys(zipContent.files);
    if (!zipFiles.includes('xl/workbook.xml')) throw new Error('Workbook metadata not found.');

    // Read workbook metadata to find the entry corresponding to the name
    const workbookXML = await zipContent.file('xl/workbook.xml')?.async('string');
    if (!workbookXML) throw new Error('Workbook metadata not found.');

    const parser = new DOMParser();

    const workbookDoc = parser.parseFromString(workbookXML, 'application/xml');
    const sheets = workbookDoc.getElementsByTagName('sheet');

    let sheetRId: string | null = null;
    let sheetId: string | null = null;
    for (let i = 0; i < sheets.length; i++) {
        const sheet = sheets[i];
        if (sheet.getAttribute('name') === sheetName) {
            sheetRId = sheet.getAttribute('r:id');
            sheetId = sheet.getAttribute('sheetId');
            break;
        }
    }
    if (!sheetRId && !sheetId) throw new Error(`Worksheet "${sheetName}" not found.`);

    // Preferred resolution: the package relationships (xl/_rels/workbook.xml.rels)
    // map the sheet's relationship id to the actual worksheet part. Worksheet part
    // file names are arbitrary and need not match the sheet id (e.g. sheetId="3"
    // with data in sheet1.xml).
    const candidates: string[] = [];
    if (sheetRId) {
        const relsXML = await zipContent.file('xl/_rels/workbook.xml.rels')?.async('text');
        if (relsXML) {
            const relsDoc = parser.parseFromString(relsXML, 'application/xml');
            const relationships = relsDoc.getElementsByTagName('Relationship');
            for (let i = 0; i < relationships.length; i++) {
                const relationship = relationships[i];
                if (relationship.getAttribute('Id') === sheetRId) {
                    const target = relationship.getAttribute('Target');
                    if (target) candidates.push(normalizeRelsTarget(target));
                    break;
                }
            }
        }
    }
    // Legacy fallback: assume the part is named after the sheet id (this also
    // covers packages that ship no relationships data at all).
    if (sheetId) candidates.push(`xl/worksheets/sheet${sheetId}.xml`);

    let sheetPath: string | null = null;
    let sheetEntry: JSZip.JSZipObject | null = null;
    for (const candidate of candidates) {
        const entry = zipContent.file(candidate);
        if (entry) {
            sheetPath = candidate;
            sheetEntry = entry;
            break;
        }
    }
    if (!sheetPath || !sheetEntry) {
        throw new Error(`Data for worksheet "${sheetName}" not found in package.`);
    }

    const sheetXML = await sheetEntry.async('text');

    // Parse shared strings for textual cell values
    const sharedStringsXML = await zipContent.file('xl/sharedStrings.xml')?.async('text');
    const sharedStrings: string[] = [];
    if (sharedStringsXML) {
        const sharedStringsDoc = parser.parseFromString(sharedStringsXML, 'application/xml');
        const siElements = sharedStringsDoc.getElementsByTagName('si');
        for (let i = 0; i < siElements.length; i++) {
            sharedStrings.push(siElements[i].textContent || '');
        }
    }

    // Parse the worksheet data
    const sheetDoc = parser.parseFromString(sheetXML, 'application/xml');
    const rows = sheetDoc.getElementsByTagName('row');

    const sheetData: any[] = parseSheetData(rows, sharedStrings);

    return sheetData;
}

export { getWorksheetNames, readWorksheetByName };
