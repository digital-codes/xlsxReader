import { getWorksheetNames, readWorksheetByName } from "../src/XlsxReader";
import { describe, expect } from "vitest"

import { beforeEach, vi } from 'vitest';
import fs from 'fs';
import path from 'path';

//const xlsxExample = path.resolve(__dirname, '../assets/example.xlsx');
const xlsxExample = 'example.xlsx'

// Shared variable to store first test results
let tables: string[] = [];
let xlsData: ArrayBuffer = new ArrayBuffer()

describe('xlsxReader', () => {
  beforeAll(() => {
    console.log("Test start")
    tables = []
    xlsData = new ArrayBuffer()
  }) 

  beforeEach(() => {
    vi.stubGlobal('fetch', async (url) => {
      // Extract filename from URL
      console.log("Mocking fetch to ", url)
      const filename = path.basename(url);
      const filePath = path.resolve(__dirname, '../assets', filename);

      if (fs.existsSync(filePath)) {
        const fileBuffer = fs.readFileSync(filePath);
        console.log("File loaded, length", fileBuffer.length)
        return new Response(fileBuffer.buffer, { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
      }

      return new Response(null, { status: 404 });
    });
  });

  describe('Load worksheet', () => {
    console.log("go ...")
    test('should load workseet and retrieve table names', async () => {
      try {
        const xls = await fetch(xlsxExample);
        xlsData = await xls.arrayBuffer();
        if (!(xlsData instanceof ArrayBuffer)) {
          throw new Error("Fetched data is not an ArrayBuffer");
        } else {
          console.log("ArrayBuffer length:", xlsData.byteLength)
        }
        const names = await getWorksheetNames(xlsData)
        console.log("Names:", names)
        expect(names.length).toEqual(2);
        tables = names
      } catch (error) {
        console.error("Error:", error)
        throw error;
      }
    });

    test('Second test: Iterate over TABLES and validate', () => {
      expect(tables.length).toBeGreaterThan(0); // Ensure first test ran

      tables.forEach(async (item) => {
        console.log("Item:", item)
        try {
          const tbl = await readWorksheetByName(xlsData, item)
          console.log("Table length:", tbl.length)
        }
        catch (error) {
          console.error("Error:", error)
          throw error;
        }
      });
    });
  })

  describe('Sheet resolution via package relationships', () => {
    const loadFixture = async (filename: string): Promise<ArrayBuffer> => {
      const data = await fs.promises.readFile(path.resolve(__dirname, '../assets', filename));
      return await new Response(data).arrayBuffer();
    };

    test('mismatched sheet ids: each sheet returns its own data, not another sheet\'s', async () => {
      const xls = await loadFixture('mismatched-sheetids.xlsx');
      const names = await getWorksheetNames(xls);
      expect(names).toEqual(['Sheet Alpha', 'Sheet Beta']);

      // "Sheet Alpha" has sheetId=2 but its data lives in sheet1.xml; the
      // sheetId-derived legacy name (sheet2.xml) does not exist at all.
      const alpha = await readWorksheetByName(xls, 'Sheet Alpha');
      expect(alpha[0][0]).toBe('Alpha H1');
      expect(alpha[1][0]).toBe('Alpha R1C1');
      expect(JSON.stringify(alpha)).not.toContain('Beta');

      const beta = await readWorksheetByName(xls, 'Sheet Beta');
      expect(beta[0][0]).toBe('Beta H1');
      expect(beta[1][0]).toBe('Beta R1C1');
      expect(JSON.stringify(beta)).not.toContain('Alpha');
    });

    test('pack-absolute relationship target resolves', async () => {
      const xls = await loadFixture('pack-absolute-target.xlsx');
      const data = await readWorksheetByName(xls, 'AbsTarget');
      expect(data[0][0]).toBe('Abs H1');
      expect(data[1][0]).toBe('Abs R1C1');
    });

    test('package without relationships part falls back to sheet<sheetId>.xml', async () => {
      const xls = await loadFixture('no-rels-fallback.xlsx');
      const names = await getWorksheetNames(xls);
      expect(names).toEqual(['Fallback']);
      const data = await readWorksheetByName(xls, 'Fallback');
      expect(data[0][0]).toBe('Legacy H1');
      expect(data[1][0]).toBe('Legacy R1C1');
    });

    test('mismatched sheet id no longer throws for the named sheet', async () => {
      const xls = await loadFixture('mismatched-sheetids.xlsx');
      await expect(readWorksheetByName(xls, 'Sheet Alpha')).resolves.toBeDefined();
    });
  })
})
