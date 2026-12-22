/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import { RawRecord, ColumnMapping } from '../types';
import { G080_HEADER, isLamphunHeader, lamphunRowToG080, parseCartons, splitCancelled, type CancelSummary } from '../../server/saha';

/**
 * Converts a column letter (e.g. "A", "C", "AA") to a 0-based index.
 */
export function columnLetterToIndex(letter: string): number {
  const temp = letter.toUpperCase().trim();
  let index = 0;
  for (let i = 0; i < temp.length; i++) {
    const charCode = temp.charCodeAt(i);
    if (charCode < 65 || charCode > 90) continue; // safety check
    index = index * 26 + (charCode - 64);
  }
  return index - 1; // 0-based
}

/**
 * Repair Thai text that was decoded with the wrong codepage.
 *
 * The npm build of SheetJS ships without codepage tables, so when it reads a
 * legacy .xls / .csv whose text is TIS-620 (codepage 874), each byte is mapped
 * 1:1 into the Latin-1 range (e.g. "ร้านค้า" becomes "ÃéÒ¹¤éÒ"). Because that
 * mapping is lossless we can turn the characters back into their original bytes
 * and re-decode them as windows-874 to recover the Thai text.
 *
 * Guarded so it only touches strings that are actually broken: text that already
 * contains Thai characters, or plain ASCII, is returned unchanged, and a repair
 * is accepted only if it produces real Thai characters.
 */
export function fixThaiText(value: string): string {
  if (typeof value !== 'string' || value === '') return value;
  // Already valid Thai -> leave alone
  if (/[฀-๿]/.test(value)) return value;
  // No Latin-1 high bytes -> plain ASCII, nothing to fix
  if (!/[-ÿ]/.test(value)) return value;
  try {
    const bytes = Uint8Array.from(value, c => c.charCodeAt(0) & 0xFF);
    const repaired = new TextDecoder('windows-874').decode(bytes);
    // Only accept the repair if it actually yielded Thai characters
    return /[฀-๿]/.test(repaired) ? repaired : value;
  } catch {
    return value;
  }
}

/**
 * Parse an uploaded Excel file using SheetJS (xlsx)
 * and extract a list of raw records based on the column mapping and selected provinces.
 */
export async function parseUploadedExcel(
  file: File,
  mapping: ColumnMapping,
  availableProvincesSet: Set<string>
): Promise<{
  records: RawRecord[];
  allProvinces: string[];
  /** บิลที่สหพัฒน์ยกเลิก (เลขที่ชุด = CANCEL) ที่ตัดออกแล้ว */
  cancelled: CancelSummary;
  /** true = ไฟล์ลำพูน (จัดคอลัมน์เป็นผัง G080 ให้แล้ว) */
  isLamphun: boolean;
  /** ซีพี แอ็กซ์ตร้าลำพูนสาขาที่ยังไม่รู้จังหวัด */
  unknownAxtra: string[];
}> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        // Force codepage 874 (Thai) to support legacy .xls and .csv files commonly exported from Thai systems
        const workbook = XLSX.read(data, { type: 'array', codepage: 874 });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];

        // Read options: convert sheet to 2D array of rows
        let rawRows = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1 });

        // ไฟล์สหพัฒน์: หาแถวหัวตาราง (แถวที่มี "รหัสสินค้า") ใน 8 แถวแรก
        const fixCell = (c: unknown) => (typeof c === 'string' ? fixThaiText(c) : c);
        const hr = rawRows.slice(0, 8).findIndex(r => Array.isArray(r) && r.some(c => String(fixCell(c) ?? '').trim() === 'รหัสสินค้า'));
        let header: string[] = hr >= 0 ? Array.from(rawRows[hr], c => String(fixCell(c) ?? '').trim()) : [];
        // ไฟล์ลำพูน (ไม่มีคอลัมน์ PO.) → จัดเป็นผัง G080 ก่อน Column Mapping เดิม (F/C/I/J/K/L/Q) จะอ่านถูกช่อง
        const isLamphun = hr >= 0 && isLamphunHeader(header);
        const unknownAxtra = new Set<string>();
        if (isLamphun) {
          const iBill = header.indexOf('เลขที่บิล'), iCode = header.indexOf('รหัสสินค้า'), iQty = header.indexOf('จำนวน(หีบ)');
          const body: any[][] = [];
          let fileTotal: number | null = null, cartons = 0;
          for (const raw of rawRows.slice(hr + 1)) {
            if (!Array.isArray(raw)) continue;
            const r = Array.from(raw, fixCell);
            if (r.some(c => String(c ?? '').trim() === 'ยอดรวม')) {   // บรรทัดยอดรวมท้ายไฟล์ — ใช้ตรวจว่าอ่านครบ
              const t = String(r[iQty] ?? '').trim();
              // วันว่างจริงเขียนแค่ "หีบ" = 0 · ช่องว่างเปล่า = อ่านไม่ได้ (NaN → แจ้งด้านล่าง) (Codex P2 รอบ 2)
              fileTotal = t === 'หีบ' ? 0 : t === '' ? NaN : parseCartons(t);
              continue;
            }
            // แถวข้อมูล = มีเลขบิล หรือมีรหัสสินค้า (กันแถวที่เลขบิลว่างเพราะ merge เซลล์หลุดเงียบ)
            if (!String(r[iBill] ?? '').trim() && !String(r[iCode] ?? '').trim()) continue;
            const q = parseCartons(r[iQty]);
            r[iQty] = Number.isFinite(q) ? q : 0;
            cartons += r[iQty] as number;
            const m = lamphunRowToG080(header, r);
            if (m.unknownAxtra) unknownAxtra.add(m.unknownAxtra);
            body.push(m.row as any[]);
          }
          // ยอดที่อ่านได้ต้องเท่ากับ "ยอดรวม" ท้ายไฟล์ — ไม่เท่า = มีแถวหลุด ห้ามสรุปยอดขาดเงียบๆ
          // บรรทัดยอดรวมอ่านไม่ได้ = รูปแบบเปลี่ยน → หยุด (Codex P2) · ไม่มีบรรทัดนี้เลย = ยอมรับ (ไฟล์ที่ทีมทำเอง/ลบบรรทัดท้ายทิ้ง)
          if (fileTotal !== null && !Number.isFinite(fileTotal)) {
            throw new Error('ไฟล์ลำพูน: อ่านตัวเลขในบรรทัด "ยอดรวม" ไม่ได้ — รูปแบบไฟล์อาจเปลี่ยน');
          }
          if (fileTotal !== null && Math.abs(fileTotal - cartons) > 0.001) {
            throw new Error(`ไฟล์ลำพูน: อ่านได้ ${cartons} หีบ แต่บรรทัด "ยอดรวม" เขียน ${fileTotal} หีบ — ไฟล์อาจถูกแก้หรือไม่ครบ`);
          }
          rawRows = [G080_HEADER, ...body];
          header = G080_HEADER;
        }
        // บิลที่สหพัฒน์ยกเลิก: คอลัมน์ "เลขที่ชุด" = CANCEL → ตัดออกทั้งใบ (ผู้ใช้สั่ง 22 ธ.ค.69) · ไฟล์ที่ไม่มีคอลัมน์นี้ = ไม่ตัด
        //   แถวหัวตาราง (แถว 0) ไม่ส่งเข้าไป · ซ่อมไทยก่อนเทียบเลขบิล
        const setCol = header.indexOf('เลขที่ชุด');
        // คลังของไฟล์ (ใช้แยกชีทตอน export): ไฟล์ลำพูน / หัวตาราง G080 (มี PO. + เลขที่ชุด) / ไม่รู้ = ว่าง
        const source = isLamphun ? 'ลำพูน' : (setCol >= 0 && header.includes('PO.') ? 'G080' : undefined);
        let cancelled: CancelSummary = { bills: [], rows: 0, qty: 0 };
        if (setCol >= 0) {
          const cut = splitCancelled(
            rawRows.slice(1).filter(r => Array.isArray(r) && r.length > 0).map(r => Array.from(r, fixCell) as any[]),
            setCol, columnLetterToIndex(mapping.bill), columnLetterToIndex(mapping.qty));
          rawRows = [rawRows[0], ...cut.live];
          cancelled = cut.cancelled;
        }

        const pIndex = columnLetterToIndex(mapping.province);
        const sIndex = columnLetterToIndex(mapping.store);
        const bIndex = columnLetterToIndex(mapping.bill);
        const pCodeIndex = columnLetterToIndex(mapping.pCode);
        const pNameIndex = columnLetterToIndex(mapping.pName);
        const qtyIndex = columnLetterToIndex(mapping.qty);
        const truckIndex = columnLetterToIndex(mapping.truck);

        const records: RawRecord[] = [];
        const provincesFound = new Set<string>();

        // Skip row 1 (index 0 is header row, similar to row_idx from 2 in Python)
        for (let i = 1; i < rawRows.length; i++) {
          const row = rawRows[i];
          if (!row || row.length === 0) continue;

          const provVal = row[pIndex];
          const prov = fixThaiText(provVal !== undefined ? String(provVal).trim() : "");

          if (prov) {
            provincesFound.add(prov);
          }

          const storeVal = row[sIndex];
          const store = fixThaiText(storeVal !== undefined ? String(storeVal).trim() : "");

          const billVal = row[bIndex];
          const bill = fixThaiText(billVal !== undefined ? String(billVal).trim() : "");

          const pCodeVal = row[pCodeIndex];
          const pCode = fixThaiText(pCodeVal !== undefined ? String(pCodeVal).trim() : "");

          const pNameVal = row[pNameIndex];
          const pName = fixThaiText(pNameVal !== undefined ? String(pNameVal).trim() : "");

          const rawQty = row[qtyIndex];
          let qty = 0;
          if (rawQty !== undefined && rawQty !== null) {
            qty = Number(rawQty);
            if (isNaN(qty)) qty = 0;
          }

          const truckVal = row[truckIndex];
          const truck = fixThaiText(truckVal !== undefined ? String(truckVal).trim() : "");

          // Generate a safe unique ID
          const id = `row-${i}-${Date.now()}`;

          records.push({
            id,
            province: prov,
            store,
            bill,
            pCode,
            pName,
            qty,
            truck,
            source
          });
        }

        resolve({
          records,
          allProvinces: Array.from(provincesFound),
          cancelled,
          isLamphun,
          unknownAxtra: [...unknownAxtra],
        });
      } catch (err: any) {
        // ข้อความของเราเอง (เช่น ยอดรวมไม่ตรง) ให้ผู้ใช้เห็นตรงๆ · error อื่นใช้ข้อความกลางเดิม
        reject(new Error(String(err?.message || '').startsWith('ไฟล์ลำพูน')
          ? err.message
          : "ไม่สามารถอ่านไฟล์ Excel สเปกนี้ได้ กรุณาตรวจสอบและอัปโหลดไฟล์ที่ถูกต้องครับ"));
      }
    };
    reader.onerror = () => {
      reject(new Error("เกิดข้อผิดพลาดในการโหลดไฟล์"));
    };
    reader.readAsArrayBuffer(file);
  });
}

/**
 * Generate a beautifully stylized Excel file according to the Python script guidelines.
 * Saves the file directly to the client's device using ExcelJS.
 */
export async function generateFilteredReport(
  rawRecords: RawRecord[],
  selectedProvinces: string[],
  outputFileName: string = "รายงานสรุปการจัดส่งสินค้า แยกรายร้านค้าพร้อมยอดรวมย่อย.xlsx"
): Promise<void> {
  const wb = buildReportWorkbook(rawRecords, selectedProvinces);
  await downloadWorkbook(wb, outputFileName);
}

/** สร้างไฟล์รายงาน (ไม่ดาวน์โหลด) — แยกออกมาให้เทสต์ใน Node เปิดอ่านชีท/สูตรได้ */
export function buildReportWorkbook(rawRecords: RawRecord[], selectedProvinces: string[]): ExcelJS.Workbook {
  // 1. Filter and sort similar to raw_data.sort(key=lambda x: (x[0], x[1], x[2]))
  // Index values in raw_data are: 0=prov, 1=store, 2=bill, 3=p_code, 4=p_name, 5=qty
  const filteredData = rawRecords.filter((rec) => selectedProvinces.includes(rec.province));

  // Sort: Province -> Store -> Bill
  filteredData.sort((a, b) => {
    if (a.province !== b.province) {
      return a.province.localeCompare(b.province, 'th');
    }
    if (a.store !== b.store) {
      return a.store.localeCompare(b.store, 'th');
    }
    return a.bill.localeCompare(b.bill, 'th');
  });

  if (filteredData.length === 0) {
    throw new Error("ไม่มีข้อมูลให้สกัดสำหรับจังหวัดที่เลือกครับพี่");
  }

  // 2. Initialize ExcelJS workbook
  // 2. Initialize ExcelJS workbook (สไตล์ใช้ร่วมทุกชีท)
  const wb = new ExcelJS.Workbook();

  // Fonts definition (incorporating "Cordia New" style with fallback to TH Sarabun / Arial)
  const fontTitle: Partial<ExcelJS.Font> = { name: "Cordia New", size: 18, bold: true, color: { argb: "FF1B365D" } };
  const fontHeader: Partial<ExcelJS.Font> = { name: "Cordia New", size: 14, bold: true, color: { argb: "FFFFFFFF" } };
  const fontBody: Partial<ExcelJS.Font> = { name: "Cordia New", size: 13 };
  const fontSubtotal: Partial<ExcelJS.Font> = { name: "Cordia New", size: 13, bold: true, color: { argb: "FF2C3E50" } };
  const fontProvTotal: Partial<ExcelJS.Font> = { name: "Cordia New", size: 14, bold: true, color: { argb: "FFD35400" } };
  const fontTotal: Partial<ExcelJS.Font> = { name: "Cordia New", size: 14, bold: true, color: { argb: "FF1B365D" } };

  // Fills
  const fillHeader: ExcelJS.Fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1B365D" } };
  const fillSubtotal: ExcelJS.Fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF2F4F4" } };
  const fillProvTotal: ExcelJS.Fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFEF9E7" } };
  const fillTotal: ExcelJS.Fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE6EEF8" } };
  const fillZebra: ExcelJS.Fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF9FAFC" } };

  // Borders
  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: "thin", color: { argb: "FFCCCCCC" } },
    left: { style: "thin", color: { argb: "FFCCCCCC" } },
    bottom: { style: "thin", color: { argb: "FFCCCCCC" } },
    right: { style: "thin", color: { argb: "FFCCCCCC" } }
  };

  const subtotalBorder: Partial<ExcelJS.Borders> = {
    top: { style: "thin", color: { argb: "FFAAAAAA" } },
    bottom: { style: "thin", color: { argb: "FFAAAAAA" } }
  };

  const totalBorder: Partial<ExcelJS.Borders> = {
    top: { style: "thin", color: { argb: "FF1B365D" } },
    bottom: { style: "double", color: { argb: "FF1B365D" } }
  };

  /** ชีท "แยกจังหวัด" ของชุดข้อมูล 1 ชุด · tag = ต่อท้ายหัวรายงาน/ยอดรวม (เช่น " · คลัง G080") */
  const addProvinceSheet = (sheetName: string, filteredData: RawRecord[], tag: string) => {
    const ws = wb.addWorksheet(sheetName, {
      views: [{ showGridLines: true }]
    });

    // Sheet title - row 1
    ws.getCell("A1").value = `รายงานสรุปการจัดส่งสินค้า แยกรายร้านค้าพร้อมยอดรวมย่อย (${selectedProvinces.join(" & ")})${tag}`;
    ws.getCell("A1").font = fontTitle;
    ws.getRow(1).height = 30;

    // Header table - row 3
    const headers = ["จังหวัด", "ร้านค้า", "เลขที่บิล", "รหัสสินค้า", "สินค้า", "จำนวน(หีบ)"];
    const headerRow = ws.getRow(3);
    headerRow.height = 25;

    headers.forEach((header, colIdx) => {
      const cell = headerRow.getCell(colIdx + 1);
      cell.value = header;
      cell.font = fontHeader;
      cell.fill = fillHeader;
      cell.alignment = { horizontal: "center", vertical: "middle" };
      cell.border = thinBorder;
    });

    let currentRowNum = 4;
    const provTotalRows: number[] = [];

    // Loop provinces sequentially
    for (const targetProv of selectedProvinces) {
      const provData = filteredData.filter((x) => x.province === targetProv);
      if (provData.length === 0) continue;

      let idx = 0;
      const totalProvItems = provData.length;
      const storeSubtotalRows: number[] = [];

      // Loop store inside province
      while (idx < totalProvItems) {
        const currentStore = provData[idx].store;
        const startRow = currentRowNum;
        let zebraFlag = false;

        while (idx < totalProvItems && provData[idx].store === currentStore) {
          const item = provData[idx];
          const itemRow = ws.getRow(currentRowNum);
          itemRow.height = 20;

          const rowValues = [item.province, item.store, item.bill, item.pCode, item.pName, item.qty];

          rowValues.forEach((val, colIdx) => {
            const cell = itemRow.getCell(colIdx + 1);
            cell.value = val;
            cell.font = fontBody;
            cell.border = thinBorder;

            // Alignments according to spec
            if (colIdx === 0 || colIdx === 1 || colIdx === 4) {
              cell.alignment = { horizontal: "left", vertical: "middle" };
            } else if (colIdx === 2 || colIdx === 3) {
              cell.alignment = { horizontal: "center", vertical: "middle" };
            } else if (colIdx === 5) {
              cell.alignment = { horizontal: "right", vertical: "middle" };
              cell.numFmt = "#,##0";
            }

            if (zebraFlag) {
              cell.fill = fillZebra;
            }
          });

          currentRowNum++;
          zebraFlag = !zebraFlag;
          idx++;
        }

        const endRow = currentRowNum - 1;

        // Subtotal row for store - Merge columns 1-5 (A to E)
        ws.mergeCells(currentRowNum, 1, currentRowNum, 5);
        const subtotalLabelCell = ws.getCell(`A${currentRowNum}`);
        subtotalLabelCell.value = `รวมย่อยร้าน - ${currentStore}`;
        subtotalLabelCell.font = fontSubtotal;
        subtotalLabelCell.alignment = { horizontal: "left", vertical: "middle" };

        // Apply style to columns 1-5 of this subtotal row
        for (let c = 1; c <= 5; c++) {
          const cell = ws.getCell(currentRowNum, c);
          cell.fill = fillSubtotal;
          cell.border = subtotalBorder;
          if (c > 1) {
            cell.font = fontSubtotal; // set font for merged area cells to ensure style correctness
          }
        }

        // Column 6 (F): Sum of quantity using formula =SUM(F{startRow}:F{endRow})
        const subCell = ws.getCell(`F${currentRowNum}`);
        subCell.value = { formula: `SUM(F${startRow}:F${endRow})` };
        subCell.font = fontSubtotal;
        subCell.alignment = { horizontal: "right", vertical: "middle" };
        subCell.numFmt = "#,##0";
        subCell.fill = fillSubtotal;
        subCell.border = subtotalBorder;

        storeSubtotalRows.push(currentRowNum);
        ws.getRow(currentRowNum).height = 20;
        currentRowNum++;
      }

      // Provincial Total Row - Merge columns 1-5 (A to E)
      ws.mergeCells(currentRowNum, 1, currentRowNum, 5);
      const provLabelCell = ws.getCell(`A${currentRowNum}`);
      provLabelCell.value = `รวมทั้งสิ้น จังหวัด${targetProv}`;
      provLabelCell.font = fontProvTotal;
      provLabelCell.alignment = { horizontal: "left", vertical: "middle" };

      // Fill style to columns 1-5 of this prov total row
      for (let c = 1; c <= 5; c++) {
        const cell = ws.getCell(currentRowNum, c);
        cell.fill = fillProvTotal;
        cell.border = subtotalBorder;
        if (c > 1) {
          cell.font = fontProvTotal;
        }
      }

      // Column 6 Provincial formula: =F10+F15+F22 (summing the individual store rows)
      const provFormula = storeSubtotalRows.length > 0
        ? storeSubtotalRows.map(r => `F${r}`).join("+")
        : "0";

      const provCell = ws.getCell(`F${currentRowNum}`);
      provCell.value = { formula: provFormula };
      provCell.font = fontProvTotal;
      provCell.alignment = { horizontal: "right", vertical: "middle" };
      provCell.numFmt = "#,##0";
      provCell.fill = fillProvTotal;
      provCell.border = subtotalBorder;

      provTotalRows.push(currentRowNum);
      ws.getRow(currentRowNum).height = 22;
      currentRowNum += 2; // skip a row (creates blank row, active row index jumps)
    }

    // Grand Total Row back down one (remove trailing spacing gap row increment)
    currentRowNum--;

    // Merge columns 1-5
    ws.mergeCells(currentRowNum, 1, currentRowNum, 5);
    const grandLabelCell = ws.getCell(`A${currentRowNum}`);
    grandLabelCell.value = `รวมทั้งสิ้นสุทธิ (${selectedProvinces.join(" & ")})${tag}`;
    grandLabelCell.font = fontTotal;
    grandLabelCell.alignment = { horizontal: "left", vertical: "middle" };

    for (let c = 1; c <= 5; c++) {
      const cell = ws.getCell(currentRowNum, c);
      cell.fill = fillTotal;
      cell.border = totalBorder;
      if (c > 1) {
        cell.font = fontTotal;
      }
    }

    const grandFormula = provTotalRows.length > 0
      ? provTotalRows.map(r => `F${r}`).join("+")
      : "0";

    const totalCell = ws.getCell(`F${currentRowNum}`);
    totalCell.value = { formula: grandFormula };
    totalCell.font = fontTotal;
    totalCell.alignment = { horizontal: "right", vertical: "middle" };
    totalCell.numFmt = "#,##0";
    totalCell.fill = fillTotal;
    totalCell.border = totalBorder;
    ws.getRow(currentRowNum).height = 26;

    // Set widths explicitly
    const widths = [14, 45, 16, 16, 45, 14];
    widths.forEach((w, idx) => {
      ws.getColumn(idx + 1).width = w;
    });
  };

  // ============================================================
  // SHEET 2: "สรุปยอดตามทะเบียนรถ" — เน้นทะเบียนรถและร้านค้า
  // Group by Truck -> Store, with: store subtotal -> truck total -> grand total
  // Column order: ทะเบียนรถ | ร้านค้า | จังหวัด | เลขที่บิล | รหัสสินค้า | สินค้า | จำนวน(หีบ)
  // ============================================================
  const addTruckSheet = (sheetName: string, filteredData: RawRecord[], tag: string) => {
    const wsTruck = wb.addWorksheet(sheetName, {
      views: [{ showGridLines: true }]
    });


    // Sort: Truck -> Store -> Province -> Bill (no-truck rows go last as "(ไม่ระบุทะเบียนรถ)")
    const truckData = [...filteredData].sort((a, b) => {
      const ta = a.truck.trim();
      const tb = b.truck.trim();
      if (ta !== tb) {
        if (!ta) return 1;   // empty truck sinks to bottom
        if (!tb) return -1;
        return ta.localeCompare(tb, 'th');
      }
      if (a.store !== b.store) return a.store.localeCompare(b.store, 'th');
      if (a.province !== b.province) return a.province.localeCompare(b.province, 'th');
      return a.bill.localeCompare(b.bill, 'th');
    });

    // Title - row 1
    wsTruck.getCell("A1").value = `รายงานสรุปการจัดส่งสินค้า เน้นทะเบียนรถและร้านค้า (${selectedProvinces.join(" & ")})${tag}`;
    wsTruck.getCell("A1").font = fontTitle;
    wsTruck.getRow(1).height = 30;

    // Header table - row 3 (truck first, then store, then province)
    const truckHeaders = ["ทะเบียนรถ", "ร้านค้า", "จังหวัด", "เลขที่บิล", "รหัสสินค้า", "สินค้า", "จำนวน(หีบ)"];
    const truckHeaderRow = wsTruck.getRow(3);
    truckHeaderRow.height = 25;
    truckHeaders.forEach((header, colIdx) => {
      const cell = truckHeaderRow.getCell(colIdx + 1);
      cell.value = header;
      cell.font = fontHeader;
      cell.fill = fillHeader;
      cell.alignment = { horizontal: "center", vertical: "middle" };
      cell.border = thinBorder;
    });

    let truckRowNum = 4;
    const truckTotalRows: number[] = [];
    let tIdx = 0;
    const truckTotalLen = truckData.length;

    // Loop trucks sequentially
    while (tIdx < truckTotalLen) {
      const currentTruck = truckData[tIdx].truck.trim();
      const truckLabel = currentTruck || "(ไม่ระบุทะเบียนรถ)";
      const storeSubtotalRows: number[] = [];

      // Loop stores within this truck
      while (tIdx < truckTotalLen && truckData[tIdx].truck.trim() === currentTruck) {
        const currentStore = truckData[tIdx].store;
        const startRow = truckRowNum;
        let zebraFlag = false;

        while (
          tIdx < truckTotalLen &&
          truckData[tIdx].truck.trim() === currentTruck &&
          truckData[tIdx].store === currentStore
        ) {
          const item = truckData[tIdx];
          const itemRow = wsTruck.getRow(truckRowNum);
          itemRow.height = 20;

          // Column order: truck, store, province, bill, pCode, pName, qty
          const rowValues = [truckLabel, item.store, item.province, item.bill, item.pCode, item.pName, item.qty];

          rowValues.forEach((val, colIdx) => {
            const cell = itemRow.getCell(colIdx + 1);
            cell.value = val;
            cell.font = fontBody;
            cell.border = thinBorder;

            // cols 1,2,6 left | 3,4,5 center | 7 right
            if (colIdx === 0 || colIdx === 1 || colIdx === 5) {
              cell.alignment = { horizontal: "left", vertical: "middle" };
            } else if (colIdx === 2 || colIdx === 3 || colIdx === 4) {
              cell.alignment = { horizontal: "center", vertical: "middle" };
            } else if (colIdx === 6) {
              cell.alignment = { horizontal: "right", vertical: "middle" };
              cell.numFmt = "#,##0";
            }

            if (zebraFlag) {
              cell.fill = fillZebra;
            }
          });

          truckRowNum++;
          zebraFlag = !zebraFlag;
          tIdx++;
        }

        const endRow = truckRowNum - 1;

        // Store subtotal row - merge columns 1-6 (A to F)
        wsTruck.mergeCells(truckRowNum, 1, truckRowNum, 6);
        const subLabelCell = wsTruck.getCell(`A${truckRowNum}`);
        subLabelCell.value = `รวมย่อยร้าน - ${currentStore}`;
        subLabelCell.font = fontSubtotal;
        subLabelCell.alignment = { horizontal: "left", vertical: "middle" };

        for (let c = 1; c <= 6; c++) {
          const cell = wsTruck.getCell(truckRowNum, c);
          cell.fill = fillSubtotal;
          cell.border = subtotalBorder;
          if (c > 1) {
            cell.font = fontSubtotal;
          }
        }

        // Column 7 (G): sum of qty for this store
        const subCell = wsTruck.getCell(`G${truckRowNum}`);
        subCell.value = { formula: `SUM(G${startRow}:G${endRow})` };
        subCell.font = fontSubtotal;
        subCell.alignment = { horizontal: "right", vertical: "middle" };
        subCell.numFmt = "#,##0";
        subCell.fill = fillSubtotal;
        subCell.border = subtotalBorder;

        storeSubtotalRows.push(truckRowNum);
        wsTruck.getRow(truckRowNum).height = 20;
        truckRowNum++;
      }

      // Truck total row - merge columns 1-6 (A to F)
      wsTruck.mergeCells(truckRowNum, 1, truckRowNum, 6);
      const truckLabelCell = wsTruck.getCell(`A${truckRowNum}`);
      truckLabelCell.value = `รวมยอดรถทะเบียน - ${truckLabel}`;
      truckLabelCell.font = fontProvTotal;
      truckLabelCell.alignment = { horizontal: "left", vertical: "middle" };

      for (let c = 1; c <= 6; c++) {
        const cell = wsTruck.getCell(truckRowNum, c);
        cell.fill = fillProvTotal;
        cell.border = subtotalBorder;
        if (c > 1) {
          cell.font = fontProvTotal;
        }
      }

      // Column 7 (G): sum of the store subtotal rows for this truck
      const truckFormula = storeSubtotalRows.length > 0
        ? storeSubtotalRows.map(r => `G${r}`).join("+")
        : "0";
      const truckCell = wsTruck.getCell(`G${truckRowNum}`);
      truckCell.value = { formula: truckFormula };
      truckCell.font = fontProvTotal;
      truckCell.alignment = { horizontal: "right", vertical: "middle" };
      truckCell.numFmt = "#,##0";
      truckCell.fill = fillProvTotal;
      truckCell.border = subtotalBorder;

      truckTotalRows.push(truckRowNum);
      wsTruck.getRow(truckRowNum).height = 22;
      truckRowNum += 2; // blank spacer row between trucks
    }

    // Grand Total Row (sum of all truck totals)
    truckRowNum--;
    wsTruck.mergeCells(truckRowNum, 1, truckRowNum, 6);
    const truckGrandLabel = wsTruck.getCell(`A${truckRowNum}`);
    truckGrandLabel.value = `รวมทั้งสิ้นสุทธิ (${selectedProvinces.join(" & ")})${tag}`;
    truckGrandLabel.font = fontTotal;
    truckGrandLabel.alignment = { horizontal: "left", vertical: "middle" };

    for (let c = 1; c <= 6; c++) {
      const cell = wsTruck.getCell(truckRowNum, c);
      cell.fill = fillTotal;
      cell.border = totalBorder;
      if (c > 1) {
        cell.font = fontTotal;
      }
    }

    const truckGrandFormula = truckTotalRows.length > 0
      ? truckTotalRows.map(r => `G${r}`).join("+")
      : "0";

    const truckTotalCell = wsTruck.getCell(`G${truckRowNum}`);
    truckTotalCell.value = { formula: truckGrandFormula };
    truckTotalCell.font = fontTotal;
    truckTotalCell.alignment = { horizontal: "right", vertical: "middle" };
    truckTotalCell.numFmt = "#,##0";
    truckTotalCell.fill = fillTotal;
    truckTotalCell.border = totalBorder;
    wsTruck.getRow(truckRowNum).height = 26;

    // Column widths: truck | store | province | bill | code | name | qty
    const truckWidths = [18, 45, 14, 16, 16, 45, 14];
    truckWidths.forEach((w, idx) => {
      wsTruck.getColumn(idx + 1).width = w;
    });
  };

  // ผู้ใช้เลือก 22 ธ.ค.69 "ข. แยกชีทต่อคลัง": ดึงมาหลายคลัง (G080 + ลำพูน) → ชีทแยกของแต่ละคลัง ยอดรวมแยกกัน
  //   คลังเดียว/ไฟล์ที่ไม่รู้คลัง = 2 ชีทเดิมชื่อเดิม (ไม่เปลี่ยนไฟล์ที่ทีมใช้อยู่)
  //   ทุกคลังมีชีททะเบียนรถ (ไฟล์ลำพูนไม่มีคอลัมน์ทะเบียน → แถวลำพูนอยู่กลุ่ม "ไม่ระบุทะเบียนรถ")
  const SOURCE_ORDER = ['G080', 'ลำพูน'];
  const groups = new Map<string, RawRecord[]>();
  for (const r of filteredData) {
    const k = r.source || 'ไม่ระบุคลัง';
    if (!groups.has(k)) groups.set(k, []);
    groups.get(k)!.push(r);
  }
  // แถวที่พิมพ์เพิ่มเอง (ไม่มี source) ไม่นับเป็นคลังใหม่: มีคลังจริงแค่ 1 คลัง → ยังได้ไฟล์แบบเดิม
  // นับคลังจากข้อมูลที่โหลดทั้งหมด (ก่อนกรองจังหวัด · Codex P2): ดึงมา 2 คลังแต่เลือกจังหวัดที่มีแต่ G080
  //   → ยังได้ชีท "G080 …" บอกชัดว่าเป็นของคลังไหน (คลังที่ไม่มีแถวในจังหวัดที่เลือก ไม่สร้างชีทว่าง)
  const knownSources = [...new Set(rawRecords.map(r => r.source).filter(Boolean))];
  if (knownSources.length <= 1) {
    addProvinceSheet("รายงานสรุปแยกจังหวัด", filteredData, "");
    addTruckSheet("สรุปยอดตามทะเบียนรถ", filteredData, "");
  } else {
    const keys = [...groups.keys()].sort((a, b) => {
      const ia = SOURCE_ORDER.indexOf(a), ib = SOURCE_ORDER.indexOf(b);
      return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib) || a.localeCompare(b, 'th');
    });
    for (const k of keys) {
      const data = groups.get(k)!;
      addProvinceSheet(`${k} แยกจังหวัด`, data, ` · คลัง ${k}`);
      addTruckSheet(`${k} ตามทะเบียนรถ`, data, ` · คลัง ${k}`);   // ทุกคลัง (ผู้ใช้ขอ 22 ธ.ค.69 — ลำพูนไม่มีทะเบียน = อยู่ "ไม่ระบุทะเบียนรถ" จนกว่าทีมพิมพ์ทะเบียนในหน้าแก้ไข)
    }
  }

  return wb;
}

async function downloadWorkbook(wb: ExcelJS.Workbook, outputFileName: string): Promise<void> {
  // Write and Save
  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  });
  const url = window.URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = outputFileName;
  // Anchor must be in the DOM for Chrome to honor the `download` attribute,
  // otherwise it falls back to the blob UUID as the filename (no .xlsx).
  anchor.style.display = "none";
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  // Delay revoke so the download isn't interrupted before it starts.
  setTimeout(() => window.URL.revokeObjectURL(url), 1000);
}
