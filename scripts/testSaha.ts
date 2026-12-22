/**
 * ทดสอบ: ตัดบิลสหพัฒน์ CANCEL + ดึง/อ่านไฟล์ลำพูน (ผู้ใช้สั่ง 22 ธ.ค.69)
 *   npx tsx scripts/testSaha.ts          — ทดสอบออฟไลน์ (เรียกโค้ดจริง ไม่ต่อเน็ต)
 *   npx tsx scripts/testSaha.ts --live   — + ดึงข้อมูลจริงจาก G080/ลำพูน วันเบิก 19 ธ.ค.69 (ต้องมี .env.local)
 */
import * as XLSX from 'xlsx';
import { config } from 'dotenv';
import { G080_HEADER, isCancelledSet, isLamphunHeader, lamphunRowToG080, splitCancelled } from '../server/saha';
import { parseLamphunXls } from '../server/lamphun';
import ExcelJS from 'exceljs';
import { buildReportWorkbook, parseUploadedExcel } from '../src/utils/excelProcessor';
import type { RawRecord } from '../src/types';

let fail = 0, pass = 0;
const ok = (cond: unknown, name: string) => { if (cond) pass++; else { fail++; console.log('  ✗', name); } };
const eq = (a: unknown, b: unknown, name: string) => ok(JSON.stringify(a) === JSON.stringify(b), `${name} — ได้ ${JSON.stringify(a)} ต้องการ ${JSON.stringify(b)}`);

// Node ไม่มี FileReader — จำลองแค่ readAsArrayBuffer ที่ parseUploadedExcel ใช้
(globalThis as any).FileReader = class {
  onload: ((e: any) => void) | null = null; onerror: (() => void) | null = null;
  readAsArrayBuffer(f: Blob) { f.arrayBuffer().then(b => this.onload?.({ target: { result: b } }), () => this.onerror?.()); }
};
const fileOf = (aoa: unknown[][]) => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), 'S');
  return new File([XLSX.write(wb, { type: 'array', bookType: 'xlsx' })], 't.xlsx');
};
const MAP = { province: 'F', store: 'C', bill: 'I', pCode: 'J', pName: 'K', qty: 'L', truck: 'Q' };

// ── 1. กติกา CANCEL ──
ok(isCancelledSet('CANCEL') && isCancelledSet(' cancel ') && isCancelledSet('Cancelled'), 'CANCEL ทุกแบบตัวพิมพ์');
ok(!isCancelledSet('1088') && !isCancelledSet('') && !isCancelledSet(null) && !isCancelledSet(3088621), 'เลขชุดปกติ/ว่าง ไม่ใช่ยกเลิก');
{
  const rows = [['CANCEL', 'E1', 2], ['1088', 'E2', 5], ['CANCEL', 'E1', 1], ['CANCEL', 'E3', 4], ['1089', 'E3', 6]];
  const r = splitCancelled(rows, 0, 1, 2);
  eq(r.live, [['1088', 'E2', 5]], 'เหลือแถวปกติ 1 (บรรทัดปกติของบิล E3 ที่มีบรรทัด CANCEL ถูกตัดทั้งใบ)');
  eq(r.cancelled, { bills: ['E1', 'E3'], rows: 4, qty: 13 }, 'สรุปบิลยกเลิก (ไม่ซ้ำเลขบิล · ทั้งใบ)');
  eq(splitCancelled(rows, -1, 1, 2).live.length, 5, 'ไม่มีคอลัมน์เลขที่ชุด = ไม่ตัด');
}

// ── 2. ผังลำพูน → G080 ──
const LH = ['เลขที่ชุด', 'วันที่หน้าบิล', 'ร้านค้า', 'ร้านสาขา', 'อำเภอ', 'จังหวัด', 'คลังสินค้า', 'เลขที่บิล', 'รหัสสินค้า', 'ชื่อสินค้า', 'จำนวน(หีบ)', 'วันที่ลูกค้ารับ', 'เหตุผล'];
ok(isLamphunHeader(LH), 'รู้จักหัวตารางลำพูน');
ok(!isLamphunHeader(G080_HEADER), 'หัว G080 (มี PO.) ไม่ใช่ลำพูน');
{
  const plain = lamphunRowToG080(LH, [2785, '18/12/2026', 'สร.พรพรรณ', 'สร.พรพรรณ', 'เมืองพะเยา', 'พะเยา', 'G010', 'T497062', 402263, 'มาม่าคัพ', 10, '', '']);
  eq([plain.row[2], plain.row[5], plain.row[7], plain.row[8], plain.row[9], plain.row[11], plain.row[16]],
    ['สร.พรพรรณ', 'พะเยา', '', 'T497062', 402263, 10, ''], 'ร้านทั่วไป: เลขบิล→I รหัส→J จำนวน→L ทะเบียนว่าง');
  eq(plain.row.length, 18, 'ผัง G080 ครบ 18 คอลัมน์');
  const ax = lamphunRowToG080(LH, [1, '', 'บริษัท ซีพี แอ๊กซ์ตร้า จำกัด(มหาชน) สำนักงานใหญ่', 'ซีพี แอ็กซ์ตร้า แม่สาย', 'กทม.', 'กรุงเทพมหานคร', 'G101', 'E1', 1, 'x', 1]);
  eq([ax.row[2], ax.row[5], ax.unknownAxtra], ['ซีพี แอ็กซ์ตร้า แม่สาย', 'เชียงราย', null], 'แอ็กซ์ตร้าลำพูน: ร้าน/จังหวัดตามสาขาจริง');
  const sk = lamphunRowToG080(LH, [1, '', 'บริษัท ซีพี แอ็กซ์ตร้า สำนักงานใหญ่', 'สมเกียร์ต2', '', 'กรุงเทพมหานคร', 'G101', 'E1', 1, 'x', 1]);
  eq(sk.row[5], 'พิจิตร', '"สมเกียร์ต2" = พิจิตร');
  const unk = lamphunRowToG080(LH, [1, '', 'บริษัท ซีพี แอ็กซ์ตร้า สำนักงานใหญ่', 'ซีพี แอ็กซ์ตร้า ลำปาง', '', 'กรุงเทพมหานคร', 'G101', 'E1', 1, 'x', 1]);
  eq([unk.row[5], unk.unknownAxtra], ['กรุงเทพมหานคร', 'ซีพี แอ็กซ์ตร้า ลำปาง'], 'สาขาใหม่: ไม่เดา + รายงาน');
  const oddWh = lamphunRowToG080(LH, [1, '', 'บริษัท ซีพี แอ็กซ์ตร้า สำนักงานใหญ่', 'ซีพี แอ็กซ์ตร้า แม่สาย', '', 'กรุงเทพมหานคร', 'G010 ลำพูน', 'E1', 1, 'x', 1]);
  eq(oddWh.row[5], 'เชียงราย', 'ช่องคลังสะกดต่าง ("G010 ลำพูน") ยังแก้แอ็กซ์ตร้า (code-review)');
  // ผู้ใช้สั่ง 22 ธ.ค.69: พีบี หล่มสัก จากลำพูน นับเป็นพิษณุโลก (เหมือน G080 คอลัมน์ F = ฮับ)
  const pb = lamphunRowToG080(LH, [1, '', 'บริษัท พีบี เจริญรุ่งเรืองเทรดดิ้ง จำกัด สำนักงานใหญ่', 'x', 'หล่มสัก', 'เพชรบูรณ์', 'G010', 'T9', 1, 'x', 5]);
  eq(pb.row[5], 'พิษณุโลก', 'พีบี หล่มสัก (ลำพูน) → พิษณุโลก');
  const otherPb = lamphunRowToG080(LH, [1, '', 'ร้านอื่น', 'x', 'หล่มสัก', 'เพชรบูรณ์', 'G010', 'T9', 1, 'x', 5]);
  eq(otherPb.row[5], 'เพชรบูรณ์', 'ร้านอื่นในเพชรบูรณ์ไม่ถูกย้าย');
}

// ── 3. อัปโหลดไฟล์ G080 ที่มีบิล CANCEL (ข้อมูลจริงวันเบิก 19 ธ.ค.69) ──
{
  const r = (set: string, store: string, prov: string, bill: string, code: number, qty: number) =>
    [set, '16/12/2026', store, 'HQ', 'addr', prov, 'G080', 'PO', bill, code, 'สินค้า', qty, '', '', '', '', 'กข-1234', ''];
  const f = fileOf([G080_HEADER,
    r('CANCEL', 'ซีพี แอ็กซ์ตร้า แม่สาย', 'เชียงราย', 'E509984', 612275, 1),
    r('3088621', 'ร้าน ก', 'พิษณุโลก', 'E600001', 612283, 5),
    r('CANCEL', 'ซีพี แอ็กซ์ตร้า พะเยา', 'พะเยา', 'E509957', 610352, 1),
    r('3088622', 'ร้าน ข', 'สุโขทัย', 'E600002', 612283, 3),
    r('3088702', 'ซีพี แอ็กซ์ตร้า พะเยา', 'พะเยา', 'E509957', 612291, 4),   // บรรทัดปกติของบิลที่ยกเลิก → ตัดทั้งใบ
  ]);
  const res = await parseUploadedExcel(f, MAP, new Set());
  eq(res.records.map(x => x.bill), ['E600001', 'E600002'], 'อัปโหลด G080: ตัดบิล CANCEL ออก');
  eq(res.cancelled, { bills: ['E509984', 'E509957'], rows: 3, qty: 6 }, 'อัปโหลด G080: สรุปบิลที่ตัด (ทั้งใบ)');
  eq(res.allProvinces.sort(), ['พิษณุโลก', 'สุโขทัย'].sort(), 'จังหวัดของบิลยกเลิกไม่โผล่ในตัวกรอง');
  eq(res.records[0].truck, 'กข-1234', 'ทะเบียนรถ G080 ยังอ่านได้');
  ok(!res.isLamphun, 'ไฟล์ G080 ไม่ถูกมองเป็นลำพูน');
}
// ไฟล์อื่นที่ไม่มีคอลัมน์ "เลขที่ชุด" → ไม่ตัดอะไร (พฤติกรรมเดิม)
{
  const f = fileOf([['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j', 'k', 'l'],
    ['CANCEL', '', 'ร้าน', '', '', 'พิษณุโลก', '', '', 'B1', 1, 'x', 2]]);
  const res = await parseUploadedExcel(f, MAP, new Set());
  eq(res.records.length, 1, 'ไฟล์ไม่มีหัว "เลขที่ชุด" = ไม่ตัด');
}

// ── 4. อัปโหลดไฟล์ลำพูน (หัวตารางไม่อยู่แถวแรก + บรรทัดยอดรวม) ──
{
  const f = fileOf([
    ['รายงานข้อมูลการเบิก'],
    LH,
    [2785, '18/12/2026', 'สร.พรพรรณ', 'สร.พรพรรณ', 'เมืองพะเยา', 'พะเยา', 'G010', 'T497062', 402263, 'มาม่าคัพ', 10, '', ''],
    [1113, '17/12/2026', 'บริษัท ซีพี แอ๊กซ์ตร้า จำกัด(มหาชน) สำนักงานใหญ่', 'ซีพี แอ็กซ์ตร้า กำแพงเพชร', 'กทม', 'กรุงเทพมหานคร', 'G101', 'E515101', 402107, 'มาม่า', 3, '', ''],
    ['CANCEL', '17/12/2026', 'ร้าน ค', 'ร้าน ค', 'เมือง', 'พิจิตร', 'G010', 'T1', 402107, 'มาม่า', 7, '', ''],
    ['', '', '', '', '', '', '', '', '', 'ยอดรวม', '20 หีบ', '', ''],
  ]);
  const res = await parseUploadedExcel(f, MAP, new Set());
  ok(res.isLamphun, 'รู้จักไฟล์ลำพูนตอนอัปโหลด');
  eq(res.records.map(x => [x.bill, x.store, x.province, x.pCode, x.qty]),
    [['T497062', 'สร.พรพรรณ', 'พะเยา', '402263', 10], ['E515101', 'ซีพี แอ็กซ์ตร้า กำแพงเพชร', 'กำแพงเพชร', '402107', 3]],
    'อัปโหลดลำพูน: อ่านถูกช่อง + แอ็กซ์ตร้าเป็นสาขาจริง + ตัด CANCEL + ไม่เอาบรรทัดยอดรวม');
  eq(res.cancelled.bills, ['T1'], 'อัปโหลดลำพูน: สรุปบิล CANCEL');
}

// ── 4b. code-review 22 ธ.ค.69: จำนวนแบบข้อความ / แถวเลขบิลว่าง / ยอดรวมไม่ตรง ──
{
  // ไฟล์ .xls จากระบบลำพูน (server): จำนวน "1,200" ต้องเป็นตัวเลขในแถวที่ส่งให้หน้าเว็บ
  const wb = XLSX.utils.book_new();
  // ไฟล์จริงจากระบบลำพูนเก็บไทยเป็นไบต์ TIS-620 → จำลองแบบเดียวกัน (ไทย U+0E01.. = ไบต์ 0xA1..)
  const tis = (v: unknown) => typeof v === 'string' ? v.replace(/[\u0E01-\u0E5B]/g, c => String.fromCharCode(c.charCodeAt(0) - 0x0E00 + 0xA0)) : v;
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([LH,
    [1, '', 'ร้าน ก', 'ร้าน ก', 'เมือง', 'พะเยา', 'G010', 'T1', 402263, 'x', '1,200', '', ''],
    ['', '', '', '', '', '', '', '', '', 'ยอดรวม', '1,200 หีบ', '', '']].map(r => r.map(tis))), 'S');
  const day = parseLamphunXls(Buffer.from(XLSX.write(wb, { type: 'buffer', bookType: 'biff8' })));
  eq([day.cartons, day.rows[0][LH.indexOf('จำนวน(หีบ)')]], [1200, 1200], 'server ลำพูน: "1,200" → 1200 ในแถว');
}
{
  const base = (bill: string, qty: unknown) => [1, '', 'ร้าน ก', 'ร้าน ก', 'เมือง', 'พะเยา', 'G010', bill, 402263, 'x', qty, '', ''];
  const ok1 = await parseUploadedExcel(fileOf([LH, base('T1', 4), base('', '1,200'), ['', '', '', '', '', '', '', '', '', 'ยอดรวม', '1,204 หีบ', '', '']]), MAP, new Set());
  eq(ok1.records.map(r => r.qty), [4, 1200], 'อัปโหลดลำพูน: แถวเลขบิลว่างแต่มีรหัสสินค้าไม่หลุด + จำนวนข้อความอ่านได้');
  let msg = '';
  try { await parseUploadedExcel(fileOf([LH, base('T1', 4), ['', '', '', '', '', '', '', '', '', 'ยอดรวม', '10 หีบ', '', '']]), MAP, new Set()); }
  catch (e: any) { msg = e.message; }
  ok(msg.includes('ยอดรวม') && msg.includes('10'), `อัปโหลดลำพูน: ยอดรวมไม่ตรง = แจ้งข้อผิดพลาด (ได้ "${msg}")`);
  let msg2 = '';
  try { await parseUploadedExcel(fileOf([LH, base('T1', 4), ['', '', '', '', '', '', '', '', '', 'ยอดรวม', 'สิบหีบ', '', '']]), MAP, new Set()); }
  catch (e: any) { msg2 = e.message; }
  ok(msg2.includes('อ่านตัวเลข'), `อัปโหลดลำพูน: ยอดรวมอ่านไม่ได้ = แจ้งข้อผิดพลาด (Codex P2) (ได้ "${msg2}")`);
  let msg3 = '';
  try { await parseUploadedExcel(fileOf([LH, ['', '', '', '', '', '', '', '', '', 'ยอดรวม', '', '', '']]), MAP, new Set()); }
  catch (e: any) { msg3 = e.message; }
  ok(msg3.includes('อ่านตัวเลข'), `อัปโหลดลำพูน: ยอดรวมช่องว่าง = แจ้งข้อผิดพลาด (Codex P2 รอบ 2) (ได้ "${msg3}")`);
  const empty = await parseUploadedExcel(fileOf([LH, ['', '', '', '', '', '', '', '', '', 'ยอดรวม', 'หีบ', '', '']]), MAP, new Set());
  eq(empty.records.length, 0, 'อัปโหลดลำพูน: วันว่างจริง ("หีบ") = 0 แถว ไม่ error');
}

// ── 6. Export แยกชีทต่อคลัง (ผู้ใช้เลือก "ข." 22 ธ.ค.69) ──
// คำนวณสูตรในไฟล์เอง (SUM(Fa:Fb) / Fa+Fb) → ได้ตัวเลขที่ Excel จะแสดงจริง
const evalCell = (ws: ExcelJS.Worksheet, addr: string): number => {
  const v = ws.getCell(addr).value as any;
  if (typeof v === 'number') return v;
  if (!v || typeof v !== 'object' || !('formula' in v)) return 0;
  const f = String(v.formula);
  const sum = f.match(/^SUM\(([A-Z]+)(\d+):\1(\d+)\)$/);
  if (sum) { let t = 0; for (let r = +sum[2]; r <= +sum[3]; r++) t += evalCell(ws, `${sum[1]}${r}`); return t; }
  if (f === '0') return 0;
  return f.split('+').reduce((t, a) => t + evalCell(ws, a), 0);
};
/** ยอดรวมทั้งสิ้นของชีท = แถวสุดท้ายที่ขึ้นต้น "รวมทั้งสิ้นสุทธิ" */
const grandOf = (ws: ExcelJS.Worksheet, col: string) => {
  for (let r = ws.rowCount; r >= 1; r--) {
    if (String(ws.getCell(`A${r}`).value ?? '').startsWith('รวมทั้งสิ้นสุทธิ')) return { total: evalCell(ws, `${col}${r}`), label: String(ws.getCell(`A${r}`).value) };
  }
  return { total: NaN, label: '' };
};
{
  const rec = (source: string | undefined, province: string, qty: number, truck = '', bill = 'B'): RawRecord =>
    ({ id: Math.random().toString(), province, store: 'ร้าน ' + province, bill, pCode: '1', pName: 'x', qty, truck, ...(source ? { source } : {}) });
  const provs = ['พิษณุโลก', 'พิจิตร'];
  const mixed = [rec('ลำพูน', 'พิษณุโลก', 7), rec('G080', 'พิษณุโลก', 5, 'กข-1'), rec('G080', 'พิจิตร', 3, 'กข-2'), rec('ลำพูน', 'พิจิตร', 2), rec('G080', 'ตาก', 100, 'กข-1')];
  const wb = buildReportWorkbook(mixed, provs);
  eq(wb.worksheets.map(w => w.name), ['G080 แยกจังหวัด', 'G080 ตามทะเบียนรถ', 'ลำพูน แยกจังหวัด', 'ลำพูน ตามทะเบียนรถ'], 'หลายคลัง: ชีทแยกต่อคลัง G080 ก่อน · ลำพูนมีชีททะเบียนด้วย (ผู้ใช้ขอ)');
  const g = grandOf(wb.getWorksheet('G080 แยกจังหวัด')!, 'F');
  eq([g.total, g.label.includes('คลัง G080')], [8, true], 'ชีท G080 ยอดรวม 8 (ไม่รวมลำพูน/จังหวัดที่ไม่ได้เลือก)');
  eq(grandOf(wb.getWorksheet('G080 ตามทะเบียนรถ')!, 'G').total, 8, 'ชีท G080 ทะเบียนรถ ยอดรวม 8');
  eq(grandOf(wb.getWorksheet('ลำพูน แยกจังหวัด')!, 'F').total, 9, 'ชีทลำพูน ยอดรวม 9');
  eq(grandOf(wb.getWorksheet('ลำพูน ตามทะเบียนรถ')!, 'G').total, 9, 'ชีทลำพูน ทะเบียนรถ ยอดรวม 9 (ไม่ระบุทะเบียน)');
  const one = buildReportWorkbook([rec('G080', 'พิษณุโลก', 5, 'กข-1'), rec(undefined, 'พิจิตร', 4)], provs);
  eq(one.worksheets.map(w => w.name), ['รายงานสรุปแยกจังหวัด', 'สรุปยอดตามทะเบียนรถ'], 'คลังเดียว + แถวพิมพ์เพิ่มเอง = ชีทเดิมชื่อเดิม');
  eq(grandOf(one.getWorksheet('รายงานสรุปแยกจังหวัด')!, 'F'), { total: 9, label: 'รวมทั้งสิ้นสุทธิ (พิษณุโลก & พิจิตร)' }, 'คลังเดียว: ยอดรวม/หัวข้อเหมือนเดิม');
  const withManual = buildReportWorkbook([...mixed, rec(undefined, 'พิจิตร', 1)], provs);
  eq(withManual.worksheets.map(w => w.name).at(-1), 'ไม่ระบุคลัง ตามทะเบียนรถ', 'หลายคลัง + แถวพิมพ์เอง: แยกชีท "ไม่ระบุคลัง" ไม่หาย');
  const onlyG = buildReportWorkbook(mixed, ['ตาก']);
  eq([onlyG.worksheets.map(w => w.name), grandOf(onlyG.worksheets[0], 'F').total], [['G080 แยกจังหวัด', 'G080 ตามทะเบียนรถ'], 100],
    'โหลด 2 คลังแต่จังหวัดที่เลือกมีแค่ G080: ยังเป็นชีท G080 ไม่มีชีทลำพูนว่าง (Codex P2)');
  const back = new ExcelJS.Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  eq(back.worksheets.length, 4, 'ไฟล์ที่เขียนออก เปิดกลับได้ครบ 4 ชีท');
  // อัปโหลดไฟล์ G080 (มีคอลัมน์ PO.) ติดป้าย G080 · ไฟล์ลำพูนติดป้ายลำพูน
  const gUp = await parseUploadedExcel(fileOf([G080_HEADER, ['1088', '', 'ร้าน ก', '', '', 'พิจิตร', 'G080', '', 'E1', 1, 'x', 3, '', '', '', '', 'กข-1', '']]), MAP, new Set());
  eq(gUp.records.map(r => r.source), ['G080'], 'อัปโหลด G080: source = G080');
}

// ── 5. ข้อมูลจริง (ต่อเน็ต) ──
if (process.argv.includes('--live')) {
  config({ path: '.env.local', quiet: true });
  const { fetchG080Range } = await import('../server/g080');
  const { fetchLamphunRange, lamphunConfigFromEnv } = await import('../server/lamphun');
  const g = await fetchG080Range({
    baseUrl: (process.env.G080_BASE_URL || '').replace(/\/+$/, ''), user: process.env.G080_USER || '', pass: process.env.G080_PASS || '',
  }, '2026-12-19', '2026-12-19', 1);
  const seven = ['E509957', 'E509974', 'E509984', 'E510014', 'E510028', 'E510034', 'E510048'];
  eq([...g.cancelled.bills].sort(), seven, 'G080 จริง 19 ธ.ค.: ตัดครบ 7 บิลที่ผู้ใช้แจ้ง');
  eq(g.cancelled.rows, 13, 'G080 จริง 19 ธ.ค.: 13 แถว');
  ok(!g.rows.some(r => seven.includes(String(r[8]).trim())), 'G080 จริง: ไม่เหลือแถวของ 7 บิล');
  ok(!g.rows.some(r => isCancelledSet(r[0])), 'G080 จริง: ไม่เหลือแถว CANCEL');
  eq(g.totalRows + g.cancelled.rows, 714, 'G080 จริง: แถวก่อนตัด = 714 (ตรงผลสำรวจ)');
  eq(g.totalQty + g.cancelled.qty, 8905, 'G080 จริง: หีบก่อนตัด = ยอดรวมท้ายไฟล์ 8,905');
  console.log(`  G080 19 ธ.ค.: เหลือ ${g.totalRows} แถว ${g.totalQty} หีบ · ตัด ${g.cancelled.rows} แถว ${g.cancelled.qty} หีบ`);
  const l = await fetchLamphunRange(lamphunConfigFromEnv(process.env), '2026-12-19', '2026-12-19', 1);
  ok(l.totalRows > 0 && l.rows.every(r => r.length === 18), 'ลำพูนจริง 19 ธ.ค.: มีข้อมูล ผัง 18 คอลัมน์');
  ok(!l.rows.some(r => String(r[5]).includes('กรุงเทพ')), 'ลำพูนจริง: แอ็กซ์ตร้าไม่ค้างที่กรุงเทพ');
  ok(l.rows.every(r => /^\d{3,6}$/.test(String(r[9]).trim())), 'ลำพูนจริง: คอลัมน์ J เป็นรหัสสินค้าทุกแถว');
  const gBills = new Set(g.rows.map(r => String(r[8]).trim()));
  ok(!l.rows.some(r => gBills.has(String(r[8]).trim())), 'เลขบิลลำพูนไม่ชนกับ G080 (รวมกันไม่นับซ้ำ)');
  console.log(`  ลำพูน 19 ธ.ค.: ${l.totalRows} แถว ${l.totalQty} หีบ · แอ็กซ์ตร้าสาขาใหม่: ${l.unknownAxtra.join(', ') || 'ไม่มี'}`);
  // Export จริง: แปลงแถวแบบเดียวกับหน้าเว็บ (F/C/I/J/K/L/Q) แล้วดูยอดรวมแต่ละชีท
  const toRec = (src: string) => (r: unknown[], i: number): RawRecord => ({
    id: `${src}-${i}`, province: String(r[5] ?? '').trim(), store: String(r[2] ?? '').trim(), bill: String(r[8] ?? '').trim(),
    pCode: String(r[9] ?? '').trim(), pName: String(r[10] ?? '').trim(), qty: Number(r[11]) || 0, truck: String(r[16] ?? '').trim(), source: src,
  });
  const all = [...g.rows.map(toRec('G080')), ...l.rows.map(toRec('ลำพูน'))];
  const live = buildReportWorkbook(all, [...new Set(all.map(r => r.province))]);
  const totals = Object.fromEntries(live.worksheets.map(w => [w.name, grandOf(w, w.name.includes('ทะเบียน') ? 'G' : 'F').total]));
  eq(totals, { 'G080 แยกจังหวัด': g.totalQty, 'G080 ตามทะเบียนรถ': g.totalQty, 'ลำพูน แยกจังหวัด': l.totalQty, 'ลำพูน ตามทะเบียนรถ': l.totalQty }, 'Export จริง 19 ธ.ค.: ยอดแต่ละชีทตรงกับที่ดึงมา');
  console.log('  Export 19 ธ.ค.:', totals);
}

console.log(`\nผ่าน ${pass} · ไม่ผ่าน ${fail}`);
process.exit(fail ? 1 : 0);
