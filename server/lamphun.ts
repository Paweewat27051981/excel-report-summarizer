/**
 * ลำพูน (สหพัฒน์ คลัง G010/G101) — ดึงไฟล์ "ข้อมูลการเบิก" จาก https://app.sslog.co.th/trg10Cloud
 * คู่แฝดของ server/g080.ts (ศรีราชา) · ผู้ใช้สั่ง 22 ธ.ค.69 "ต้องเพิ่ม ลำพูน ด้วย ไปดูต้นแบบที่เว็บ KPI"
 *
 * ลอกกลไกจากโปรเจกต์ logistics-delivery-kpi-management (backend/src/g080/lamphun.ts + lamphunIssue.ts):
 *   issue.php?getid=<รหัสขนส่ง> + ปุ่ม "รายงาน" → .xls (BIFF, TIS-620) · ระบบปัจจุบันไม่บังคับ login (ลองไว้เผื่อ)
 *   ⚠️ วันที่มี 1 แถว ไฟล์หนักเท่าวันว่างเป๊ะ ⇒ ห้ามตัดสินวันว่างจากขนาดไฟล์ ใช้บรรทัด "ยอดรวม" ท้ายไฟล์แทน
 *   ⚠️ ไม่มีคอลัมน์ PO./น้ำหนัก/ทะเบียน ⇒ หาคอลัมน์จากชื่อหัว แล้วจัดเป็นผัง G080 (server/saha.ts)
 *   ⚠️ เลขบิลลำพูนไม่ชนกับ G080 (KPI ตรวจ 2,608 vs 56,486 บิล) ⇒ รวม 2 คลังเป็นชุดเดียวได้ไม่นับซ้ำ
 */
import * as XLSX from 'xlsx';
import { cp874, dateRange, toDdmmyyyy, type G080DaySummary, type G080Result } from './g080.js';
import { G080_HEADER, LAMPHUN_REQUIRED, lamphunRowToG080, parseCartons, splitCancelled, type CancelSummary } from './saha.js';

export type LamphunConfig = { baseUrl: string; user: string; pass: string; getid: string };

const isXls = (b: Buffer) => b.length >= 8 && b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0;

/** login — ไม่ผ่านก็ดึงต่อได้ (ระบบลำพูนตอนนี้ไม่บังคับ session) · คืน cookie หรือ '' */
async function tryLogin(cfg: LamphunConfig): Promise<string> {
  if (!cfg.user || !cfg.pass) return '';
  try {
    const r = await fetch(`${cfg.baseUrl}/login.php`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({ username: cfg.user, password: cfg.pass }),
      redirect: 'manual',
      signal: AbortSignal.timeout(10000),
    });
    const m = (r.headers.get('set-cookie') || '').match(/PHPSESSID=[^;]+/);
    return m ? m[0] : '';
  } catch {
    return '';
  }
}

async function fetchDay(cfg: LamphunConfig, cookie: string, iso: string): Promise<Buffer> {
  const headers: Record<string, string> = { 'Content-Type': 'application/x-www-form-urlencoded' };
  if (cookie) headers.Cookie = cookie;
  const r = await fetch(`${cfg.baseUrl}/issue.php?getid=${encodeURIComponent(cfg.getid)}`, {
    method: 'POST',
    headers,
    body: new URLSearchParams({ date_from: toDdmmyyyy(iso), date_to: toDdmmyyyy(iso), getfinv: '', report: '  รายงาน  ' }),
    // login 10 + ดึง 1 วัน 45 < 60 วิ (Vercel maxDuration) — จะได้ตอบ error เป็นข้อความไทย ไม่ใช่ 504 เปล่าๆ
    signal: AbortSignal.timeout(45000),
  });
  if (!r.ok) throw new Error(`ลำพูนตอบ HTTP ${r.status}`);
  const buf = Buffer.from(await r.arrayBuffer());
  if (!isXls(buf)) throw new Error('ระบบลำพูนไม่คืนไฟล์ Excel (อาจต้อง login หรือระบบเปลี่ยนรูปแบบ)');
  return buf;
}

/** อ่านไฟล์ 1 วัน — รูปแบบเปลี่ยน/ยอดหีบไม่ตรงบรรทัด "ยอดรวม" = throw (ห้ามปล่อยข้อมูลขาดเงียบๆ) */
export function parseLamphunXls(buf: Buffer): { header: string[]; rows: unknown[][]; cartons: number } {
  const wb = XLSX.read(buf, { type: 'buffer', codepage: 1252 });
  const raw: unknown[][] = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
  const all = raw.map(r => r.map(cp874));
  const hr = all.findIndex(r => r.some(c => String(c).trim() === 'รหัสสินค้า'));
  if (hr < 0) throw new Error('หาหัวตาราง "รหัสสินค้า" ไม่เจอ — ระบบลำพูนอาจเปลี่ยนรูปแบบไฟล์');
  const header = all[hr].map(c => String(c).trim());
  const missing = LAMPHUN_REQUIRED.filter(h => !header.includes(h));
  if (missing.length) throw new Error(`ไฟล์ลำพูนขาดคอลัมน์ ${missing.join(', ')} — ระบบอาจเปลี่ยนรูปแบบ`);

  const iCode = header.indexOf('รหัสสินค้า'), iQty = header.indexOf('จำนวน(หีบ)'), iBill = header.indexOf('เลขที่บิล');
  const num = parseCartons;
  const rows: unknown[][] = [];
  let total: number | null = null, cartons = 0;
  for (const r of all.slice(hr + 1)) {
    if (r.some(c => String(c).trim() === 'ยอดรวม')) {
      total = /^(หีบ)?$/.test(String(r[iQty] ?? '').trim()) ? 0 : num(r[iQty]);   // วันว่างจริงเขียนแค่ "หีบ"
      if (!Number.isFinite(total)) throw new Error(`อ่านบรรทัด "ยอดรวม" ไม่ได้ ("${r[iQty]}")`);
      continue;
    }
    if (!String(r[iBill] ?? '').trim()) continue;   // แถวว่างท้ายไฟล์
    // มีเลขบิลแต่รหัส/จำนวนอ่านไม่ได้ = ข้อมูลผิดรูป ห้ามข้ามเงียบ
    const q = num(r[iQty]);
    if (!/^\d{3,6}$/.test(String(r[iCode] ?? '').trim()) || !Number.isFinite(q)) {
      throw new Error(`บิล ${r[iBill]} มีรหัสสินค้า/จำนวนที่อ่านไม่ได้ ("${r[iCode]}" / "${r[iQty]}")`);
    }
    cartons += q;
    // เขียนจำนวนที่อ่านแล้วกลับเข้าแถว — ค่าแบบข้อความ "1,200" ให้หน้าเว็บ Number() ได้ NaN → 0 หีบ (code-review 22 ธ.ค.69)
    const fixed = [...r];
    fixed[iQty] = q;
    rows.push(fixed);
  }
  if (total === null) throw new Error('ไม่พบบรรทัด "ยอดรวม" ท้ายไฟล์ — ไฟล์อาจมาไม่ครบ');   // วันว่างจริงก็มีบรรทัดนี้
  if (Math.abs(total - cartons) > 0.001) throw new Error(`ยอดหีบไม่ตรง: อ่านได้ ${cartons} แต่ท้ายไฟล์เขียน ${total}`);
  return { header, rows, cartons };
}

/**
 * ดึงงานเบิกลำพูนช่วงวัน → แถวผัง G080 (หน้าเว็บใช้ Column Mapping เดิมได้เลย)
 * ⚠️ วันใดพลาด = ยกเลิกทั้งช่วง — ห้ามถือเป็น "วันว่าง" ไม่งั้นยอดขาดหายเงียบๆ
 */
export async function fetchLamphunRange(cfg: LamphunConfig, fromIso: string, toIso: string, maxDays = 31): Promise<G080Result> {
  const days = dateRange(fromIso, toIso);
  if (days.length > maxDays) throw new Error(`ช่วงวันยาวเกินไป (${days.length} วัน) — ดึงได้ไม่เกิน ${maxDays} วันต่อครั้ง`);

  const cookie = await tryLogin(cfg);
  const rows: unknown[][] = [];
  const summary: G080DaySummary[] = [];
  const cancelled: CancelSummary = { bills: [], rows: 0, qty: 0 };
  const unknownAxtra = new Set<string>();
  const iSet = G080_HEADER.indexOf('เลขที่ชุด'), iBill = G080_HEADER.indexOf('เลขที่บิล'), iQty = G080_HEADER.indexOf('จำนวน(หีบ)');

  for (const iso of days) {
    let day: ReturnType<typeof parseLamphunXls>;
    try {
      day = parseLamphunXls(await fetchDay(cfg, cookie, iso));
    } catch (e: any) {
      throw new Error(`ดึงวันเบิก ${iso} จากลำพูนไม่สำเร็จ (${e?.message || e}) — ยกเลิกทั้งช่วงกันข้อมูลขาด ลองใหม่อีกครั้ง`);
    }
    const mapped = day.rows.map(r => {
      const m = lamphunRowToG080(day.header, r);
      if (m.unknownAxtra) unknownAxtra.add(m.unknownAxtra);
      return m.row;
    });
    // ต้นทางลำพูนตัด CANCEL ให้แล้ว (บันทึก KPI) แต่ตัดซ้ำไว้กันกรณีระบบเปลี่ยน — ทำหลังเทียบยอดรวมแล้ว
    const cut = splitCancelled(mapped, iSet, iBill, iQty);
    cancelled.rows += cut.cancelled.rows;
    cancelled.qty += cut.cancelled.qty;
    for (const b of cut.cancelled.bills) if (!cancelled.bills.includes(b)) cancelled.bills.push(b);
    rows.push(...cut.live);
    summary.push({ date: iso, rows: cut.live.length, qty: day.cartons - cut.cancelled.qty, empty: cut.live.length === 0 });
  }

  return {
    header: G080_HEADER,
    rows,
    days: summary,
    totalRows: rows.length,
    totalQty: summary.reduce((a, d) => a + d.qty, 0),
    fromIso,
    toIso,
    cancelled,
    unknownAxtra: [...unknownAxtra],
  };
}

/** อ่านค่าตั้งค่าจาก env — รหัส login ใช้ของ G080 ได้ (บัญชีเดียวกัน 082) · ไม่ใส่รหัสในโค้ด */
export function lamphunConfigFromEnv(env: Record<string, string | undefined>): LamphunConfig {
  return {
    baseUrl: (env.LAMPHUN_BASE_URL || 'https://app.sslog.co.th/trg10Cloud').replace(/\/+$/, ''),
    user: env.LAMPHUN_USER || env.G080_USER || '',
    pass: env.LAMPHUN_PASS || env.G080_PASS || '',
    getid: env.LAMPHUN_GETID || env.G080_USER || '082',
  };
}
