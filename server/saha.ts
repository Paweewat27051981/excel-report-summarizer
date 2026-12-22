/**
 * กติกาข้อมูลสหพัฒน์ที่ใช้ร่วมกันทั้งฝั่ง Node (server/*) และหน้าเว็บ (src/*) — ไฟล์นี้ต้องไม่มีโค้ดเฉพาะ Node
 *
 * ลอกจากโปรเจกต์ logistics-delivery-kpi-management (services/sahaLamphunStore.ts + backend/src/g080/lamphunIssue.ts)
 *   สหพัฒน์มี 2 ระบบ คนละเว็บ:  ศรีราชา = trg080 (G002/G080/G193) · ลำพูน = trg10Cloud (G010/G101)
 *   ไฟล์ลำพูนไม่มีคอลัมน์ PO./น้ำหนัก/ปริมาตร/ทะเบียน → ตำแหน่งคอลัมน์เลื่อน ⇒ จัดให้ตรงผัง G080 ก่อนใช้
 */

/** หัวตารางไฟล์ "ข้อมูลการเบิก" ของ G080 (A..R) — ผังที่หน้าเว็บอ่านด้วย Column Mapping F/C/I/J/K/L/Q */
export const G080_HEADER = [
  'เลขที่ชุด', 'วันที่หน้าบิล', 'ร้านค้า', 'ร้านสาขา', 'อำเภอ', 'จังหวัด', 'คลังสินค้า', 'PO.', 'เลขที่บิล',
  'รหัสสินค้า', 'ชื่อสินค้า', 'จำนวน(หีบ)', 'วันที่ลูกค้ารับ', 'เหตุผล', 'น้ำหนัก', 'ปริมาตร', 'ทะเบียน', 'SNNO',
];

/** คอลัมน์ที่ไฟล์ลำพูนต้องมี (ตรวจกับข้อมูลจริงในโปรเจกต์ KPI 17 พ.ย.–16 ธ.ค.69) */
export const LAMPHUN_REQUIRED = [
  'เลขที่ชุด', 'วันที่หน้าบิล', 'ร้านค้า', 'ร้านสาขา', 'อำเภอ', 'จังหวัด', 'คลังสินค้า', 'เลขที่บิล',
  'รหัสสินค้า', 'ชื่อสินค้า', 'จำนวน(หีบ)',
];

/** บิลที่สหพัฒน์ยกเลิก — ช่อง "เลขที่ชุด" เขียน CANCEL (ผู้ใช้สั่ง 22 ธ.ค.69 ให้ระบบตัดออกเอง) */
export const isCancelledSet = (setNo: unknown): boolean => /^cancel/i.test(String(setNo ?? '').trim());

/**
 * ซีพี แอ็กซ์ตร้า จากคลังลำพูน: ช่องร้านค้า = สำนักงานใหญ่ · จังหวัด = กรุงเทพฯ ทุกสาขา · สาขาจริงอยู่ช่อง "ร้านสาขา"
 * (ไฟล์ G080 กลับกัน: ร้านค้า = "ซีพี แอ็กซ์ตร้า พิษณุโลก" · จังหวัด = จังหวัดสาขา)
 * ⇒ แปลงเป็นชื่อร้าน/จังหวัดแบบเดียวกับ G080 ไม่งั้นแถวไปกองที่ "กรุงเทพมหานคร" แล้วหลุดตัวกรองจังหวัดเงียบๆ
 * ใช้ชื่อเต็มเท่านั้น ห้ามหาชื่อจังหวัดแบบ substring (KPI เคยจับชื่อคนเป็นจังหวัด) · "สมเกียร์ต2" = แอ็กซ์ตร้า พิจิตร
 */
export const AXTRA_BRANCHES: Record<string, { store: string; prov: string }> = {
  'ซีพีแอ็กซ์ตร้ากำแพงเพชร': { store: 'ซีพี แอ็กซ์ตร้า กำแพงเพชร', prov: 'กำแพงเพชร' },
  'ซีพีแอ็กซ์ตร้าสุโขทัย': { store: 'ซีพี แอ็กซ์ตร้า สุโขทัย', prov: 'สุโขทัย' },
  'ซีพีแอ็กซ์ตร้าพิษณุโลก': { store: 'ซีพี แอ็กซ์ตร้า พิษณุโลก', prov: 'พิษณุโลก' },
  'ซีพีแอ็กซ์ตร้าพิษณุโลก2': { store: 'ซีพี แอ็กซ์ตร้าพิษณุโลก 2', prov: 'พิษณุโลก' },
  'ซีพีแอ็กซ์ตร้าพิจิตร': { store: 'ซีพี แอ็กซ์ตร้า พิจิตร', prov: 'พิจิตร' },
  'สมเกียร์ต2': { store: 'ซีพี แอ็กซ์ตร้า พิจิตร', prov: 'พิจิตร' },
  'ซีพีแอ็กซ์ตร้าพะเยา': { store: 'ซีพี แอ็กซ์ตร้า พะเยา', prov: 'พะเยา' },
  'ซีพีแอ็กซ์ตร้าเชียงราย': { store: 'ซีพี แอ็กซ์ตร้า เชียงราย', prov: 'เชียงราย' },
  'ซีพีแอ็กซ์ตร้าแม่สาย': { store: 'ซีพี แอ็กซ์ตร้า แม่สาย', prov: 'เชียงราย' },
};
const axtraKey = (s: unknown) => String(s ?? '').replace(/\s+/g, '').replace(/แอ๊กซ์/g, 'แอ็กซ์');

/**
 * ร้านที่ไฟล์ลำพูนลงจังหวัดตามที่อยู่ แต่ไฟล์ G080 ลงเป็นสาขาที่รับผิดชอบกระจาย (คอลัมน์ F = ฮับ)
 * ⇒ ให้ลำพูนนับเหมือน G080 · คีย์ = ชื่อร้านตัดช่องว่าง (ขึ้นต้นด้วย) + จังหวัดในไฟล์ลำพูน
 * ผู้ใช้สั่ง 22 ธ.ค.69: "ร้านพีบี หล่มสัก ที่มาจากลำพูน นับเป็นพิษณุโลกเหมือนใน G080" (ลำพูน 30 วัน = 250 หีบ)
 * ร้านใหม่ = ถามผู้ใช้ก่อนเพิ่ม ห้ามเดาจากที่อยู่
 */
const LAMPHUN_STORE_HUB: { storePrefix: string; fromProv: string; hub: string }[] = [
  { storePrefix: 'บริษัทพีบีเจริญรุ่งเรืองเทรดดิ้ง', fromProv: 'เพชรบูรณ์', hub: 'พิษณุโลก' },
];

/** หัวตารางเป็นไฟล์ลำพูนไหม: มีครบทุกคอลัมน์ลำพูน แต่ไม่มี "PO." (ไฟล์ G080 มี) */
export function isLamphunHeader(header: string[]): boolean {
  const h = header.map(c => String(c ?? '').trim());
  return LAMPHUN_REQUIRED.every(c => h.includes(c)) && !h.includes('PO.');
}

/**
 * แถวไฟล์ลำพูน 1 แถว → แถวผัง G080 (A..R) · คอลัมน์ที่ลำพูนไม่มี (PO./น้ำหนัก/ทะเบียน…) = ว่าง
 * คืน unknownAxtra = ชื่อสาขาแอ็กซ์ตร้าที่ยังไม่อยู่ในตาราง (คงค่าเดิมไว้ ไม่เดา — ให้หน้าเว็บแจ้งผู้ใช้)
 */
// เรียกเฉพาะแถวจากระบบ/ไฟล์ลำพูน → ไม่เช็กช่องคลังซ้ำ (ค่าคลังสะกดต่างไป เช่น "G010 ลำพูน" จะทำให้ข้ามการแก้แอ็กซ์ตร้าเงียบๆ)
export function lamphunRowToG080(header: string[], row: unknown[]): { row: unknown[]; unknownAxtra: string | null } {
  const h = header.map(c => String(c ?? '').trim());
  const out: unknown[] = G080_HEADER.map(name => {
    const i = h.indexOf(name);
    return i >= 0 ? (row[i] ?? '') : '';
  });
  const at = (name: string) => out[G080_HEADER.indexOf(name)];
  let unknownAxtra: string | null = null;
  if (axtraKey(at('ร้านค้า')).includes('ซีพีแอ็กซ์ตร้า')) {
    const hit = AXTRA_BRANCHES[axtraKey(at('ร้านสาขา'))] || AXTRA_BRANCHES[axtraKey(at('ร้านค้า'))];
    if (hit) {
      const hq = at('ร้านค้า');
      out[G080_HEADER.indexOf('ร้านค้า')] = hit.store;
      out[G080_HEADER.indexOf('ร้านสาขา')] = hq;          // สลับให้เหมือน G080 (ร้านสาขา = สำนักงานใหญ่)
      out[G080_HEADER.indexOf('จังหวัด')] = hit.prov;
    } else {
      unknownAxtra = String(at('ร้านสาขา') ?? '').trim() || String(at('ร้านค้า') ?? '').trim();
    }
  }
  const storeKey = axtraKey(at('ร้านค้า'));
  const prov = String(at('จังหวัด') ?? '').trim();
  const hub = LAMPHUN_STORE_HUB.find(h => storeKey.startsWith(h.storePrefix) && prov === h.fromProv);
  if (hub) out[G080_HEADER.indexOf('จังหวัด')] = hub.hub;
  return { row: out, unknownAxtra };
}

export type CancelSummary = { bills: string[]; rows: number; qty: number };

/** อ่านจำนวนหีบจากเซลล์: ตัด , และคำว่า "หีบ" · อ่านไม่ได้ = NaN */
export const parseCartons = (v: unknown): number => {
  const t = String(v ?? '').replace(/,/g, '').replace(/หีบ/g, '').trim();
  return t ? Number(t) : NaN;
};

/**
 * แยกบิลยกเลิกออก **ทั้งใบ** — บรรทัดใดของบิลเป็น CANCEL = ตัดทุกบรรทัดของเลขบิลนั้นในชุดที่ส่งมา (กติกาเดียวกับเว็บ KPI 22 ธ.ค.69)
 * ส่งมาทีละวันเบิก/ทีละไฟล์ เพราะเลขบิล E 6 หลักซ้ำข้ามปี — ห้ามรวมชุดข้ามช่วงยาวแล้วตัดด้วยเลขบิลอย่างเดียว
 * setCol = ตำแหน่ง "เลขที่ชุด" (<0 = ไม่ตัดอะไร) · billCol/qtyCol = ใช้จับทั้งใบ + สรุปให้ผู้ใช้เห็น
 */
export function splitCancelled<T extends unknown[]>(rows: T[], setCol: number, billCol: number, qtyCol: number):
  { live: T[]; cancelled: CancelSummary } {
  if (setCol < 0) return { live: rows, cancelled: { bills: [], rows: 0, qty: 0 } };
  const billOf = (r: T) => String(r[billCol] ?? '').trim();
  const cancelBills = new Set<string>();
  for (const r of rows) if (isCancelledSet(r[setCol]) && billOf(r)) cancelBills.add(billOf(r));
  const live: T[] = [];
  let n = 0, qty = 0;
  for (const r of rows) {
    if (isCancelledSet(r[setCol]) || cancelBills.has(billOf(r))) {
      n++;
      qty += Number(r[qtyCol]) || 0;
    } else {
      live.push(r);
    }
  }
  return { live, cancelled: { bills: [...cancelBills], rows: n, qty } };
}
