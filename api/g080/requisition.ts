/**
 * Vercel Serverless Function — GET /api/g080/requisition?from=YYYY-MM-DD&to=YYYY-MM-DD
 * ฉบับออนไลน์ของตัวกลางใน vite.config.ts (ให้ทีมงานเครื่องอื่นใช้ปุ่ม "ดึงข้อมูล" ได้)
 *
 * ค่าที่ต้องตั้งใน Vercel → Settings → Environment Variables:
 *   G080_USER / G080_PASS  = บัญชี G080 (ห้ามใส่ในโค้ด)
 *   APP_ACCESS_CODE        = รหัสทีม — เว็บนี้เปิดสาธารณะ ไม่มีรหัสนี้ใครก็ดึงข้อมูลลูกค้าได้
 */
// ⚠️ ต้องมี .js — package.json เป็น "type":"module" และ Vercel แปลงทีละไฟล์เป็น ESM
//    ไม่มีนามสกุล = ERR_MODULE_NOT_FOUND → 500 FUNCTION_INVOCATION_FAILED (เกิดจริง 5 พ.ย.69)
import { fetchG080Range } from '../../server/g080.js';
import { makeRequisitionHandler } from '../../server/requisitionApi.js';

export default makeRequisitionHandler((from, to) => fetchG080Range({
  baseUrl: (process.env.G080_BASE_URL || 'http://83.118.71.78:8101/trg080').replace(/\/+$/, ''),
  user: process.env.G080_USER || '',
  pass: process.env.G080_PASS || '',
}, from, to, 1));   // 1 วัน/ครั้ง: login 10 + ดึง 45 วิ < maxDuration 60 (Codex P2 22 ธ.ค.69) · หน้าเว็บดึงทีละวันอยู่แล้ว
