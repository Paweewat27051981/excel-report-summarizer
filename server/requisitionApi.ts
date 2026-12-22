/**
 * ตัวรับคำขอ Vercel ที่ใช้ร่วมกันของ /api/g080/requisition และ /api/lamphun/requisition
 *   GET ?from=YYYY-MM-DD&to=YYYY-MM-DD · header x-access-code = env APP_ACCESS_CODE (เว็บเปิดสาธารณะ ไม่มีรหัสนี้ใครก็ดึงข้อมูลลูกค้าได้)
 * ⚠️ ดึงได้ครั้งละ 1 วัน (login 10 + ดึง 45 วิ ต้องไม่เกิน maxDuration 60 วิ · คำตอบจำกัด ~4.5MB) — หน้าเว็บวนดึงทีละวันเอง
 */
import type { IncomingMessage, ServerResponse } from 'http';
import { timingSafeEqual } from 'crypto';

export const sendJson = (res: ServerResponse, status: number, body: unknown) => {
  res.statusCode = status;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');   // ข้อมูลลูกค้า ห้าม CDN เก็บ
  res.end(JSON.stringify(body));
};

/** เทียบรหัสแบบเวลาคงที่ กันเดารหัสจากเวลาตอบ */
const sameCode = (a: string, b: string) => {
  const x = Buffer.from(a), y = Buffer.from(b);
  return x.length === y.length && timingSafeEqual(x, y);
};

export function makeRequisitionHandler(fetchRange: (from: string, to: string) => Promise<unknown>) {
  return async function handler(req: IncomingMessage, res: ServerResponse) {
    if (req.method !== 'GET') return sendJson(res, 405, { error: 'Method not allowed' });

    const code = process.env.APP_ACCESS_CODE || '';
    if (!code) return sendJson(res, 503, { error: 'ผู้ดูแลยังไม่ได้ตั้งรหัสทีม (APP_ACCESS_CODE) ใน Vercel' });
    const given = String(req.headers['x-access-code'] || '');
    if (!given || !sameCode(given, code)) return sendJson(res, 401, { error: 'รหัสทีมไม่ถูกต้อง', needCode: true });

    const url = new URL(req.url || '/', 'http://localhost');
    const from = url.searchParams.get('from') || '';
    const to = url.searchParams.get('to') || from;
    try {
      sendJson(res, 200, await fetchRange(from, to));
    } catch (e: any) {
      sendJson(res, 502, { error: String(e?.message || e) });
    }
  };
}
