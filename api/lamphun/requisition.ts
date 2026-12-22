/**
 * Vercel Serverless Function — GET /api/lamphun/requisition?from=YYYY-MM-DD&to=YYYY-MM-DD
 * ดึงงานเบิกสหพัฒน์ คลังลำพูน (G010/G101) จาก app.sslog.co.th/trg10Cloud · คืนแถวผัง G080 (ผู้ใช้สั่ง 22 ธ.ค.69)
 * Vercel env: ใช้ G080_USER/G080_PASS เดิมได้ (ตั้ง LAMPHUN_USER/LAMPHUN_PASS/LAMPHUN_GETID แยกได้ถ้าบัญชีต่างกัน)
 *             + APP_ACCESS_CODE ตัวเดียวกับ G080
 */
import { fetchLamphunRange, lamphunConfigFromEnv } from '../../server/lamphun.js';
import { makeRequisitionHandler } from '../../server/requisitionApi.js';

export default makeRequisitionHandler((from, to) => fetchLamphunRange(lamphunConfigFromEnv(process.env), from, to, 1));   // 1 วัน/ครั้ง ให้ทันลิมิต 60 วิของ Vercel (Codex P2)
