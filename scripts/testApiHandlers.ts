/** ทดสอบ Vercel function ทั้ง 2 ตัว (G080 + ลำพูน): 503 ไม่มีรหัสทีม · 401 รหัสผิด · 405 ไม่ใช่ GET · 200 ดึงจริง (--live) */
import { config } from 'dotenv';
config({ path: '.env.local', quiet: true });
import g080 from '../api/g080/requisition';
import lamphun from '../api/lamphun/requisition';
let fail = 0;
const call = (h: any, method: string, code: string | null, url: string) => new Promise<{ status: number; body: any }>(resolve => {
  const req: any = { method, url, headers: code ? { 'x-access-code': code } : {} };
  const res: any = { statusCode: 0, setHeader() {}, end(b: string) { resolve({ status: this.statusCode, body: JSON.parse(b) }); } };
  h(req, res);
});
const expect = (name: string, got: number, want: number) => { if (got !== want) { fail++; console.log('  ✗', name, got, '≠', want); } };
for (const [name, h] of [['g080', g080], ['lamphun', lamphun]] as const) {
  delete process.env.APP_ACCESS_CODE;
  expect(`${name} 503`, (await call(h, 'GET', 'x', '/?from=2026-12-19')).status, 503);
  process.env.APP_ACCESS_CODE = 'test-code-123';
  expect(`${name} 401`, (await call(h, 'GET', 'wrong', '/?from=2026-12-19')).status, 401);
  expect(`${name} 401 ไม่มีรหัส`, (await call(h, 'GET', null, '/?from=2026-12-19')).status, 401);
  expect(`${name} 405`, (await call(h, 'POST', 'test-code-123', '/?from=2026-12-19')).status, 405);
  expect(`${name} 502 เกิน 1 วัน`, (await call(h, 'GET', 'test-code-123', '/?from=2026-12-18&to=2026-12-19')).status, 502);
  if (process.argv.includes('--live')) {
    const r = await call(h, 'GET', 'test-code-123', '/?from=2026-12-19&to=2026-12-19');
    expect(`${name} 200`, r.status, 200);
    console.log(`  ${name} 200: ${r.body.totalRows} แถว ${r.body.totalQty} หีบ · ตัด CANCEL ${r.body.cancelled?.bills?.length ?? '-'} บิล`);
  }
}
console.log(fail ? `ไม่ผ่าน ${fail}` : 'ผ่านทั้งหมด');
process.exit(fail ? 1 : 0);
