import test from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const HolidaysTR = require('../js/holidays-tr.js');
const EmptyExcel = require('../js/empty-excel.js');
const ExcelJS = require('exceljs');

test('Türkiye resmi tatilleri doğru tespit ediliyor', () => {
  assert.equal(HolidaysTR.getOfficialHolidayName(2026, 0, 1), 'YILBAŞI');
  assert.equal(HolidaysTR.getOfficialHolidayName(2026, 3, 23), '23 NİSAN');
  assert.equal(HolidaysTR.getOfficialHolidayName(2026, 9, 29), '29 EKİM');
  assert.equal(HolidaysTR.getOfficialHolidayName(2026, 4, 27), 'KURBAN BAY.');
});

test('Boş Excel şablonu hafta sonu ve resmi tatilleri gri işaretleyerek 2 sayfa üretir', async () => {
  const wb = await EmptyExcel.buildEmptyWorkbook({ year: 2026, monthIndex: 9 }); // Ekim 2026 (29 Ekim resmi tatil)
  const buf = await wb.xlsx.writeBuffer();
  const wbRead = new ExcelJS.Workbook();
  await wbRead.xlsx.load(buf);

  assert.equal(wbRead.worksheets.length, 2);
  const ws1 = wbRead.getWorksheet('Puantaj (4011)');
  const ws2 = wbRead.getWorksheet('Manevra & İş Treni');
  assert.ok(ws1);
  assert.ok(ws2);

  // 29 Ekim 2026 (sağ yarıda: 17 + 12 = 29 -> satır 9 + 12*2 = 33) resmi tatil gri (#D9D9D9)
  assert.equal(ws1.getCell('P33').fill.fgColor.argb, 'FFD9D9D9');
  assert.equal(ws1.getCell('Q33').value, '29 EKİM');

  // Veri hücreleri boş olmalı
  assert.equal(ws1.getCell('D9').value, null);
  assert.equal(ws1.getCell('H9').value, null);
});
