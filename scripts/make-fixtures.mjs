#!/usr/bin/env node
/**
 * 生成开发/验收用样例文件。运行：npm run fixtures
 */
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import iconv from 'iconv-lite';
import * as XLSX from 'xlsx';

const root = dirname(dirname(fileURLToPath(import.meta.url)));
const outDir = join(root, 'fixtures');
await mkdir(outDir, { recursive: true });

const out = (name) => join(outDir, name);

async function writeBasic() {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'QuickSheet fixtures';

  const data = wb.addWorksheet('数据');
  data.columns = [
    { header: '名称', key: 'name', width: 18 },
    { header: '数量', key: 'qty', width: 10 },
    { header: '单价', key: 'price', width: 12 },
    { header: '日期', key: 'date', width: 14 },
    { header: '完成', key: 'done', width: 10 },
    { header: '备注', key: 'note', width: 24 },
  ];
  data.addRows([
    { name: '苹果', qty: 12, price: 3.5, date: new Date(Date.UTC(2026, 0, 5)), done: true, note: '华北仓' },
    { name: '香蕉', qty: 8, price: 2.25, date: new Date(Date.UTC(2026, 0, 6)), done: false, note: '' },
    { name: '橙子', qty: 20, price: 4.8, date: new Date(Date.UTC(2026, 1, 14)), done: true, note: '含运输费' },
    { name: '西瓜', qty: 3, price: 18, date: new Date(Date.UTC(2026, 2, 1)), done: false, note: '整箱' },
    { name: '葡萄', qty: 15, price: 9.9, date: new Date(Date.UTC(2026, 3, 20)), done: true, note: '' },
  ]);
  data.getColumn('price').numFmt = '0.00';
  data.getColumn('date').numFmt = 'yyyy-mm-dd';
  data.eachRow((row, i) => {
    if (i === 1) row.font = { bold: true };
  });

  const summary = wb.addWorksheet('汇总');
  summary.getCell('A1').value = '品类';
  summary.getCell('B1').value = '金额';
  summary.getCell('A1').font = { bold: true };
  summary.getCell('B1').font = { bold: true };
  summary.getCell('A2').value = '苹果';
  summary.getCell('B2').value = { formula: '数据!B2*数据!C2', result: 42 };
  summary.getCell('A3').value = '香蕉';
  summary.getCell('B3').value = { formula: '数据!B3*数据!C3', result: 18 };
  summary.getCell('A4').value = '合计';
  summary.getCell('B4').value = { formula: 'SUM(B2:B3)', result: 60 };
  summary.getColumn(1).width = 14;
  summary.getColumn(2).width = 14;

  const empty = wb.addWorksheet('说明');
  empty.getCell('A1').value = '这是 basic.xlsx 的第三个工作表，用于验证多表切换。';
  empty.getColumn(1).width = 46;

  await wb.xlsx.writeFile(out('basic.xlsx'));
}

async function writeStyled() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('报表');
  ws.mergeCells('A1:D1');
  const title = ws.getCell('A1');
  title.value = '2026 年销售月报（样例）';
  title.font = { bold: true, size: 16, color: { argb: 'FF1D4ED8' } };
  title.alignment = { horizontal: 'center', vertical: 'middle' };
  title.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDBEAFE' } };
  ws.getRow(1).height = 34;

  const headers = ['地区', '销售额', '增长率', '负责人'];
  headers.forEach((h, i) => {
    const cell = ws.getCell(2, i + 1);
    cell.value = h;
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2563EB' } };
    cell.alignment = { horizontal: 'center' };
  });

  const rows = [
    ['华东', 128000, 0.128, '张敏'],
    ['华南', 96500, 0.073, '李强'],
    ['华北', 73200, -0.021, '王芳'],
    ['西部', 41800, 0.164, '陈晨'],
  ];
  rows.forEach((r, i) => ws.addRow(r));
  for (let r = 3; r <= 6; r += 1) {
    ws.getCell(r, 2).numFmt = '#,##0';
    ws.getCell(r, 3).numFmt = '0.0%';
    if (r % 2 === 0) {
      for (let c = 1; c <= 4; c += 1) {
        ws.getCell(r, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
      }
    }
  }
  ws.getCell('A8').value = '合计';
  ws.getCell('A8').font = { bold: true };
  ws.getCell('B8').value = { formula: 'SUM(B3:B6)', result: 339500 };
  ws.getCell('B8').numFmt = '#,##0';
  ws.getCell('B8').font = { bold: true };

  ws.columns.forEach((col, i) => {
    col.width = [14, 16, 12, 14][i];
  });
  ws.eachRow((row) => {
    row.alignment = { ...row.alignment, vertical: 'middle' };
  });
  ws.getCell('D3').font = { italic: true, color: { argb: 'FF0F766E' } };

  await wb.xlsx.writeFile(out('styled.xlsx'));
}

async function writeLarge() {
  const rows = 50000;
  const cols = 10;
  const aoa = new Array(rows);
  aoa[0] = ['编号', '名称', '数量', '单价', '金额', '日期', '状态', '地区', '负责人', '备注'];
  for (let r = 1; r < rows; r += 1) {
    const row = new Array(cols);
    row[0] = r;
    row[1] = `商品 ${String(r).padStart(5, '0')}`;
    row[2] = (r % 97) + 1;
    row[3] = Number(((r % 50) + 1.5).toFixed(2));
    row[4] = Number((row[2] * row[3]).toFixed(2));
    row[5] = `2026-${String((r % 12) + 1).padStart(2, '0')}-${String((r % 28) + 1).padStart(2, '0')}`;
    row[6] = r % 3 === 0 ? '待处理' : '完成';
    row[7] = ['华东', '华南', '华北', '西部'][r % 4];
    row[8] = ['张敏', '李强', '王芳', '陈晨'][r % 4];
    row[9] = '';
    aoa[r] = row;
  }
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = Array.from({ length: cols }, () => ({ wch: 14 }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '大数据');
  const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'buffer', compression: true });
  await writeFile(out('large.xlsx'), buf);
  console.log(`large.xlsx: ${(buf.length / 1048576).toFixed(1)} MB`);
}

async function writeLegacyXls() {
  const aoa = [
    ['旧版表格', '数值', '日期', '备注'],
    ['alpha', 1, '2025-12-01', 'BIFF8'],
    ['中文', 2.5, '2025-12-02', '兼容性'],
    ['', null, '', '空值'],
  ];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [{ wch: 14 }, { wch: 10 }, { wch: 14 }, { wch: 18 }];
  ws['B2'].z = '0.00';
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '旧版');
  const buf = XLSX.write(wb, { bookType: 'biff8', type: 'buffer' });
  await writeFile(out('legacy.xls'), buf);
}

async function writeCsvFixtures() {
  const csvBody = [
    '编号,姓名,城市,金额,备注',
    '001,张三,北京,1234.50,"含逗号, 和引号 ""测试"""',
    '002,李四,上海,89.00,"多行\n备注"',
    '003,王五,广州,0,前导零保留：000123',
    '004,赵六,深圳,42.75,',
  ].join('\r\n') + '\r\n';
  await writeFile(out('utf8-bom.csv'), Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(csvBody, 'utf8')]));
  await writeFile(out('gbk.csv'), iconv.encode(csvBody.replace(/\r\n/g, '\n'), 'gbk'));

  const tsv = ['ID\t产品\t价格\t启用', '1\t无线鼠标\t129\t是', '2\t机械键盘\t399\t否', '3\t显示器\t1599\t是'].join('\n') + '\n';
  await writeFile(out('simple.tsv'), Buffer.from(tsv, 'utf8'));
}

async function writeRisky() {
  const base = await readFile(out('styled.xlsx'));
  const zip = await JSZip.loadAsync(base);
  zip.file('xl/charts/chart1.xml', '<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>');
  zip.file('xl/charts/_rels/chart1.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
  zip.file('xl/media/image1.png', Buffer.from('89504e470d0a1a0a', 'hex'));
  const buf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  await writeFile(out('risky.xlsx'), buf);
}

await writeBasic();
await writeStyled();
await writeLegacyXls();
await writeCsvFixtures();
await writeRisky();
await writeLarge();
console.log('fixtures written to', outDir);
