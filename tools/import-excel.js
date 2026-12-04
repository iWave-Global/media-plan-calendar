#!/usr/bin/env node
// Usage: node tools/import-excel.js <Media_Plan.xlsx> [data/posts.json]
// Converts the monthly "Media Plan Calendar" workbook into data/posts.json for the website.
const path = require('path');
const fs = require('fs');
const ExcelJS = require('exceljs');
const MPCExcel = require('../js/excel-io.js');
const M = require('../js/model.js');

(async () => {
  const [src, out = path.join(__dirname, '..', 'data', 'posts.json')] = process.argv.slice(2);
  if (!src) { console.error('Usage: node tools/import-excel.js <workbook.xlsx> [out.json]'); process.exit(1); }
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(src);
  const { posts, months } = MPCExcel.parseWorkbook(wb);
  const data = { version: 1, updatedAt: new Date().toISOString(), channels: M.CHANNELS, months, posts };
  fs.writeFileSync(out, JSON.stringify(data, null, 1));
  console.log(`Wrote ${posts.length} posts across ${months.length} months to ${out}`);
})();
