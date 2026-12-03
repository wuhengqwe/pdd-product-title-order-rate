import { readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { parseArgs } from 'node:util';
import { analyze, createExport, createSample, findTables, readWorkbook, VERSION } from './core.mjs';

const require = createRequire(import.meta.url);
const XLSX = require('./vendor/xlsx.full.min.js');
const usage = `v${VERSION}
node cli.mjs <新链接模板> <推广报表> <合并结果.xlsx> [--group-by title|product-title] [--template-sheet 工作表] [--report-sheet 工作表]
node cli.mjs --sample template|report <字段模板.xlsx>`;

function selectTable(workbook, kind, name) {
  const tables = findTables(XLSX, workbook, kind);
  const preferred = kind === 'template' ? /原链接/ : /推广报表/;
  const table = name ? tables.find(table => table.name === name) : tables.find(table => preferred.test(table.name)) ?? tables[0];
  if (!table) throw new Error(`工作表「${name}」缺少所需字段。可选 ${tables.map(table => table.name).join('、')}`);
  return table;
}

function writeWorkbook(workbook, path) {
  if (!/\.xlsx$/i.test(path)) throw new Error('输出文件须以 .xlsx 结尾。');
  const bytes = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx', compression: true, cellStyles: true });
  writeFileSync(path, bytes, { flag: 'wx' });
}

try {
  const { values, positionals } = parseArgs({
    allowPositionals: true,
    options: {
      help: { type: 'boolean' },
      sample: { type: 'string' },
      'group-by': { type: 'string', default: 'product-title' },
      'template-sheet': { type: 'string' },
      'report-sheet': { type: 'string' },
    },
  });
  if (values.help) {
    console.log(usage);
  } else if (values.sample) {
    if (!['template', 'report'].includes(values.sample) || positionals.length !== 1) throw new Error(usage);
    writeWorkbook(createSample(XLSX, values.sample), positionals[0]);
    console.log(JSON.stringify({ output: resolve(positionals[0]) }));
  } else {
    if (positionals.length !== 3) throw new Error(usage);
    const [templatePath, reportPath, outputPath] = positionals;
    const templateBook = readWorkbook(XLSX, readFileSync(templatePath));
    const reportBook = readWorkbook(XLSX, readFileSync(reportPath));
    const template = selectTable(templateBook, 'template', values['template-sheet']);
    const report = selectTable(reportBook, 'report', values['report-sheet']);
    const result = analyze(template, report, values['group-by']);
    writeWorkbook(createExport(XLSX, templateBook, template, result), outputPath);
    console.log(JSON.stringify({ version: VERSION, groupBy: result.mode, ...result.counts, issues: result.issues.length, output: resolve(outputPath) }));
  }
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}
