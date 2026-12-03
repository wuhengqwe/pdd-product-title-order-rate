export const VERSION = '1.1.0';

const schemas = {
  template: {
    label: '新链接模板',
    columns: {
      id: ['商品ID', '商品ID(必填)'],
      name: ['商品名称', '商品名', '商品名称(必填)'],
    },
  },
  report: {
    label: '推广报表',
    columns: {
      id: ['商品ID', '商品ID(必填)'],
      name: ['商品名称', '商品名'],
      title: ['推广标题', '推广名称'],
      sales: ['净成交笔数', '链接净成交笔数'],
    },
  },
};

export const exportColumns = [
  ['最大净成交笔数', row => row.nameMetrics.max],
  ['大于0的链接数', row => row.nameMetrics.positive],
  ['出单率', row => row.nameMetrics.rate, '0%'],
  ['推广标题', row => row.title],
  ['同商品同推广标题链接数', row => row.titleMetrics?.total],
  ['同商品同推广标题最大净成交笔数', row => row.titleMetrics?.max],
  ['同商品同推广标题大于0的链接数', row => row.titleMetrics?.positive],
  ['同商品同推广标题出单率', row => row.titleMetrics?.rate, '0.00%'],
  ['推广标题匹配状态', row => row.status],
  ['推广报表商品名称', row => row.reportName],
];

const clean = value => String(value ?? '').trim();

// Match the old page's product-name normalization.
function nameKey(value) {
  return clean(value)
    .replace(/[\uFF01-\uFF5E]/g, char => String.fromCharCode(char.charCodeAt(0) - 0xFEE0))
    .replace(/\s+/g, '')
    .toLowerCase();
}

function productId(cell) {
  if (!cell || cell.f) return null;
  if (cell.t === 'n') {
    if (!Number.isSafeInteger(cell.v) || cell.v < 0 || cell.v >= 1e15) return null;
    if (/^0\d+$/.test(cell.w ?? '')) return cell.w;
  }
  const value = clean(cell.v);
  return /^\d+$/.test(value) ? value : null;
}

function netOrders(value) {
  const input = clean(value).normalize('NFKC');
  if (!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?$/.test(input)) return null;
  const number = Number(input.replace(/,/g, ''));
  return Number.isSafeInteger(number) ? number : null;
}

export function readWorkbook(XLSX, bytes) {
  return XLSX.read(bytes, { cellFormula: true });
}

export function findTables(XLSX, workbook, kind) {
  const schema = schemas[kind];
  const tables = [];
  const errors = [];
  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name];
    if (!sheet['!ref']) continue;
    const range = XLSX.utils.decode_range(sheet['!ref']);
    const get = (r, c) => sheet[XLSX.utils.encode_cell({ r, c })];
    for (let header = range.s.r; header <= Math.min(range.e.r, range.s.r + 24); header++) {
      const headers = new Map();
      for (let col = range.s.c; col <= range.e.c; col++) {
        const key = nameKey(get(header, col)?.v);
        if (!key) continue;
        if (!headers.has(key)) headers.set(key, []);
        headers.get(key).push(col);
      }
      const columns = {};
      const ambiguous = [];
      for (const [field, aliases] of Object.entries(schema.columns)) {
        const primary = field === 'sales' ? headers.get('链接净成交笔数') : null;
        const matches = primary ?? aliases.flatMap(alias => headers.get(nameKey(alias)) ?? []);
        if (matches.length > 1) ambiguous.push(aliases[0]);
        columns[field] = matches[0];
      }
      if (!Object.values(columns).every(Number.isInteger)) continue;
      if (ambiguous.length) {
        errors.push(`「${name}」第 ${header + 1} 行有重复或并存列 ${ambiguous.join('、')}`);
        break;
      }
      tables.push({ name, source: schema.label, range, header, columns, get });
      break;
    }
  }
  if (!tables.length) {
    const fields = Object.values(schema.columns).map(aliases => aliases[0]).join('、');
    throw new Error(errors[0] ?? `${schema.label}缺少可识别的表头。需要 ${fields}。`);
  }
  return tables;
}

function emptyMetrics() {
  return { total: 0, max: null, positive: 0, invalid: 0 };
}

function addSales(stats, sales) {
  stats.total++;
  if (sales === null) {
    stats.invalid++;
  } else {
    stats.max = stats.max === null ? sales : Math.max(stats.max, sales);
    if (sales > 0) stats.positive++;
  }
}

function tableRows(table) {
  const rows = [];
  for (let index = table.header + 1; index <= table.range.e.r; index++) {
    const values = Object.fromEntries(
      Object.entries(table.columns).map(([key, column]) => [key, table.get(index, column)?.v]),
    );
    if (Object.values(values).every(value => !clean(value))) continue;
    rows.push({
      index,
      ...values,
      rawId: clean(values.id),
      id: productId(table.get(index, table.columns.id)),
      name: clean(values.name),
      title: ['-', '—'].includes(clean(values.title)) ? '' : clean(values.title),
      sales: netOrders(values.sales),
    });
  }
  return rows;
}

function addIssue(issues, table, row, field, reason) {
  issues.push({ source: table.source, sheet: table.name, row: row.index + 1, id: row.id ?? row.rawId, field, reason });
}

function indexReport(report, issues) {
  const byName = new Map();
  const reportIds = new Set();
  const groupsById = new Map();
  const groups = new Map();
  let reportRows = 0;
  for (const row of tableRows(report)) {
    if (/^(?:总计|合计|汇总|注\s*[:：])/.test(row.name) && !row.id) continue;
    reportRows++;
    const product = nameKey(row.name);
    if (product) {
      if (!byName.has(product)) byName.set(product, emptyMetrics());
      addSales(byName.get(product), row.sales);
    } else {
      addIssue(issues, report, row, '商品名称', '商品名称为空');
    }
    if (!row.id) addIssue(issues, report, row, '商品ID', '需要数字文本，超过 15 位的 ID 必须以文本存储');
    else reportIds.add(row.id);
    if (row.sales === null) addIssue(issues, report, row, '净成交笔数', '需要整数，空值或无法解析的值需要核对');
    if (!row.title) addIssue(issues, report, row, '推广标题', '推广标题为空');
    if (!product || !row.title) continue;

    const key = JSON.stringify([product, row.title]);
    if (!groups.has(key)) groups.set(key, { name: row.name, title: row.title, links: new Map(), invalidId: false });
    const group = groups.get(key);
    if (!row.id) {
      group.invalidId = true;
      continue;
    }
    if (!groupsById.has(row.id)) groupsById.set(row.id, new Set());
    groupsById.get(row.id).add(key);
    const { links } = group;
    if (links.has(row.id)) {
      const consistent = links.get(row.id) === row.sales;
      addIssue(issues, report, row, '商品ID', consistent
        ? '同商品同推广标题下重复商品 ID，只计一次'
        : '同商品同推广标题下同一商品 ID 出现不同净成交笔数');
      if (!consistent) links.set(row.id, null);
    } else {
      links.set(row.id, row.sales);
    }
  }
  const reportGroups = new Map();
  for (const [key, { name, title, links, invalidId }] of groups) {
    const stats = emptyMetrics();
    for (const sales of links.values()) addSales(stats, sales);
    let status = '已统计';
    if (invalidId) status = '组内的商品 ID 待核对';
    else if (stats.invalid) status = '组内的净成交笔数待核对';
    const metrics = status === '已统计' ? { ...stats, rate: stats.positive / stats.total } : undefined;
    reportGroups.set(key, { name, title, metrics, status });
  }
  return { byName, reportGroups, groupsById, reportIds, reportRows };
}

export function analyze(template, report) {
  const issues = [];
  const { byName, reportGroups, groupsById, reportIds, reportRows } = indexReport(report, issues);
  const seen = new Set();
  const usedGroups = new Set();
  let nameMatched = 0;
  let idMatched = 0;
  let titleCalculated = 0;
  const rows = tableRows(template).map(row => {
    const nameStats = byName.get(nameKey(row.name));
    if (nameStats) nameMatched++;
    const nameMetrics = {
      max: nameStats?.max ?? 0,
      positive: nameStats?.positive ?? 0,
      rate: nameStats ? Math.round(nameStats.positive / nameStats.total * 100) / 100 : 0,
    };

    if (seen.has(row.id)) addIssue(issues, template, row, '商品ID', '模板中商品 ID 重复，保留原行');
    if (row.id) seen.add(row.id);
    const groupKeys = groupsById.get(row.id);
    const idFound = reportIds.has(row.id);
    if (idFound) idMatched++;
    let title = '';
    let reportName = '';
    let titleMetrics;
    let status;
    if (!row.id) {
      status = '商品 ID 无效';
    } else if (!idFound) {
      status = '推广报表无此商品 ID';
    } else if (!groupKeys?.size) {
      status = '报表的商品名称或推广标题为空';
    } else if (groupKeys.size > 1) {
      status = '同一商品 ID 对应多个商品名称与推广标题组合';
    } else {
      const [key] = groupKeys;
      const group = reportGroups.get(key);
      title = group.title;
      reportName = group.name;
      status = group.status;
      if (group.metrics) {
        status = '已匹配';
        usedGroups.add(key);
        titleCalculated++;
        titleMetrics = group.metrics;
      }
    }
    if (status !== '已匹配') addIssue(issues, template, row, '推广标题匹配', status);
    return { ...row, nameMetrics, title, reportName, titleMetrics, status };
  });
  if (!rows.length || !reportRows) throw new Error('新链接模板和推广报表都需要至少一条数据。');
  return {
    rows,
    issues,
    reportGroups: [...reportGroups.values()],
    counts: {
      templateRows: rows.length, reportRows, nameMatched, idMatched, titleCalculated,
      titleGroups: usedGroups.size, reportGroups: reportGroups.size,
      missingIds: rows.filter(row => row.status === '推广报表无此商品 ID').length,
    },
  };
}

export function createExport(XLSX, workbook, template, result) {
  const output = XLSX.utils.book_new();
  for (const name of workbook.SheetNames) {
    const sheet = { ...workbook.Sheets[name] };
    if (name === template.name) {
      let nextColumn = template.range.e.c + 1;
      const positions = exportColumns.map(([header]) => {
        const previousHeader = header.replace(/^同商品同推广标题/, '同推广标题');
        for (let col = template.range.s.c; col <= template.range.e.c; col++) {
          const key = nameKey(template.get(template.header, col)?.v);
          if (key === nameKey(header) || key === nameKey(previousHeader)) return col;
        }
        return nextColumn++;
      });
      const set = (r, c, value, format) => {
        const address = XLSX.utils.encode_cell({ r, c });
        if (value === undefined || value === null) {
          delete sheet[address];
          return;
        }
        sheet[address] = { t: typeof value === 'number' ? 'n' : 's', v: value };
        if (format) sheet[address].z = format;
      };
      exportColumns.forEach(([header], index) => set(template.header, positions[index], header));
      for (const row of result.rows) {
        if (row.id) set(row.index, template.columns.id, row.id);
        exportColumns.forEach(([, get, format], index) => set(row.index, positions[index], get(row), format));
      }
      const range = {
        s: template.range.s,
        e: { c: Math.max(template.range.e.c, ...positions), r: template.range.e.r },
      };
      sheet['!ref'] = XLSX.utils.encode_range(range);
      sheet['!cols'] = [...(sheet['!cols'] ?? [])];
      sheet['!cols'][template.columns.id] = { wch: 22 };
      positions.forEach((col, index) => { sheet['!cols'][col] = { wch: [16, 16, 12, 48, 23, 30, 30, 25, 38, 44][index] }; });
    }
    XLSX.utils.book_append_sheet(output, sheet, name);
  }
  const groupRows = [
    ['商品名称', '推广标题', '链接总数', '最大净成交笔数', '大于0的链接数', '出单率', '统计状态'],
    ...result.reportGroups.map(({ name, title, metrics, status }) => [
      name, title, metrics?.total, metrics?.max, metrics?.positive, metrics?.rate, status,
    ]),
  ];
  const summary = XLSX.utils.aoa_to_sheet(groupRows);
  summary['!cols'] = [44, 54, 14, 20, 20, 12, 28].map(wch => ({ wch }));
  if (groupRows.length > 1) summary['!autofilter'] = { ref: `A1:G${groupRows.length}` };
  for (let row = 2; row <= groupRows.length; row++) {
    if (summary[`F${row}`]) summary[`F${row}`].z = '0.00%';
  }
  XLSX.utils.book_append_sheet(output, summary, '商品与推广标题汇总', true);
  if (result.issues.length) {
    const details = XLSX.utils.aoa_to_sheet([
      ['来源', '工作表', 'Excel行号', '商品ID', '字段', '核对说明'],
      ...result.issues.map(issue => [issue.source, issue.sheet, issue.row, issue.id, issue.field, issue.reason]),
    ]);
    details['!cols'] = [{ wch: 16 }, { wch: 16 }, { wch: 12 }, { wch: 22 }, { wch: 17 }, { wch: 64 }];
    XLSX.utils.book_append_sheet(output, details, '匹配核对', true);
  }
  return output;
}

export function createSample(XLSX, kind) {
  const isTemplate = kind === 'template';
  const rows = isTemplate ? [
    ['商品ID（必填）', '商品名称', '改后商品名称'],
    ['000001', '示例商品', ''],
    ['000002', '示例商品', ''],
  ] : [
    ['商品名称', '商品ID', '推广名称', '净成交笔数'],
    ['示例商品', '000001', '示例推广标题', 4],
    ['示例商品', '000002', '示例推广标题', 0],
    ['示例商品', '000003', '示例推广标题', 7],
    ['另一示例商品', '000004', '示例推广标题', 12],
  ];
  const fields = [
    ['字段', '必填', '格式及允许值', '示例'],
    ['商品ID', '是', '仅数字，单元格使用文本格式，保留前导零', '000001'],
    ['商品名称', '是', '原商品名称文本', '示例商品'],
    ...(isTemplate
      ? [['改后商品名称', '否', '文本，原样带入结果', '示例修改后名称']]
      : [['推广名称（推广标题）', '是', '推广标题文本', '示例推广标题'], ['净成交笔数', '是', '整数', 4]]),
  ];
  const out = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  sheet['!cols'] = [{ wch: 24 }, { wch: 24 }, { wch: 26 }, { wch: 14 }];
  const guide = XLSX.utils.aoa_to_sheet(fields);
  guide['!cols'] = [{ wch: 28 }, { wch: 12 }, { wch: 46 }, { wch: 28 }];
  XLSX.utils.book_append_sheet(out, sheet, schemas[kind].label);
  XLSX.utils.book_append_sheet(out, guide, '字段说明');
  return out;
}
