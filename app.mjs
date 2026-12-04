import { analyze, createExport, createSample, findTables, groupModes, readWorkbook } from './core.mjs';

const XLSX = window.XLSX;
const element = id => document.getElementById(id);
const sources = {};
const pageSize = 25;
const number = new Intl.NumberFormat('zh-CN');
const percent = (value, digits) => value == null ? '—' : `${(value * 100).toFixed(digits)}%`;
let result;
let page = 1;

function refreshReady() {
  element('calculate').disabled = !sources.template?.table || !sources.report?.table;
}

function setMessage(message, error = false) {
  element('message').textContent = message;
  element('message').classList.toggle('error', error);
}

function clearResult() {
  result = undefined;
  element('results').hidden = true;
  setMessage('');
}

for (const kind of ['template', 'report']) {
  const input = element(`${kind}-file`);
  const select = element(`${kind}-sheet`);
  const selectLabel = element(`${kind}-select-label`);
  const status = element(`${kind}-status`);
  let generation = 0;

  input.addEventListener('change', async () => {
    const current = ++generation;
    sources[kind] = undefined;
    selectLabel.hidden = true;
    status.classList.remove('error');
    clearResult();
    refreshReady();
    const file = input.files[0];
    status.textContent = file ? '读取中…' : '';
    if (!file) return;
    try {
      const bytes = await file.arrayBuffer();
      if (current !== generation) return;
      const workbook = readWorkbook(XLSX, bytes);
      const tables = findTables(XLSX, workbook, kind);
      const preferred = kind === 'template' ? /原链接/ : /推广报表/;
      const table = tables.find(candidate => preferred.test(candidate.name)) ?? tables[0];
      sources[kind] = { workbook, tables, table };
      select.replaceChildren(...tables.map(candidate => new Option(candidate.name, candidate.name)));
      select.value = table.name;
      selectLabel.hidden = tables.length === 1;
      status.textContent = `已读取工作表 ${table.name}`;
    } catch (error) {
      if (current !== generation) return;
      status.textContent = error.message;
      status.classList.add('error');
    }
    refreshReady();
  });

  select.addEventListener('change', () => {
    const source = sources[kind];
    source.table = source.tables.find(table => table.name === select.value);
    status.textContent = `已选工作表 ${source.table.name}`;
    clearResult();
    refreshReady();
  });
}

function renderCounts(counts) {
  const entries = [
    ['模板链接', counts.templateRows],
    ['推广报表明细', counts.reportRows],
    ['按商品名称匹配', counts.nameMatched],
    ['模板推广指标已回填', counts.titleCalculated],
  ];
  element('counts').replaceChildren(...entries.map(([label, value]) => {
    const item = document.createElement('div');
    const term = document.createElement('dt');
    const data = document.createElement('dd');
    term.textContent = label;
    data.textContent = number.format(value);
    item.append(term, data);
    return item;
  }));
  const note = element('match-note');
  note.classList.toggle('warning', counts.titleCalculated < counts.templateRows);
  const mode = groupModes[result.mode];
  const reportSummary = `Excel 的「${mode.sheet}」包含 ${number.format(counts.reportGroups)} 个分组。`;
  element('title-group-heading').textContent = mode.label;
  const matchSummary = `商品 ID 命中 ${number.format(counts.idMatched)} 条。同商品标题回填 ${number.format(counts.nameFallbackMatched)} 条。`;
  const candidateSummary = counts.nameFallbackMultiple
    ? `${number.format(counts.nameFallbackMultiple)} 条有多个推广标题，详见 Excel 的「同标题推广候选」。`
    : '';
  note.textContent = matchSummary + candidateSummary + reportSummary;
}

function renderRows() {
  if (!result) return;
  const query = element('query').value.trim().toLowerCase();
  const filter = element('filter').value;
  const rows = result.rows.filter(row => {
    const statusMatch = filter === 'all' || (filter === 'matched') === (row.status === '已匹配');
    const queryMatch = !query || [row.id, row.rawId, row.name, row.title, row.originalTitle, row.reportName, row.reportId,
      ...row.candidates.map(candidate => candidate.title)]
      .some(value => value?.toLowerCase().includes(query));
    return statusMatch && queryMatch;
  });
  const pages = Math.max(1, Math.ceil(rows.length / pageSize));
  page = Math.min(page, pages);
  const start = (page - 1) * pageSize;
  const fragment = document.createDocumentFragment();
  for (const row of rows.slice(start, start + pageSize)) {
    const { nameMetrics: name, titleMetrics: title } = row;
    const status = row.status === '已匹配' ? `已匹配（${row.matchMethod}）` : row.status;
    const values = [
      row.id ?? row.rawId, row.name, name.max, name.positive, percent(name.rate, 0),
      row.title, title?.total, title?.max, title?.positive, percent(title?.rate, 2), status,
    ];
    const tr = document.createElement('tr');
    values.forEach((value, index) => {
      const cell = tr.insertCell();
      cell.textContent = value === '' || value == null ? '—' : String(value);
      if ([2, 3, 4, 6, 7, 8, 9].includes(index)) cell.className = 'metric';
      if (index === 0) cell.className = 'id';
      if (index === 10 && row.status !== '已匹配') cell.className = 'pending';
    });
    fragment.append(tr);
  }
  if (!rows.length) {
    const tr = document.createElement('tr');
    const cell = tr.insertCell();
    cell.colSpan = 11;
    cell.textContent = '没有符合筛选条件的记录。';
    fragment.append(tr);
  }
  element('result-rows').replaceChildren(fragment);
  element('page-label').textContent = `共 ${number.format(rows.length)} 条 · 第 ${page} / ${pages} 页`;
  element('previous').disabled = page <= 1;
  element('next').disabled = page >= pages;
}

element('group-mode').addEventListener('change', clearResult);
element('calculate').addEventListener('click', () => {
  clearResult();
  try {
    result = analyze(sources.template.table, sources.report.table, element('group-mode').value);
    page = 1;
    element('query').value = '';
    element('filter').value = 'all';
    renderCounts(result.counts);
    renderRows();
    element('results').hidden = false;
    setMessage('计算完成');
  } catch (error) {
    setMessage(error.message, true);
  }
});

for (const id of ['query', 'filter']) {
  element(id).addEventListener('input', () => {
    page = 1;
    renderRows();
  });
}
element('previous').addEventListener('click', () => { page--; renderRows(); });
element('next').addEventListener('click', () => { page++; renderRows(); });

element('download').addEventListener('click', () => {
  try {
    const { workbook, table } = sources.template;
    const { version } = groupModes[result.mode];
    XLSX.writeFile(createExport(XLSX, workbook, table, result), `推广出单率_${version}_同商品标题补匹配_可排序.xlsx`, {
      compression: true, cellStyles: true,
    });
  } catch (error) {
    setMessage(`下载失败 ${error.message}`, true);
  }
});

for (const button of document.querySelectorAll('[data-sample]')) {
  button.addEventListener('click', () => {
    const kind = button.dataset.sample;
    XLSX.writeFile(createSample(XLSX, kind), kind === 'template' ? '新链接字段模板.xlsx' : '推广报表字段模板.xlsx', {
      compression: true, cellStyles: true,
    });
  });
}
