'use strict';

const report = globalThis.ProductReport;
const byId = (id) => document.getElementById(id);
const fileInput = byId('file');
const pasteInput = byId('paste');
const dateList = byId('dates');
const dateCount = byId('date-count');
const groupFilter = byId('group-filter');
const reportContent = byId('report-content');
const description = byId('results-description');
const generateButton = byId('generate');
const exportButton = byId('export');
const importStatus = byId('import-status');
const reportStatus = byId('report-status');
const maxFileBytes = 5 * 1024 * 1024;
const dateInputs = new Map();
const numberFormat = new Intl.NumberFormat('zh-CN');
let groups = new Map();
let results = [];
let importRevision = 0;

function setStatus(element, message, isError = false) {
  element.textContent = message;
  element.hidden = !message;
  element.dataset.error = String(isError);
}

function clearResults() {
  results = [];
  byId('result-rows').replaceChildren();
  byId('table-wrap').hidden = true;
  byId('results-empty').hidden = false;
  reportContent.hidden = true;
  description.textContent = '预览各分组的阶段统计。';
  exportButton.disabled = true;
  setStatus(reportStatus, '');
}

function setDataset(parsed) {
  groups = parsed?.groups || new Map();
  dateInputs.clear();
  dateList.replaceChildren();
  byId('dates-empty').hidden = groups.size > 0;
  dateCount.hidden = !groups.size;
  dateCount.textContent = numberFormat.format(groups.size) + ' 个分组';
  generateButton.disabled = !groups.size;
  const today = new Date();
  const format = new Intl.DateTimeFormat('sv-SE', { year: 'numeric', month: '2-digit', day: '2-digit' });
  for (const group of groups.keys()) {
    const label = document.createElement('label');
    const name = document.createElement('span');
    const input = document.createElement('input');
    label.className = 'date-row';
    name.textContent = group;
    input.type = 'date';
    input.required = true;
    input.value = format.format(today);
    input.addEventListener('input', clearResults);
    label.append(name, input);
    dateList.append(label);
    dateInputs.set(group, input);
  }
  clearResults();
}

async function importData(source, read) {
  const revision = ++importRevision;
  setDataset(null);
  importStatus.dataset.pending = 'true';
  setStatus(importStatus, '正在读取 ' + source + '…');
  try {
    const parsed = await read();
    if (revision !== importRevision) return;
    if (!parsed.count) throw new Error('没有可用的商品编号。请检查列名和编号格式。');
    setDataset(parsed);
    const summary = [source, parsed.groups.size + ' 个分组', parsed.count + ' 条有效记录'];
    if (parsed.duplicates) summary.push(parsed.duplicates + ' 条重复');
    if (parsed.rejected) summary.push(parsed.rejected + ' 条无效');
    setStatus(importStatus, summary.join(' · '));
  } catch (error) {
    if (revision === importRevision) setStatus(importStatus, error.message || '读取失败。', true);
  } finally {
    if (revision === importRevision) importStatus.dataset.pending = 'false';
  }
}

function importFile(file) {
  void importData(file.name, async () => {
    if (file.size > maxFileBytes) throw new Error('文件超过 5 MB。请缩小清单后重新导入。');
    if (/\.(xlsx|xls)$/i.test(file.name)) {
      if (!globalThis.XLSX) throw new Error('无法加载 Excel 组件。可将表格另存为 CSV 再导入。');
      return report.parseWorkbook(await file.arrayBuffer(), globalThis.XLSX);
    }
    if (!/\.(csv|txt)$/i.test(file.name)) throw new Error('请选择 XLSX、XLS、CSV 或 TXT 文件。');
    const decoder = new TextDecoder('utf-8', { fatal: true });
    let decoded;
    try {
      decoded = decoder.decode(await file.arrayBuffer());
    } catch {
      throw new Error('请使用 UTF-8 编码保存 CSV 或 TXT 后再导入。');
    }
    return report.parseRows(report.readText(decoded));
  });
}

fileInput.addEventListener('change', () => {
  const [file] = fileInput.files;
  if (!file) return;
  fileInput.value = '';
  importFile(file);
});

const dropZone = byId('drop-zone');
dropZone.addEventListener('dragover', (event) => {
  if (!event.dataTransfer.types.includes('Files')) return;
  event.preventDefault();
  event.dataTransfer.dropEffect = 'copy';
  dropZone.dataset.dragging = 'true';
});
dropZone.addEventListener('dragleave', (event) => {
  if (!dropZone.contains(event.relatedTarget)) dropZone.dataset.dragging = 'false';
});
dropZone.addEventListener('drop', (event) => {
  event.preventDefault();
  dropZone.dataset.dragging = 'false';
  const files = event.dataTransfer.files;
  if (files.length === 1) importFile(files[0]);
  if (files.length > 1) {
    importRevision += 1;
    setDataset(null);
    importStatus.dataset.pending = 'false';
    setStatus(importStatus, '请一次拖入一个文件。', true);
  }
});

byId('parse').addEventListener('click', () => {
  void importData('粘贴内容', () => {
    const text = pasteInput.value;
    if (new TextEncoder().encode(text).length > maxFileBytes) throw new Error('粘贴内容超过 5 MB。');
    return report.parseRows(report.readText(text));
  });
});

byId('sample').addEventListener('click', () => {
  pasteInput.value = report.sample;
  void importData('模拟样例', () => report.parseRows(report.readText(report.sample)));
});

function renderReport() {
  const visibleRows = groupFilter.value ? results.filter((row) => row[0] === groupFilter.value) : results;
  const lastByGroup = new Map();
  const body = document.createDocumentFragment();
  for (const row of visibleRows) {
    lastByGroup.set(row[0], row);
    const tr = document.createElement('tr');
    row.forEach((value, index) => {
      const cell = document.createElement('td');
      if (index === 2) {
        const badge = document.createElement('span');
        badge.className = 'stage';
        badge.textContent = value;
        cell.append(badge);
      } else if (index === 7) {
        const meter = document.createElement('div');
        meter.className = 'coverage';
        const bar = document.createElement('progress');
        bar.max = 100;
        bar.value = Number.parseFloat(value);
        bar.setAttribute('aria-hidden', 'true');
        const percent = document.createElement('span');
        percent.textContent = value;
        meter.append(bar, percent);
        cell.append(meter);
      } else {
        cell.textContent = typeof value === 'number' ? numberFormat.format(value) : value;
      }
      tr.append(cell);
    });
    body.append(tr);
  }
  byId('result-rows').replaceChildren(body);
  const finalRows = [...lastByGroup.values()];
  ['input', 'collected', 'compared', 'flagged'].forEach((metric, index) => {
    const sum = finalRows.reduce((total, row) => total + row[index + 3], 0);
    byId('metric-' + metric).textContent = numberFormat.format(sum);
  });
  description.textContent = lastByGroup.size + ' 个分组 · ' + visibleRows.length + ' 行 · 指标取各分组最后阶段';
}

groupFilter.addEventListener('change', renderReport);

generateButton.addEventListener('click', () => {
  for (const input of dateInputs.values()) {
    if (!input.reportValidity()) return;
  }
  const dates = new Map([...dateInputs].map(([group, input]) => [group, input.value]));
  results = report.generate(groups, dates);
  groupFilter.replaceChildren();
  const all = document.createElement('option');
  all.value = '';
  all.textContent = '全部分组';
  groupFilter.append(all);
  for (const group of groups.keys()) {
    const option = document.createElement('option');
    option.value = group;
    option.textContent = group;
    groupFilter.append(option);
  }
  groupFilter.value = '';
  renderReport();
  byId('results-empty').hidden = true;
  reportContent.hidden = false;
  byId('table-wrap').hidden = false;
  exportButton.disabled = false;
  setStatus(reportStatus, '已生成 ' + results.length + ' 行模拟报表。');
});

exportButton.addEventListener('click', () => {
  if (!results.length) return;
  const url = URL.createObjectURL(new Blob([report.toCsv(results)], { type: 'text/csv;charset=utf-8' }));
  const link = document.createElement('a');
  link.href = url;
  link.download = 'product-report-demo.csv';
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});
