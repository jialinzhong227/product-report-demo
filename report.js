'use strict';

globalThis.ProductReport = (() => {
  const maxRows = 25000;
  const maxColumns = 64;
  const maxGroups = 500;
  const skuPattern = /^\d{6,20}$/;
  const cellText = (value) => String(value ?? '').trim();
  const headerKey = (value) => cellText(value).toLowerCase().replace(/[\s_-]+/g, '');
  const skuHeaders = new Set(['sku', 'skuid', '商品编号', '商品编码', '商品id']);
  const groupHeaders = new Set(['group', 'groupname', 'category', '分组', '分组名称', '货盘', '货盘名称']);
  const sample = [
    '分组,商品编号',
    '文具,91000001',
    '文具,91000002',
    '文具,91000003',
    '文具,91000004',
    '文具,91000005',
    '家居,92000001',
    '家居,92000002',
    '家居,92000003',
    '家居,91000003',
    '家居,92000003',
  ].join('\n');

  function detectSeparator(text) {
    const counts = new Map([['\t', 0], [',', 0], ['，', 0], [';', 0]]);
    let quoted = false;
    for (const character of text) {
      if (character === '"') quoted = !quoted;
      if (quoted) continue;
      if (counts.has(character)) counts.set(character, counts.get(character) + 1);
      if (character === '\r' || character === '\n') break;
    }
    return [...counts].sort((a, b) => b[1] - a[1])[0][0];
  }

  function readText(input) {
    const text = input.replace(/^\uFEFF/, '').replace(/^(?: *\r?\n)+/, '');
    const separator = detectSeparator(text);
    const rows = [];
    let row = [];
    let field = '';
    let quoted = false;

    function finishField() {
      row.push(field);
      field = '';
      if (row.length > maxColumns) throw new Error('清单最多支持 ' + maxColumns + ' 列。');
    }

    function finishRow() {
      finishField();
      if (row.some(cellText)) rows.push(row);
      row = [];
      if (rows.length > maxRows + 1) throw new Error('清单最多支持 ' + maxRows + ' 条数据。');
    }

    for (let index = 0; index < text.length; index += 1) {
      const character = text[index];
      if (quoted) {
        if (character !== '"') field += character;
        else if (text[index + 1] === '"') {
          field += '"';
          index += 1;
        } else quoted = false;
      } else if (character === '"' && !field) {
        quoted = true;
      } else if (character === separator) {
        finishField();
      } else if (character === '\r' || character === '\n') {
        if (character === '\r' && text[index + 1] === '\n') index += 1;
        finishRow();
      } else {
        field += character;
      }
    }
    if (quoted) throw new Error('文本中有未闭合的双引号。');
    finishRow();
    return rows;
  }

  function normalizeSku(value) {
    if (typeof value === 'number' && (!Number.isSafeInteger(value) || value >= 1e15)) return '';
    const text = cellText(value).replace(/\.0+$/, '');
    if (skuPattern.test(text)) return text;
    const scientific = /^(\d+)(?:\.(\d+))?e\+?(\d+)$/i.exec(text);
    if (!scientific) return '';
    const [, whole, fraction = '', exponent] = scientific;
    const digits = whole + fraction;
    const length = whole.length + Number(exponent);
    if (length > 20 || /[1-9]/.test(digits.slice(length))) return '';
    const expanded = digits.slice(0, length).padEnd(length, '0');
    return skuPattern.test(expanded) ? expanded : '';
  }

  function detectColumns(rows) {
    const firstRow = rows[0] || [];
    const skuHeader = firstRow.findIndex((value) => skuHeaders.has(headerKey(value)));
    const groupHeader = firstRow.findIndex((value) => groupHeaders.has(headerKey(value)));
    const hasHeader = skuHeader >= 0 || groupHeader >= 0;
    const probe = rows.slice(Number(hasHeader), 500);
    const width = rows.reduce((max, row) => Math.max(max, row.length), 0);
    const columns = Array.from({ length: width }, (_, index) => {
      let numeric = 0;
      let labels = 0;
      for (const row of probe) {
        if (normalizeSku(row[index])) numeric += 1;
        else if (cellText(row[index]) && !/^\d+$/.test(cellText(row[index]))) labels += 1;
      }
      return { index, numeric, labels };
    });
    const sku = skuHeader >= 0
      ? skuHeader
      : columns.filter(({ index }) => index !== groupHeader).sort((a, b) => b.numeric - a.numeric)[0]?.index ?? 0;
    const group = groupHeader >= 0
      ? groupHeader
      : hasHeader ? -1 : columns.filter(({ index }) => index !== sku).sort((a, b) => b.labels - a.labels)[0]?.index ?? -1;
    return { sku, group, hasHeader };
  }

  function parseRows(matrix) {
    const rows = matrix.filter((row) => row.some(cellText));
    if (rows.some((row) => row.length > maxColumns)) throw new Error('清单最多支持 ' + maxColumns + ' 列。');
    const { sku, group, hasHeader } = detectColumns(rows);
    const data = rows.slice(Number(hasHeader));
    if (data.length > maxRows) throw new Error('清单最多支持 ' + maxRows + ' 条数据。');
    const groups = new Map();
    let rejected = 0;
    let duplicates = 0;
    let count = 0;
    for (const row of data) {
      const id = normalizeSku(row[sku]);
      const label = cellText(row[group]) || '默认分组';
      if (!id || label.length > 80) {
        rejected += 1;
        continue;
      }
      if (!groups.has(label)) groups.set(label, new Set());
      if (groups.size > maxGroups) throw new Error('单次导入最多支持 ' + maxGroups + ' 个分组。');
      const ids = groups.get(label);
      if (ids.has(id)) duplicates += 1;
      else {
        ids.add(id);
        count += 1;
      }
    }
    return { groups, count, duplicates, rejected };
  }

  function parseWorkbook(buffer, spreadsheet) {
    const workbook = spreadsheet.read(buffer, { raw: true, sheetRows: maxRows + 2, sheets: 0 });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    if (!sheet?.['!ref']) return parseRows([]);
    const range = spreadsheet.utils.decode_range(sheet['!fullref'] || sheet['!ref']);
    if (range.e.r - range.s.r > maxRows) throw new Error('清单最多支持 ' + maxRows + ' 条数据。');
    if (range.e.c - range.s.c >= maxColumns) throw new Error('清单最多支持 ' + maxColumns + ' 列。');
    return parseRows(spreadsheet.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '', blankrows: false }));
  }

  function bucket(key) {
    let hash = 2166136261;
    for (const char of key) hash = Math.imul(hash ^ char.codePointAt(0), 16777619);
    return (hash >>> 0) % 100;
  }

  function generate(groups, dates) {
    const results = [];
    for (const [group, ids] of groups) {
      const date = dates.get(group);
      const counts = Array.from({ length: 3 }, () => ({ collected: 0, compared: 0, flagged: 0 }));
      for (const id of ids) {
        const key = JSON.stringify([group, date, id]);
        const collection = bucket('a/' + key);
        const comparison = bucket('b/' + key);
        const flag = bucket('c/' + key);
        counts.forEach((stage, index) => {
          if (collection >= 56 + index * 18) return;
          stage.collected += 1;
          if (comparison >= 60 + index * 15) return;
          stage.compared += 1;
          if (flag < 23) stage.flagged += 1;
        });
      }
      counts.forEach(({ collected, compared, flagged }, index) => {
        results.push([group, date, '阶段 ' + (index + 1), ids.size, collected, compared, flagged,
          (collected / ids.size * 100).toFixed(1) + '%']);
      });
    }
    return results;
  }

  function csvCell(value) {
    let text = String(value);
    if (/^\s*[=+\-@\uFF1D\uFF0B\uFF0D\uFF20]|^[\t\r\n]/u.test(text)) text = "'" + text;
    return '"' + text.replace(/"/g, '""') + '"';
  }

  function toCsv(rows) {
    const header = ['分组', '日期', '阶段', '导入数', '已采集', '已比对', '已标记', '采集率'];
    return '\uFEFF' + [header, ...rows].map((row) => row.map(csvCell).join(',')).join('\r\n') + '\r\n';
  }

  return { sample, readText, parseRows, parseWorkbook, generate, toCsv };
})();
