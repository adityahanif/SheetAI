const MAX_CELLS = 2000;
const MAX_STEPS = 50; // tool rounds per turn before pausing for the user
const $ = (id) => document.getElementById(id);

// Every provider here speaks the OpenAI Chat Completions format and allows browser (CORS) calls.
const PROVIDERS = {
  openrouter: { name: 'OpenRouter (all models, one key)', url: 'https://openrouter.ai/api/v1', keyUrl: 'https://openrouter.ai/keys' },
  openai: { name: 'OpenAI', url: 'https://api.openai.com/v1', keyUrl: 'https://platform.openai.com/api-keys' },
  anthropic: { name: 'Anthropic (Claude)', url: 'https://api.anthropic.com/v1', keyUrl: 'https://console.anthropic.com/settings/keys',
    headers: (key) => ({ 'x-api-key': key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' }) },
  gemini: { name: 'Google Gemini', url: 'https://generativelanguage.googleapis.com/v1beta/openai', keyUrl: 'https://aistudio.google.com/apikey' },
  deepseek: { name: 'DeepSeek', url: 'https://api.deepseek.com/v1', keyUrl: 'https://platform.deepseek.com/api_keys' },
  xai: { name: 'xAI (Grok)', url: 'https://api.x.ai/v1', keyUrl: 'https://console.x.ai' },
  mistral: { name: 'Mistral', url: 'https://api.mistral.ai/v1', keyUrl: 'https://console.mistral.ai/api-keys' },
  groq: { name: 'Groq', url: 'https://api.groq.com/openai/v1', keyUrl: 'https://console.groq.com/keys' },
  qwen: { name: 'Qwen (Alibaba Cloud)', url: 'https://dashscope-intl.aliyuncs.com/compatible-mode/v1', keyUrl: 'https://modelstudio.console.alibabacloud.com/' },
  moonshot: { name: 'Kimi (Moonshot)', url: 'https://api.moonshot.ai/v1', keyUrl: 'https://platform.moonshot.ai/console/api-keys' },
  custom: { name: 'Custom (OpenAI-compatible)', url: '' },
};

// Sent on every step, so keep it terse: the address format is explained here once, not per tool.
const SYSTEM = `You are SheetAI, an assistant inside Microsoft Excel. Use the tools to inspect and edit the workbook.
Addresses: "Sheet1!A1:D20", "'My Sheet'!B2", rows "Sheet1!5:7", columns "Sheet1!C:D"; no sheet name = active sheet.
Colors are hex like "#FFC000". Write formulas as strings starting with "=". Prefer live formulas over typed results.
Don't overwrite data the user didn't ask to change. Make results easy to read.
Save tokens (every tool result is re-sent each step):
- Never read all rows of large data. Read the header row (and a few rows if needed), then let Excel compute:
  create_pivot_table for grouping/totals per category, or formulas (SUMIFS, COUNTIFS, UNIQUE, FILTER, XLOOKUP).
- Batch independent tool calls in one step. Old large results may be "omitted"; re-read only if needed.
Keep answers short; reply in the user's language.`;

const UNDO_LIMIT = 50000;

// No-arg tools omit `parameters`: Gemini rejects an object schema with empty properties.
const fn = (name, description, properties, optional = []) => ({ type: 'function', function: { name, description,
  ...(properties && { parameters: { type: 'object', properties,
    required: Object.keys(properties).filter((k) => !optional.includes(k)) } }) } });

const str = (description, values) => ({ type: 'string', ...(description && { description }), ...(values && { enum: values }) });
const bool = (description) => ({ type: 'boolean', ...(description && { description }) });
const num = (description) => ({ type: 'number', ...(description && { description }) });
const list = (description) => ({ type: 'array', items: { type: 'string' }, ...(description && { description }) });
const S = str();
const B = bool();
const N = num();

const TOOLS = [
  // Workbook & sheets
  fn('create_workbook', 'Open an empty workbook in a new window (other tools still act on this one).'),
  fn('get_workbook_info', 'Workbook name, sheets with used ranges, active sheet, selection.'),
  fn('list_sheets', 'Sheets with position, visibility, tab color, used range.'),
  fn('create_sheet', 'Add a worksheet.', { name: S, activate: B }, ['activate']),
  fn('delete_sheet', 'Delete a worksheet (user approves).', { name: S }),
  fn('rename_sheet', 'Rename a worksheet.', { name: S, new_name: S }),
  fn('copy_sheet', 'Duplicate a worksheet to the end.', { name: S, new_name: S }, ['new_name']),
  // Read & write
  fn('read_cell', 'One cell: value, formula, text, number format.', { cell: S }),
  fn('read_range', `Read up to ${MAX_CELLS} cells. "table" = tab-separated lines with a column-letter header, each line starting with its row number; "formulas" lists formula cells.`, { address: S }),
  fn('write_cell', 'Write a value or formula to one cell.', { cell: S, value: S }),
  fn('write_range', 'Write rows of values/formulas from a top-left cell (overwrites).', {
    start_cell: S, values: { type: 'array', items: { type: 'array', items: { type: 'string' } } },
  }),
  fn('write_formula', 'Fill one formula (written for the top-left cell) over a range; relative refs adjust.', { address: S, formula: S }),
  fn('clear_range', 'Clear a range.', { address: S, what: str('default contents', ['contents', 'formats', 'all']) }, ['what']),
  fn('insert_rows_columns', 'Insert whole rows or columns; cells shift down/right.', { address: S }),
  fn('delete_rows_columns', 'Delete whole rows or columns (user approves).', { address: S }),
  fn('sort_range', 'Sort rows of a range by one column.', {
    address: S, by_column: str('letter, e.g. "C"'), ascending: bool('default true'), has_headers: bool('default true'),
  }, ['ascending', 'has_headers']),
  fn('find_text', 'Find cells containing text in all sheets.', { text: S, match_case: B, whole_cell: B }, ['match_case', 'whole_cell']),
  // Formatting (omit what should not change)
  fn('format_font', 'Font.', { address: S, bold: B, italic: B, underline: B, color: S, size: N, name: S },
    ['bold', 'italic', 'underline', 'color', 'size', 'name']),
  fn('format_fill', 'Background color, or "none".', { address: S, color: S }),
  fn('format_border', 'Borders.', {
    address: S,
    edges: str('default all', ['all', 'outside', 'inside', 'top', 'bottom', 'left', 'right']),
    style: str('default Continuous', ['Continuous', 'Dash', 'Dot', 'Double', 'None']),
    weight: str('default Thin', ['Hairline', 'Thin', 'Medium', 'Thick']),
    color: S,
  }, ['edges', 'style', 'weight', 'color']),
  fn('format_alignment', 'Alignment, wrap, merge (false = unmerge).', {
    address: S,
    horizontal: str('', ['General', 'Left', 'Center', 'Right', 'Justify', 'CenterAcrossSelection']),
    vertical: str('', ['Top', 'Center', 'Bottom']),
    wrap_text: B, merge: B,
  }, ['horizontal', 'vertical', 'wrap_text', 'merge']),
  fn('format_number', 'Number format code, e.g. "#,##0", "0.0%", "\\"Rp\\" #,##0", "dd/mm/yyyy".', { address: S, format: S }),
  fn('format_size', 'Column width / row height in points, or autofit.', { address: S, autofit: B, column_width: N, row_height: N },
    ['autofit', 'column_width', 'row_height']),
  fn('freeze_panes', 'Freeze top rows / left columns; 0,0 unfreezes.', { sheet: S, rows: N, columns: N }),
  // Objects
  fn('create_table', 'Format a range as an Excel table.', { address: S, has_headers: B, name: S, style: str('e.g. TableStyleMedium2') },
    ['has_headers', 'name', 'style']),
  fn('create_chart', 'Chart from a data range.', {
    address: S, type: str('', ['ColumnClustered', 'BarClustered', 'Line', 'Pie', 'Doughnut', 'Area', 'XYScatter']),
    title: S, position: str('top-left cell'),
  }, ['title', 'position']),
  fn('create_pivot_table', 'Group and total data with a PivotTable in one step. Use header names from the source\'s first row; data is not sent to you.', {
    source: str('data range including the header row'),
    rows: list('header names to group by, outermost first'),
    values: list('header names to aggregate'),
    columns: list('header names across the top'),
    summarize: str('default Sum', ['Sum', 'Count', 'Average', 'Max', 'Min']),
    destination: str('top-left cell; default a new sheet'),
    name: S,
  }, ['columns', 'summarize', 'destination', 'name']),
];

let settings = { provider: 'openrouter', url: '', keys: {}, models: {}, effort: '', allowCode: false };
let messages = [];
let autoRunThisChat = false; // "Always allow" for scripts; never saved, reset by New chat or reopening the panel
const undoStack = [];

// "Sheet1!A1:B2", "'My Sheet'!A1" or "A1" (active sheet)
function rangeOf(ctx, address) {
  const i = address.lastIndexOf('!');
  if (i < 0) return ctx.workbook.worksheets.getActiveWorksheet().getRange(address);
  const sheet = address.slice(0, i).replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
  return ctx.workbook.worksheets.getItem(sheet).getRange(address.slice(i + 1));
}

const sheetOf = (ctx, name) => (name ? ctx.workbook.worksheets.getItem(name) : ctx.workbook.worksheets.getActiveWorksheet());
const colIndex = (letters) => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
const colLetter = (index) => {
  let s = '';
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const isRows = (address) => /^\$?\d+:\$?\d+$/.test(address.split('!').pop());

// Saves the current formulas of `range` so the Undo button can put them back.
async function snapshot(ctx, range) {
  range.load('address,cellCount');
  await ctx.sync();
  if (range.cellCount > UNDO_LIMIT) return { undo: 'not available (range too large)' };
  range.load('formulas');
  await ctx.sync();
  undoStack.push({ address: range.address, formulas: range.formulas });
  $('undo').disabled = false;
  return {};
}

// Structural changes shift cells, so older undo entries would restore into the wrong place.
function resetUndo() {
  undoStack.length = 0;
  $('undo').disabled = true;
}

// Excel.run wrapper: callback gets (ctx, args) and its return value is the tool result.
const tool = (body) => (args) => Excel.run((ctx) => body(ctx, args));

const run = {
  create_workbook: async () => { await Excel.createWorkbook(); return { created: 'new workbook window' }; },

  get_workbook_info: tool(async (ctx) => {
    const wb = ctx.workbook.load('name');
    const sheets = wb.worksheets.load('items/name');
    const active = wb.worksheets.getActiveWorksheet().load('name');
    const selection = wb.getSelectedRange().load('address');
    await ctx.sync();
    const used = sheets.items.map((s) => s.getUsedRangeOrNullObject().load('address'));
    await ctx.sync();
    return {
      workbook: wb.name,
      activeSheet: active.name,
      selection: selection.address,
      sheets: sheets.items.map((s, i) => ({ name: s.name, usedRange: used[i].isNullObject ? null : used[i].address })),
    };
  }),

  list_sheets: tool(async (ctx) => {
    const sheets = ctx.workbook.worksheets.load('items/name,items/position,items/visibility,items/tabColor');
    await ctx.sync();
    const used = sheets.items.map((s) => s.getUsedRangeOrNullObject().load('address'));
    await ctx.sync();
    return sheets.items.map((s, i) => ({
      name: s.name, position: s.position, visibility: s.visibility, tabColor: s.tabColor || null,
      usedRange: used[i].isNullObject ? null : used[i].address,
    }));
  }),

  create_sheet: tool(async (ctx, { name, activate }) => {
    const sheet = ctx.workbook.worksheets.add(name);
    if (activate) sheet.activate();
    await ctx.sync();
    return { created: name };
  }),

  // Destructive tools ask first, outside Excel.run, so no batch stays open while the user decides.
  delete_sheet: async ({ name }) => {
    if (!(await confirmAction(`Delete sheet "${name}"? This cannot be undone.`))) return { error: 'User declined.' };
    return Excel.run(async (ctx) => {
      sheetOf(ctx, name).delete();
      await ctx.sync();
      resetUndo();
      return { deleted: name };
    });
  },

  rename_sheet: tool(async (ctx, { name, new_name }) => {
    sheetOf(ctx, name).name = new_name;
    await ctx.sync();
    resetUndo();
    return { renamed: name, to: new_name };
  }),

  copy_sheet: tool(async (ctx, { name, new_name }) => {
    const copy = sheetOf(ctx, name).copy('End');
    if (new_name) copy.name = new_name;
    copy.load('name');
    await ctx.sync();
    return { copied: name, to: copy.name };
  }),

  read_cell: tool(async (ctx, { cell }) => {
    const c = rangeOf(ctx, cell).getCell(0, 0).load('address,values,formulas,text,numberFormat');
    await ctx.sync();
    return { address: c.address, value: c.values[0][0], formula: c.formulas[0][0], text: c.text[0][0], numberFormat: c.numberFormat[0][0] };
  }),

  // Compact on purpose: every tool result is re-sent to the model on each later step.
  // Tab-separated rows (first column = Excel row number), plus formulas only for cells that have one.
  read_range: tool(async (ctx, { address }) => {
    const range = rangeOf(ctx, address).load('address,cellCount,rowIndex,columnIndex,columnCount');
    await ctx.sync();
    if (range.cellCount > MAX_CELLS) return { error: `${range.address} has ${range.cellCount} cells; read at most ${MAX_CELLS} at a time.` };
    range.load('values,formulas');
    await ctx.sync();
    // Numbers to 12 significant digits drops float noise like 127227.40000000001.
    const clean = (v) => (typeof v === 'number' ? String(Number(v.toPrecision(12))) : String(v).replace(/[\t\r\n]+/g, ' '));
    const header = ['row', ...Array.from({ length: range.columnCount }, (_, c) => colLetter(range.columnIndex + c))];
    const rows = range.values.map((row, r) => [range.rowIndex + r + 1, ...row.map(clean)].join('\t'));
    const formulas = {};
    range.formulas.forEach((row, r) => row.forEach((f, c) => {
      if (typeof f === 'string' && f.startsWith('=')) formulas[`${colLetter(range.columnIndex + c)}${range.rowIndex + r + 1}`] = f;
    }));
    return { address: range.address, table: [header.join('\t'), ...rows].join('\n'), ...(Object.keys(formulas).length && { formulas }) };
  }),

  write_cell: ({ cell, value }) => run.write_range({ start_cell: cell, values: [[String(value)]] }),

  write_range: tool(async (ctx, { start_cell, values }) => {
    const rows = values?.length || 0;
    const cols = Math.max(0, ...(values || []).map((r) => r.length));
    if (!rows || !cols) return { error: 'values must be a non-empty 2D array.' };
    const grid = values.map((r) => [...r, ...Array(cols - r.length).fill('')]);
    const range = rangeOf(ctx, start_cell).getCell(0, 0).getResizedRange(rows - 1, cols - 1);
    const note = await snapshot(ctx, range);
    range.formulas = grid;
    await ctx.sync();
    return { written: range.address, ...note };
  }),

  write_formula: tool(async (ctx, { address, formula }) => {
    const range = rangeOf(ctx, address);
    const note = await snapshot(ctx, range);
    range.formulas = formula; // a single value fills the whole range, adjusting relative references
    await ctx.sync();
    return { written: range.address, ...note };
  }),

  clear_range: tool(async (ctx, { address, what = 'contents' }) => {
    const range = rangeOf(ctx, address);
    const note = what === 'formats' ? {} : await snapshot(ctx, range);
    range.clear({ contents: 'Contents', formats: 'Formats', all: 'All' }[what] || 'Contents');
    await ctx.sync();
    return { cleared: address, what, ...note };
  }),

  insert_rows_columns: tool(async (ctx, { address }) => {
    rangeOf(ctx, address).insert(isRows(address) ? 'Down' : 'Right');
    await ctx.sync();
    resetUndo();
    return { inserted: address };
  }),

  delete_rows_columns: async ({ address }) => {
    if (!(await confirmAction(`Delete ${address}? The data in it is deleted too and cannot be undone.`))) return { error: 'User declined.' };
    return Excel.run(async (ctx) => {
      rangeOf(ctx, address).delete(isRows(address) ? 'Up' : 'Left');
      await ctx.sync();
      resetUndo();
      return { deleted: address };
    });
  },

  sort_range: tool(async (ctx, { address, by_column, ascending = true, has_headers = true }) => {
    const range = rangeOf(ctx, address).load('columnIndex');
    const note = await snapshot(ctx, range);
    range.sort.apply([{ key: colIndex(by_column) - range.columnIndex, ascending }], false, has_headers);
    await ctx.sync();
    return { sorted: range.address, ...note };
  }),

  find_text: tool(async (ctx, { text, match_case = false, whole_cell = false }) => {
    const sheets = ctx.workbook.worksheets.load('items/name');
    await ctx.sync();
    const found = sheets.items.map((s) => s.findAllOrNullObject(text, { matchCase: match_case, completeMatch: whole_cell }).load('address'));
    await ctx.sync();
    const matches = found.filter((r) => !r.isNullObject).map((r) => r.address);
    return matches.length ? { matches } : { matches: [], note: 'Not found.' };
  }),

  format_font: tool(async (ctx, { address, bold, italic, underline, color, size, name }) => {
    const font = rangeOf(ctx, address).format.font;
    if (bold !== undefined) font.bold = bold;
    if (italic !== undefined) font.italic = italic;
    if (underline !== undefined) font.underline = underline ? 'Single' : 'None';
    if (color) font.color = color;
    if (size) font.size = size;
    if (name) font.name = name;
    await ctx.sync();
    return { formatted: address };
  }),

  format_fill: tool(async (ctx, { address, color }) => {
    const fill = rangeOf(ctx, address).format.fill;
    if (!color || color.toLowerCase() === 'none') fill.clear();
    else fill.color = color;
    await ctx.sync();
    return { formatted: address };
  }),

  format_border: tool(async (ctx, { address, edges = 'all', style = 'Continuous', weight = 'Thin', color }) => {
    const range = rangeOf(ctx, address).load('rowCount,columnCount');
    await ctx.sync();
    const outside = ['EdgeTop', 'EdgeBottom', 'EdgeLeft', 'EdgeRight'];
    const inside = [...(range.rowCount > 1 ? ['InsideHorizontal'] : []), ...(range.columnCount > 1 ? ['InsideVertical'] : [])];
    const sides = { all: [...outside, ...inside], outside, inside,
      top: ['EdgeTop'], bottom: ['EdgeBottom'], left: ['EdgeLeft'], right: ['EdgeRight'] }[edges] || outside;
    for (const side of sides) {
      const border = range.format.borders.getItem(side);
      border.style = style;
      if (style !== 'None') {
        border.weight = weight;
        if (color) border.color = color;
      }
    }
    await ctx.sync();
    return { formatted: address };
  }),

  format_alignment: tool(async (ctx, { address, horizontal, vertical, wrap_text, merge }) => {
    const range = rangeOf(ctx, address);
    if (merge === true) range.merge(false);
    if (merge === false) range.unmerge();
    if (horizontal) range.format.horizontalAlignment = horizontal;
    if (vertical) range.format.verticalAlignment = vertical;
    if (wrap_text !== undefined) range.format.wrapText = wrap_text;
    await ctx.sync();
    return { formatted: address };
  }),

  format_number: tool(async (ctx, { address, format }) => {
    rangeOf(ctx, address).numberFormat = format; // a single value applies to every cell
    await ctx.sync();
    return { formatted: address };
  }),

  format_size: tool(async (ctx, { address, autofit, column_width, row_height }) => {
    const fmt = rangeOf(ctx, address).format;
    if (column_width) fmt.columnWidth = column_width;
    if (row_height) fmt.rowHeight = row_height;
    if (autofit) { fmt.autofitColumns(); fmt.autofitRows(); }
    await ctx.sync();
    return { formatted: address };
  }),

  freeze_panes: tool(async (ctx, { sheet, rows = 0, columns = 0 }) => {
    const ws = sheetOf(ctx, sheet);
    ws.freezePanes.unfreeze();
    if (rows && columns) ws.freezePanes.freezeAt(ws.getRangeByIndexes(0, 0, rows, columns));
    else if (rows) ws.freezePanes.freezeRows(rows);
    else if (columns) ws.freezePanes.freezeColumns(columns);
    await ctx.sync();
    return { frozen: { rows, columns } };
  }),

  create_table: tool(async (ctx, { address, has_headers = true, name, style }) => {
    const range = rangeOf(ctx, address);
    const table = range.worksheet.tables.add(range, has_headers);
    if (name) table.name = name;
    if (style) table.style = style;
    table.load('name');
    await ctx.sync();
    return { table: table.name };
  }),

  create_chart: tool(async (ctx, { address, type, title, position }) => {
    const range = rangeOf(ctx, address);
    const chart = range.worksheet.charts.add(type, range, 'Auto');
    if (title) chart.title.text = title;
    if (position) chart.setPosition(position);
    chart.load('name');
    await ctx.sync();
    return { chart: chart.name };
  }),

  // Grouping happens inside Excel, so the data never has to pass through the model.
  create_pivot_table: tool(async (ctx, { source, rows, values, columns = [], summarize = 'Sum', destination, name }) => {
    const src = rangeOf(ctx, source);
    const headerRow = src.getRow(0).load('values');
    await ctx.sync();
    // Check names first: a bad name would otherwise leave an empty pivot behind.
    // Match loosely (case, surrounding spaces) but hand Excel the exact header text it knows the field by.
    const headers = headerRow.values[0].map(String);
    const match = (n) => headers.find((h) => h.trim().toLowerCase() === String(n).trim().toLowerCase());
    const unknown = [...rows, ...columns, ...values].filter((n) => !match(n));
    if (unknown.length) return { error: `Unknown header(s): ${unknown.join(', ')}`, headers: headers.map((h) => h.trim()) };

    let dest;
    if (destination) dest = rangeOf(ctx, destination);
    else {
      const sheet = ctx.workbook.worksheets.add().load('name');
      sheet.activate();
      dest = sheet.getRange('A3');
    }
    const pivot = dest.worksheet.pivotTables.add(name || `Pivot_${Date.now().toString(36)}`, src, dest);
    const field = (n) => pivot.hierarchies.getItem(match(n));
    rows.forEach((n) => pivot.rowHierarchies.add(field(n)));
    columns.forEach((n) => pivot.columnHierarchies.add(field(n)));
    values.forEach((n) => { pivot.dataHierarchies.add(field(n)).summarizeBy = summarize; });
    pivot.load('name');
    const at = dest.load('address');
    await ctx.sync();
    return { pivot: pivot.name, at: at.address };
  }),

  // Model-written code runs with the add-in's full access (including the stored API key),
  // so it is opt-in (settings.allowCode) and the user reviews every script before it runs.
  execute_office_js: async ({ code, explanation }) => {
    if (!settings.allowCode) return { error: 'Running code is turned off in API settings.' };
    if (autoRunThisChat) showAutoRun(explanation, code);
    else {
      const question = `${explanation || 'Run this Office.js script?'}\nUndo cannot revert changes made by a script.`;
      const answer = await confirmAction(question, code, true);
      if (!answer) return { error: 'User declined.' };
      if (answer === 'always') autoRunThisChat = true;
    }
    const result = await Excel.run(async (context) => {
      const script = new AsyncFunction('context', 'Excel', code);
      const value = await script(context, Excel);
      await context.sync();
      return value;
    });
    resetUndo(); // the script may have moved cells, so older undo entries could restore into the wrong place
    let json;
    try { json = JSON.stringify(result ?? null); } catch { return { ok: true, result: String(result) }; } // e.g. circular objects
    return { ok: true, result: json.length > CODE_RESULT_LIMIT ? `${json.slice(0, CODE_RESULT_LIMIT)}… (truncated)` : (result ?? null) };
  },
};

const AsyncFunction = Object.getPrototypeOf(async () => {}).constructor;
const CODE_RESULT_LIMIT = 5000;

const CODE_TOOL = fn('execute_office_js',
  'Run Office.js for bulk edits other tools need many calls for. Body of an async function with `context` and `Excel`; '
  + 'load() then await context.sync() before reading; return a small JSON value. User approves.', {
    code: S,
    explanation: str('one sentence for the user'),
  });

const CODE_HINT = `
execute_office_js is available for edits that would take many tool calls. Only touch the workbook; never use fetch,
XMLHttpRequest, localStorage, document or other browser APIs.`;

// Shows Allow/Deny buttons in the chat and resolves to the user's choice: true, false, or 'always'
// (only offered when `offerAlways` is set). `code` is shown for review.
function confirmAction(text, code, offerAlways = false) {
  status('Waiting for approval…');
  return new Promise((resolve) => {
    const box = show('confirm', text);
    if (code) box.append(codeBlock(code));
    const button = (label, cls, value) => {
      const b = Object.assign(document.createElement('button'), { textContent: label, className: cls });
      b.onclick = () => done(value);
      return b;
    };
    const actions = Object.assign(document.createElement('div'), { className: 'actions' });
    const verdicts = { true: '✓ Allowed', false: '✗ Denied', always: '✓ Allowed for the rest of this chat' };
    const done = (value) => {
      actions.replaceWith(Object.assign(document.createElement('span'), { className: 'verdict', textContent: verdicts[value] }));
      resolve(value);
    };
    const allow = button('Allow', 'btn primary', true);
    actions.append(allow, ...(offerAlways ? [button('Always allow', 'btn', 'always')] : []), button('Deny', 'btn', false));
    box.append(actions);
    allow.focus();
  });
}

// Collapsible script code, closed by default; the label says how long it is and flips to "Hide".
function codeBlock(code) {
  const lines = code.split('\n').length;
  const label = (open) => `${open ? 'Hide' : 'Show'} code (${lines} line${lines === 1 ? '' : 's'})`;
  const details = document.createElement('details');
  const summary = Object.assign(document.createElement('summary'), { textContent: label(false) });
  details.append(summary, Object.assign(document.createElement('pre'), { textContent: code }));
  details.ontoggle = () => { summary.textContent = label(details.open); };
  return details;
}

// Shown instead of the approval card while scripts are allowed for this chat, so the user still sees what ran.
function showAutoRun(explanation, code) {
  const box = show('notice', `Running script (allowed for this chat): ${explanation || 'Office.js script'}`);
  const details = codeBlock(code);
  const askAgain = Object.assign(document.createElement('button'), { className: 'btn', textContent: 'Ask again' });
  askAgain.title = 'Ask before each script for the rest of this chat';
  askAgain.onclick = () => { autoRunThisChat = false; document.querySelectorAll('.ask-again').forEach((b) => b.remove()); };
  const actions = Object.assign(document.createElement('div'), { className: 'actions ask-again' });
  actions.append(askAgain);
  box.append(details, actions);
}

// Links must open outside the task pane, otherwise they replace the add-in.
DOMPurify.addHook('afterSanitizeAttributes', (node) => {
  if (node.tagName === 'A') { node.target = '_blank'; node.rel = 'noopener'; }
});

// Model text can echo cell contents, so sanitize before rendering as HTML.
const markdown = (text) => DOMPurify.sanitize(marked.parse(text));

function show(role, text) {
  const div = document.createElement('div');
  div.className = `msg ${role}`;
  if (role === 'model') div.innerHTML = markdown(text);
  else if (role === 'tool') { // one truncated line; full text on hover
    div.append(Object.assign(document.createElement('span'), { textContent: text }));
    div.title = text;
  } else div.textContent = text;
  $('log').append(div);
  div.scrollIntoView({ block: 'end' });
  return div;
}

function status(text) {
  $('status').hidden = !text;
  $('statusText').textContent = text || '';
}

const provider = () => PROVIDERS[settings.provider];
const baseUrl = () => (settings.provider === 'custom' ? settings.url : provider().url).replace(/\/+$/, '');
const apiKey = () => settings.keys[settings.provider] || '';

function request(path, body) {
  const key = apiKey();
  const headers = { Authorization: `Bearer ${key}`, 'Content-Type': 'application/json', ...provider().headers?.(key) };
  // Some providers (e.g. OpenAI) omit CORS headers on 401, so a bad key surfaces as a network error.
  return fetch(`${baseUrl()}/${path}`, { method: body ? 'POST' : 'GET', headers, body: body && JSON.stringify(body) })
    .catch(() => { throw new Error('Could not reach the provider. Check the API key, base URL and internet connection.'); });
}

async function readJson(res) {
  const raw = await res.text();
  let data;
  try { data = JSON.parse(raw); } catch {
    throw new Error(`Reply is not JSON (HTTP ${res.status}). Check the base URL. Body: ${raw.slice(0, 200)}`);
  }
  if (Array.isArray(data)) data = data[0] || {}; // Gemini wraps errors in an array
  const err = data.error || data.choices?.[0]?.error; // OpenRouter can report errors with HTTP 200
  if (!res.ok || err) throw new Error(err?.message || (typeof err === 'string' && err) || `HTTP ${res.status}: ${raw.slice(0, 300)}`);
  return data;
}

const api = async (path, body) => readJson(await request(path, body));

// Streams one assistant turn. onEvent('text', fullTextSoFar) | onEvent('tool', name)
async function chat(body, onEvent) {
  const res = await request('chat/completions', { ...body, stream: true });
  if (!res.ok || !res.headers.get('content-type')?.includes('event-stream')) { // error, or provider ignored stream
    const data = await readJson(res);
    const msg = data.choices?.[0]?.message;
    if (!msg) throw new Error(`The model sent no answer. Provider reply: ${JSON.stringify(data).slice(0, 500)}`);
    if (msg.content) onEvent('text', msg.content);
    return msg;
  }

  const msg = { content: '', tool_calls: [] };
  const reader = res.body.pipeThrough(new TextDecoderStream()).getReader();
  let buffer = '';
  for (let chunk; !(chunk = await reader.read()).done;) {
    const lines = (buffer += chunk.value).split('\n');
    buffer = lines.pop(); // keep the incomplete last line for the next read
    for (const line of lines) {
      const payload = line.startsWith('data:') && line.slice(5).trim();
      if (!payload || payload === '[DONE]') continue;
      const event = JSON.parse(payload);
      const err = event.error || event.choices?.[0]?.error;
      if (err) throw new Error(err.message || JSON.stringify(err));
      const delta = event.choices?.[0]?.delta || {};
      if (delta.content) onEvent('text', (msg.content += delta.content));
      for (const part of delta.tool_calls || []) {
        const call = (msg.tool_calls[part.index ?? msg.tool_calls.length] ??= { id: '', type: 'function', function: { name: '', arguments: '' } });
        if (part.id) call.id = part.id;
        if (part.function?.name) onEvent('tool', (call.function.name = part.function.name));
        if (part.function?.arguments) call.function.arguments += part.function.arguments;
        if (part.extra_content) call.extra_content = part.extra_content; // Gemini thought signature
      }
    }
  }
  msg.tool_calls = msg.tool_calls.filter(Boolean).map((c, i) => ({ ...c, id: c.id || `call_${i}` }));
  if (!msg.content && !msg.tool_calls.length) throw new Error('The model sent no answer (empty stream).');
  return msg;
}

// OpenRouter uses its unified `reasoning` object; the other providers take OpenAI's `reasoning_effort`.
const effortParams = () => (!settings.effort ? {}
  : settings.provider === 'openrouter' ? { reasoning: { effort: settings.effort } }
  : { reasoning_effort: settings.effort });

// The whole history is re-sent every step, so old bulky tool data would be paid for again and again.
// Keep the newest tool output (up to KEEP_TOOL_CHARS, and always the latest step) verbatim; replace older
// large results and large write arguments with a short note. The model can re-read a range if it needs it.
const KEEP_TOOL_CHARS = 40000;
const BIG = 1500;
const OMITTED_RESULT = '{"omitted":"Old tool result removed to save tokens. Call the tool again if you still need this data."}';
const OMITTED_ARGS = '{"omitted":"Arguments removed to save tokens; the call already ran."}';

function compactHistory() {
  const latest = messages.findLastIndex((m) => m.role === 'assistant');
  let kept = 0;
  for (let i = messages.length - 1; i >= 0; i--) {
    const m = messages[i];
    if (m.role === 'tool' && m.content !== OMITTED_RESULT) {
      kept += m.content.length;
      if (i < latest && kept > KEEP_TOOL_CHARS && m.content.length > BIG) m.content = OMITTED_RESULT;
    }
    if (m.role === 'assistant' && i < latest) {
      for (const call of m.tool_calls || []) {
        if (call.function.arguments.length > BIG) call.function.arguments = OMITTED_ARGS;
      }
    }
  }
}

async function send(text) {
  if (text) messages.push({ role: 'user', content: text });
  let useEffort = true;
  for (let step = 0; step < MAX_STEPS; step++) {
    status('Thinking…');
    compactHistory();
    let bubble = null;
    const body = {
      model: settings.models[settings.provider],
      messages: [{ role: 'system', content: settings.allowCode ? SYSTEM + CODE_HINT : SYSTEM }, ...messages],
      tools: settings.allowCode ? [...TOOLS, CODE_TOOL] : TOOLS,
    };
    const onEvent = (type, value) => {
      if (type === 'tool') return status(`Preparing ${value}…`);
      status('Answering…');
      bubble ??= show('model', '');
      bubble.innerHTML = markdown(value);
      bubble.scrollIntoView({ block: 'end' });
    };
    let msg;
    try {
      msg = await chat({ ...body, ...(useEffort && effortParams()) }, onEvent);
    } catch (e) {
      // Non-reasoning models (or providers like Mistral) reject the effort field: retry without it.
      if (!useEffort || !settings.effort || !/reason/i.test(e.message)) throw e;
      useEffort = false;
      show('tool', `This model does not support effort "${settings.effort}"; sent without it.`);
      msg = await chat(body, onEvent);
    }
    const calls = msg.tool_calls || [];
    // tool_calls kept verbatim: some providers (Gemini) attach signatures that must be sent back
    messages.push({ role: 'assistant', content: msg.content || null, ...(calls.length && { tool_calls: calls }) });
    if (!calls.length) return;

    for (const call of calls) {
      const { name, arguments: rawArgs } = call.function;
      status(`Running ${name}…`);
      show('tool', `${name} ${rawArgs || '{}'}`);
      let result;
      try { result = await run[name](JSON.parse(rawArgs || '{}')); } catch (e) { result = { error: e.message }; }
      messages.push({ role: 'tool', tool_call_id: call.id, content: JSON.stringify(result) });
    }
  }
  showContinue();
}

let modelIds = [];

async function loadModels() {
  modelIds = [];
  renderModelList();
  if (!baseUrl() || !apiKey()) return;
  try {
    const { data = [] } = await api('models');
    modelIds = data
      .filter((m) => !m.supported_parameters || m.supported_parameters.includes('tools')) // OpenRouter: tool-capable only
      .map((m) => m.id.replace(/^models\//, ''))
      .sort();
  } catch {} // some custom endpoints have no /models; the user can still type a model name
  renderModelList();
}

function modelRow(id, label = id) {
  const row = document.createElement('button');
  row.type = 'button';
  row.className = 'model-row';
  row.title = id;
  row.setAttribute('role', 'option');
  row.setAttribute('aria-selected', String(id === settings.models[settings.provider]));
  row.append(Object.assign(document.createElement('span'), { textContent: label }));
  row.onclick = () => chooseModel(id);
  return row;
}

function renderModelList() {
  const query = $('modelSearch').value.trim();
  const rows = modelIds
    .filter((id) => id.toLowerCase().includes(query.toLowerCase()))
    .slice(0, 100) // OpenRouter lists hundreds; search narrows it down
    .map((id) => modelRow(id));
  if (query && !modelIds.includes(query)) rows.push(modelRow(query, `Use "${query}"`)); // last, so Enter picks a real match
  if (!rows.length) {
    const text = modelIds.length ? 'No matching models.' : 'Type a model name. The list loads once an API key is set.';
    rows.push(Object.assign(document.createElement('p'), { className: 'hint', textContent: text }));
  }
  $('modelList').replaceChildren(...rows);
}

function chooseModel(id) {
  settings.models[settings.provider] = id;
  save();
  render();
  openMenu(null);
  $('input').focus();
}

function save() {
  try { localStorage.setItem('settings', JSON.stringify(settings)); } catch {}
}

function render() {
  const p = provider();
  $('provider').value = settings.provider;
  $('urlRow').hidden = settings.provider !== 'custom';
  $('url').value = settings.url;
  $('key').value = apiKey();
  $('allowCode').checked = settings.allowCode;
  $('keyLink').hidden = !p.keyUrl;
  $('keyLink').href = p.keyUrl || '#';
  const model = settings.models[settings.provider];
  $('chipText').textContent = model ? model.split('/').pop() : 'Choose a model'; // drop "vendor/" so it fits
  $('chipTag').textContent = settings.effort;
  $('chipTag').hidden = !model || !settings.effort;
  $('modelChip').classList.toggle('setup', !apiKey() || !model);
  $('modelChip').title = model ? `${p.name} · ${model}` : 'Choose a model';
  document.querySelectorAll('[data-effort]').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.effort === settings.effort)));
}

// Opens one popover ('modelMenu' or 'settings') and closes the other; null closes both.
function openMenu(name) {
  for (const id of ['modelMenu', 'settings']) $(id).hidden = id !== name;
  $('modelChip').setAttribute('aria-expanded', String(name === 'modelMenu'));
  $('apiBtn').setAttribute('aria-expanded', String(name === 'settings'));
  if (name === 'modelMenu') {
    $('modelSearch').value = '';
    renderModelList();
    $('modelSearch').focus();
  }
}

// What is missing before a chat can be sent: 'settings' (API), 'modelMenu' (model), or null.
const missing = () => (!apiKey() || !baseUrl() ? 'settings' : !settings.models[settings.provider] ? 'modelMenu' : null);

function newChat() {
  messages = [];
  autoRunThisChat = false;
  document.querySelectorAll('#log .msg').forEach((el) => el.remove());
  $('input').focus();
}

function autoGrow() {
  const input = $('input');
  input.style.height = 'auto';
  // Empty input: keep the natural one-line height (measuring while the pane is hidden can return junk).
  if (input.value) input.style.height = `${input.scrollHeight}px`;
}

function setBusy(busy) {
  $('send').disabled = busy;
  $('newChat').disabled = busy; // resetting history mid-turn would orphan tool calls
}

Office.onReady(() => {
  try { Object.assign(settings, JSON.parse(localStorage.getItem('settings'))); } catch {}
  if (!PROVIDERS[settings.provider]) settings.provider = 'openrouter';
  $('provider').replaceChildren(...Object.entries(PROVIDERS).map(([id, p]) => new Option(p.name, id)));
  render();
  loadModels();
  if (missing()) openMenu(missing());

  // API settings
  $('provider').onchange = () => { settings.provider = $('provider').value; save(); render(); loadModels(); };
  $('url').onchange = () => { settings.url = $('url').value.trim(); save(); loadModels(); };
  $('key').onchange = () => { settings.keys[settings.provider] = $('key').value.trim(); save(); render(); loadModels(); };
  $('allowCode').onchange = () => { settings.allowCode = $('allowCode').checked; save(); render(); };  $('apiBtn').onclick = () => openMenu($('settings').hidden ? 'settings' : null);
  $('closeSettings').onclick = () => openMenu(null);
  $('doneSettings').onclick = () => openMenu(missing() === 'modelMenu' ? 'modelMenu' : null);

  // Model picker
  $('modelChip').onclick = () => openMenu($('modelMenu').hidden ? (apiKey() ? 'modelMenu' : 'settings') : null);
  $('modelSearch').oninput = renderModelList;
  $('modelSearch').onkeydown = (e) => {
    if (e.key === 'Enter') { e.preventDefault(); $('modelList').querySelector('.model-row')?.click(); }
  };
  document.querySelectorAll('[data-effort]').forEach((b) => {
    b.onclick = () => { settings.effort = b.dataset.effort; save(); render(); };
  });

  // Close popovers with Escape or a click outside them.
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') openMenu(null); });
  document.addEventListener('pointerdown', (e) => {
    if (!e.target.closest('.sheet, #modelChip, #apiBtn')) openMenu(null);
  });

  $('newChat').onclick = newChat;
  $('input').oninput = autoGrow;
  document.querySelectorAll('.suggest').forEach((btn) => {
    btn.onclick = () => { $('input').value = btn.dataset.prompt; $('chat').requestSubmit(); };
  });

  $('undo').onclick = () => Excel.run(async (ctx) => {
    const last = undoStack.pop();
    rangeOf(ctx, last.address).formulas = last.formulas;
    await ctx.sync();
    show('tool', `↶ restored ${last.address}`);
  }).catch((e) => show('error', e.message)).finally(() => { $('undo').disabled = !undoStack.length; });

  $('input').onkeydown = (e) => {
    if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); $('chat').requestSubmit(); }
  };

  $('chat').onsubmit = async (e) => {
    e.preventDefault();
    const text = $('input').value.trim();
    if (!text || $('send').disabled) return;
    if (missing()) return openMenu(missing());
    $('input').value = '';
    autoGrow();
    show('user', text);
    converse(text);
  };
});

// Runs one turn with the UI locked. text = null resumes a turn paused at MAX_STEPS.
async function converse(text) {
  document.querySelectorAll('.continue').forEach((b) => b.remove()); // an old pause is stale once a new turn starts
  setBusy(true);
  const turnStart = messages.length;
  try {
    await send(text);
  } catch (err) {
    messages.length = turnStart; // drop the half-finished turn so the next request stays valid
    show('error', err.message);
  } finally {
    status(null);
    setBusy(false);
  }
}

function showContinue() {
  const box = show('notice', `Paused after ${MAX_STEPS} steps, so a model stuck in a loop can't keep running up API costs.`);
  const button = Object.assign(document.createElement('button'), { className: 'btn primary continue', textContent: 'Continue' });
  button.onclick = () => { if (!$('send').disabled) converse(null); };
  const actions = Object.assign(document.createElement('div'), { className: 'actions' });
  actions.append(button);
  box.append(actions);
}
