const colors = {
  paper: '#F5FAF7', white: '#FFFFFF', mint: '#E2F3E9', editable: '#ECF9F0',
  ink: '#123A2B', muted: '#4A695B', green: '#137454', bar: '#80CDA5',
};
const seriesColors = ['#137454', '#55A580', '#326E71', '#8EAE58', '#356041', '#627F95'];
const formats = { money: '"$"#,##0.00;("$"#,##0.00)', percent: '0.0%', number: '#,##0.##', text: '@' };
const chartTypes = new Map([['line', 'Line'], ['column', 'ColumnClustered'], ['bar', 'BarClustered']]);
const editableKinds = new Set(['input', 'number', 'slider', 'dropdown']);
const maxRow = 1_048_576;
const col = index => String.fromCharCode(66 + index); // Planner uses B:H (up to seven columns).
const supports = version => globalThis.Office?.context?.requirements?.isSetSupported('ExcelApi', version) === true;

// Range.values can interpret strings as formulas. The only executable formulas we
// write arrive in dedicated slots from the upstream compiler, never from text/edits.
const safeText = text => /^[\s\u0000-\u001f\u007f-\u009f]*[=+\-@']/u.test(text) ? `'${text}` : text;
const cellValue = value => typeof value === 'string' ? safeText(value) : (value ?? '');
const put = (range, value) => { range.values = [[cellValue(value)]]; };
const isFormula = value => value !== null && typeof value === 'object' &&
  (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null) &&
  Object.keys(value).length === 1 && Object.hasOwn(value, 'formula') && typeof value.formula === 'string';

function sheetName(title, sheets) {
  const taken = new Set(sheets.map(sheet => sheet.name.toLowerCase()));
  taken.add('history'); // Reserved by Excel.
  const base = title.replace(/[\\/:*?\[\]\u0000-\u001f]/g, ' ').replace(/^[\s']+|[\s']+$/g, '') || 'Dashboard';
  for (let i = 1; ; i++) {
    const suffix = i === 1 ? '' : ` (${i})`;
    const stem = base.slice(0, 31 - suffix.length).replace(/[\uD800-\uDBFF]$|[\s']+$/g, '');
    const name = (stem || 'Dashboard') + suffix;
    if (!taken.has(name.toLowerCase())) return name;
  }
}

function paint(range, { fill, color = colors.ink, size = 11, bold = false, height, wrap = false }) {
  const fmt = range.format;
  if (fill) fmt.fill.color = fill;
  fmt.font.name = 'Aptos';
  fmt.font.size = size;
  fmt.font.bold = bold;
  fmt.font.color = color;
  fmt.verticalAlignment = 'Center';
  fmt.wrapText = wrap;
  if (height !== undefined) fmt.rowHeight = height;
}

function band(sheet, row, text, style, first = 'B', last = 'F') {
  const range = sheet.getRange(`${first}${row}:${last}${row}`);
  range.merge();
  paint(range, style);
  const cell = sheet.getRange(`${first}${row}`);
  cell.numberFormat = [['@']];
  put(cell, text);
}

function layout(sheet, title) {
  sheet.showGridlines = false;
  sheet.tabColor = colors.green;
  const widths = { A: 18, B: 200, C: 138, D: 96, E: 96, F: 96, G: 90, H: 90 };
  for (const [column, width] of Object.entries(widths)) sheet.getRange(`${column}:${column}`).format.columnWidth = width;
  sheet.getRange('A1').format.rowHeight = 16;
  sheet.getRange('A4').format.rowHeight = 12;
  band(sheet, 2, title, { fill: colors.mint, size: 25, bold: true, height: 64, wrap: true });
  band(sheet, 3, 'Edit the pale green input cells. Formulas, tables and charts update in Excel.',
    { fill: colors.paper, color: colors.muted, height: 29, wrap: true });
  sheet.activate();
  sheet.getRange('B2').select();
}

function displayNumber(value, format) {
  const styles = { percent: { style: 'percent', maximumFractionDigits: 8 }, money: { style: 'currency', currency: 'USD', maximumFractionDigits: 8 } };
  return value.toLocaleString('en-US', styles[format] ?? { maximumFractionDigits: 12 });
}

function validateValue(field, value) {
  switch (field.kind) {
    case 'number':
    case 'slider': {
      if (!Number.isFinite(value) || value < field.min || value > field.max) {
        throw new RangeError(`${field.label} must be a number between ${field.min} and ${field.max}.`);
      }
      if (field.step !== undefined) {
        const steps = (value - field.min) / field.step;
        if (!Number.isFinite(steps) || Math.abs(steps - Math.round(steps)) >= 1e-7) {
          throw new RangeError(`${field.label} must follow the step of ${field.step}.`);
        }
      }
      break;
    }
    case 'dropdown':
      if (!field.options.includes(value)) throw new RangeError(`Choose an option for ${field.label}.`);
      break;
    case 'input':
      if (typeof value !== 'string' || value.length > 32_767) throw new TypeError(`${field.label} must be Excel cell text.`);
      break;
  }
}

function validation(cell, rule, message, allowBlank = false) {
  const dv = cell.dataValidation;
  dv.rule = rule;
  dv.ignoreBlanks = allowBlank;
  dv.errorAlert = { showAlert: true, style: 'Stop', title: 'Check the input', message };
}

function sliderBar(cell, min, max) {
  const bar = cell.conditionalFormats.add('DataBar').dataBar;
  bar.lowerBoundRule = { type: 'Number', formula: String(min) };
  bar.upperBoundRule = { type: 'Number', formula: String(max) };
  bar.showDataBarOnly = false;
  bar.positiveFormat.fillColor = colors.bar;
  bar.positiveFormat.gradientFill = false;
}

function renderField(sheet, op, address, checkbox, nextOptionRow) {
  const { row, label, kind } = op;
  paint(sheet.getRange(`B${row}:F${row}`), { fill: colors.paper, height: 36 });
  const labelCell = sheet.getRange(`B${row}`);
  paint(labelCell, { bold: true, wrap: true });
  labelCell.numberFormat = [['@']];
  put(labelCell, label);
  const cell = sheet.getRange(address);
  const metric = kind === 'metric';
  paint(cell, { fill: metric ? colors.mint : colors.editable, color: colors.green, bold: true, size: metric ? 17 : 12 });
  if (metric) {
    // Apply display formatting after assigning the formula, including for text metrics.
    cell.formulas = [[op.formula]];
    cell.numberFormat = [[formats[op.format] ?? 'General']];
    return;
  }
  if (kind === 'action') {
    cell.format.horizontalAlignment = 'Center';
    if (checkbox) {
      put(cell, false);
      cell.control = { type: 'Checkbox' };
    } else {
      put(cell, '');
      validation(cell, { list: { inCellDropDown: true, source: 'Run' } }, 'Select Run to restore the input defaults.', true);
    }
    band(sheet, row, checkbox ? 'With Studio open, check to restore defaults' : 'With Studio open, select Run to restore defaults',
      { color: colors.muted, wrap: true }, 'D');
    return;
  }
  if (kind === 'input' || kind === 'dropdown') {
    cell.numberFormat = [['@']];
    put(cell, op.value);
    if (kind === 'dropdown') {
      // A same-sheet range supports commas and avoids treating option text as a list formula.
      const source = sheet.getRange(`J${nextOptionRow}:J${nextOptionRow + op.options.length - 1}`);
      source.numberFormat = op.options.map(() => ['@']);
      source.values = op.options.map(option => [safeText(option)]);
      source.columnHidden = true;
      validation(cell, { list: { inCellDropDown: true, source } }, 'Choose a value from the list.');
    }
    return;
  }
  const { min, max, step, format, value } = op;
  // Text formatting (@) would make typed edits strings and defeat numeric validation.
  cell.numberFormat = [[format === 'text' ? 'General' : (formats[format] ?? formats.number)]];
  put(cell, value);
  const bounds = `${displayNumber(min, format)} to ${displayNumber(max, format)}`;
  let rule = { decimal: { operator: 'Between', formula1: min, formula2: max } };
  if (step !== undefined) {
    const units = `((${address}-(${min}))/(${step}))`;
    rule = { custom: { formula: `=AND(ISNUMBER(${address}),${address}>=${min},${address}<=${max},ABS(${units}-ROUND(${units},0))<1E-7)` } };
  }
  const hint = step === undefined ? bounds : `${bounds} · Step ${displayNumber(step, format)}`;
  validation(cell, rule, `Enter a number: ${hint}.`);
  band(sheet, row, hint, { color: colors.muted, wrap: true }, 'D');
  if (kind === 'slider' && supports('1.6')) sliderBar(cell, min, max);
}

function tableGeometry({ row, headers, rows }) {
  const header = row + 1;
  const first = row + 2;
  const end = header + rows.length;
  return { header, first, end, address: `B${header}:${col(headers.length - 1)}${end}` };
}

function renderTable(sheet, op) {
  const { header, first, end, address } = tableGeometry(op);
  const { row, label, headers, rows } = op;
  band(sheet, row, label, { fill: colors.mint, bold: true, height: 29, wrap: true });
  const headerRange = sheet.getRange(`B${header}:${col(headers.length - 1)}${header}`);
  headerRange.format.rowHeight = 29;
  headerRange.format.wrapText = true;
  headerRange.numberFormat = [headers.map(() => '@')];
  headerRange.values = [headers.map(safeText)];
  if (rows.length) {
    const body = sheet.getRange(`B${first}:${col(headers.length - 1)}${end}`);
    paint(body, { height: 24 });
    body.numberFormat = rows.map(r => r.map(v => typeof v === 'string' ? '@' : 'General'));
    body.values = rows.map(r => r.map(v => isFormula(v) ? '' : cellValue(v)));
    for (const [i, r] of rows.entries()) {
      for (const [j, v] of r.entries()) {
        if (isFormula(v)) sheet.getRange(`${col(j)}${first + i}`).formulas = [[v.formula]];
      }
    }
  }
  // Write the grid before making it a table so Excel does not auto-fill a calculated
  // column over individually compiled formulas or literal cells in that column.
  const table = sheet.tables.add(sheet.getRange(address), true);
  table.style = 'TableStyleLight14';
  table.showBandedRows = true;
}

async function renderChart(context, sheet, { row, label, source, type }) {
  const { first, end, address } = tableGeometry(source);
  const chart = sheet.charts.add(chartTypes.get(type), sheet.getRange(address), 'Columns');
  chart.setPosition(`B${row}`, `H${row + 13}`);
  chart.title.text = label;
  chart.title.visible = true;
  chart.legend.visible = source.headers.length > 2;
  chart.legend.position = 'Bottom';
  chart.format.fill.setSolidColor(colors.white);
  // Excel guesses whether column B is a series or categories. Replace its guess
  // with live range references for each series, excluding headers and category data.
  chart.series.load('items');
  await context.sync();
  for (const series of chart.series.items) series.delete();
  const categories = sheet.getRange(`B${first}:B${end}`);
  for (let j = 1; j < source.headers.length; j++) {
    const series = chart.series.add(source.headers[j]);
    const column = col(j);
    series.setXAxisValues(categories);
    series.setValues(sheet.getRange(`${column}${first}:${column}${end}`));
    const color = seriesColors[(j - 1) % seriesColors.length];
    if (type === 'line') {
      series.format.line.color = color;
      series.format.line.weight = 2.25;
    } else {
      series.format.fill.setSolidColor(color);
    }
  }
}

export class ExcelSurface {
  #sheetId;
  #excel;
  #tail = Promise.resolve();
  #closed = false;
  #subscription;
  #fields = new Map();
  #byAddress = new Map();
  #written = new Set();
  #watchers = new Set();
  #nextOptionRow = 1;

  get sheetId() { return this.#sheetId; }

  #enqueue(fn) {
    const next = this.#tail.then(fn);
    this.#tail = next.catch(() => {});
    return next;
  }

  #run(fn) {
    if (!this.#sheetId || this.#closed) throw new Error('Excel surface is not open.');
    return this.#excel.run(context => fn(context, context.workbook.worksheets.getItem(this.#sheetId)));
  }

  async open(title) {
    return this.#enqueue(async () => {
      if (this.#sheetId || this.#closed) throw new Error('An Excel surface can only be opened once.');
      if (typeof title !== 'string') throw new TypeError('Expected a dashboard title.');
      this.#excel = globalThis.Excel;
      if (!this.#excel?.run) throw new Error('Excel Office.js is not available.');
      if (!supports('1.8')) throw new Error('This dashboard needs ExcelApi 1.8 or later.');
      await this.#excel.run(async context => {
        const sheets = context.workbook.worksheets;
        sheets.load('items/name');
        await context.sync();
        const sheet = sheets.add(sheetName(title, sheets.items));
        sheet.load('id');
        await context.sync();
        this.#sheetId = sheet.id;
        layout(sheet, title);
        await context.sync();
      });
      return this.#sheetId;
    });
  }

  async write(op) {
    return this.#enqueue(async () => {
      const { kind, row, id } = op;
      if (!Number.isInteger(row) || row < 4 || row > maxRow || this.#written.has(id)) {
        throw new Error('Invalid or duplicate dashboard operation.');
      }
      if (kind === 'action' && op.action !== 'reset') throw new Error('Only the reset action is supported.');
      if (kind === 'chart' && (!chartTypes.has(op.type) || !op.source.rows.length)) throw new Error('Invalid chart source or type.');
      const address = `C${row}`;
      const checkbox = kind === 'action' && supports('1.18');
      await this.#run(async (context, sheet) => {
        switch (kind) {
          case 'heading':
            band(sheet, row, op.text, { fill: colors.mint, size: 14, bold: true, height: 36, wrap: true });
            break;
          case 'note':
            band(sheet, row, op.text, { fill: colors.paper, color: colors.muted, height: op.text.length > 110 ? 49 : 32, wrap: true });
            break;
          case 'metric': case 'action': case 'input': case 'number': case 'slider': case 'dropdown':
            if (editableKinds.has(kind)) validateValue(op, op.value);
            renderField(sheet, op, address, checkbox, this.#nextOptionRow);
            break;
          case 'table': renderTable(sheet, op); break;
          case 'chart': await renderChart(context, sheet, op); break;
          default: throw new Error(`Unsupported dashboard operation: ${kind}`);
        }
        await context.sync();
      });

      if (kind === 'dropdown') this.#nextOptionRow += op.options.length;
      if (editableKinds.has(kind) || kind === 'metric' || kind === 'action') {
        const field = { ...op, address, checkbox, current: op.value };
        if (op.options) field.options = [...op.options];
        this.#fields.set(id, field);
        this.#byAddress.set(address, field);
      }
      this.#written.add(id);
    });
  }

  async finish() {
    return this.#enqueue(async () => {
      if (this.#subscription) return;
      await this.#run(async (context, sheet) => {
        const subscription = sheet.onChanged.add(event => this.#onChanged(event));
        await context.sync();
        this.#subscription = subscription;
      });
    });
  }

  async set(id, value) {
    const changes = await this.#enqueue(async () => {
      const field = this.#fields.get(id);
      if (!field || !editableKinds.has(field.kind)) throw new Error(`No editable input: ${id}`);
      validateValue(field, value);
      await this.#run(async (context, sheet) => {
        put(sheet.getRange(field.address), value);
        await context.sync();
      });
      return this.#update([[field, value]]);
    });
    this.#notify(changes);
  }

  async #reset() {
    const changes = [];
    await this.#run(async (context, sheet) => {
      for (const field of this.#fields.values()) {
        if (editableKinds.has(field.kind)) {
          put(sheet.getRange(field.address), field.value);
          changes.push([field, field.value]);
        } else if (field.kind === 'action') {
          put(sheet.getRange(field.address), field.checkbox ? false : '');
        }
      }
      await context.sync();
    });
    return this.#update(changes);
  }

  async reset() {
    this.#notify(await this.#enqueue(() => this.#reset()));
  }

  async focus() {
    return this.#enqueue(() => this.#run(async (context, sheet) => {
      sheet.activate();
      await context.sync();
    }));
  }

  /** Subscribe to editable values via fn({ id, value }). Returns an unsubscribe function. */
  watch(fn) {
    if (this.#closed) throw new Error('Excel surface is closed.');
    if (typeof fn !== 'function') throw new TypeError('Expected a change callback.');
    this.#watchers.add(fn);
    return () => this.#watchers.delete(fn);
  }

  #update(changes) {
    return changes.filter(([field, value]) => {
      if (Object.is(field.current, value)) return false;
      field.current = value;
      return true;
    });
  }

  #notify(changes) {
    if (this.#closed) return;
    for (const [field, value] of changes) {
      for (const fn of this.#watchers) {
        Promise.resolve().then(() => {
          if (this.#watchers.has(fn)) return fn({ id: field.id, value });
        }).catch(error => console.error('Excel input watcher failed:', error));
      }
    }
  }

  async #onChanged(event) {
    if (event.worksheetId !== this.#sheetId || event.source !== 'Local' || event.triggerSource === 'ThisLocalAddin') return;
    if (event.changeType && event.changeType !== 'RangeEdited') return;
    // Paste over multiple cells and unrelated edits are not actions.
    const address = event.address?.split('!').at(-1).replaceAll('$', '').toUpperCase();
    const field = this.#byAddress.get(address);
    if (!field || field.kind === 'metric') return;
    const changes = await this.#enqueue(async () => {
      if (this.#closed) return [];
      const value = await this.#run(async (context, sheet) => {
        const cell = sheet.getRange(field.address);
        cell.load('values');
        await context.sync();
        return cell.values[0][0];
      });
      if (field.kind === 'action') return value === (field.checkbox ? true : 'Run') ? this.#reset() : [];
      return this.#update([[field, value]]);
    });
    this.#notify(changes);
  }

  // Leave all native worksheet objects intact; only disconnect our event handler.
  async close() {
    return this.#enqueue(async () => {
      this.#closed = true;
      this.#watchers.clear();
      if (this.#subscription) {
        const subscription = this.#subscription;
        await this.#excel.run(subscription.context, async context => {
          subscription.remove();
          await context.sync();
        });
        this.#subscription = undefined;
      }
    });
  }
}
