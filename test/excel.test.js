import assert from 'node:assert/strict';
import test from 'node:test';
import { ExcelSurface } from '../src/excel.js';

// Records Office.js calls and property assignments. It does not render a workbook,
// interpret Excel formulas, or simulate the host's validation/checkbox UI.
function recorder(t, { checkbox = false, dataBar = true } = {}) {
  const log = [];
  const cells = new Map();
  let handler;
  let nextSheet = 0;
  let name = 'Budget (2)';
  let active = 'unrelated';
  const record = (type, ...args) => log.push([type, ...args]);
  const formatting = (address, part) => new Proxy({}, {
    set(obj, key, value) { record('style', address, `${part}.${key}`, value); return Reflect.set(obj, key, value); },
  });
  const range = (address) => {
    const format = formatting(address, 'format');
    format.fill = formatting(address, 'fill');
    format.font = formatting(address, 'font');
    return {
      address, format,
      load: property => record('loadRange', address, property),
      select: () => record('select', address),
      merge: () => record('merge', address),
      get values() { return cells.get(address) ?? [['']]; },
      set values(value) { cells.set(address, value); record('values', address, value); },
      set formulas(value) { record('formulas', address, value); },
      set numberFormat(value) { record('numberFormat', address, value); },
      set columnHidden(value) { record('columnHidden', address, value); },
      set control(value) { assert.ok(checkbox); record('control', address, value); },
      dataValidation: {
        set rule(value) {
          if (value.list?.source?.address) value = { list: { ...value.list, source: value.list.source.address } };
          record('validation', address, value);
        },
      },
      conditionalFormats: {
        add(type) {
          assert.ok(dataBar);
          record('conditionalFormat', address, type);
          const bar = formatting(address, 'dataBar');
          bar.positiveFormat = formatting(address, 'dataBar.positiveFormat');
          return { dataBar: bar };
        },
      },
    };
  };
  const chart = () => ({
    title: {}, legend: {}, format: { fill: { setSolidColor() {} } },
    setPosition: (start, end) => record('position', start, end),
    series: {
      load: () => {},
      items: [{ delete: () => record('deleteInferredSeries') }],
      add(label) {
        return {
          format: { fill: { setSolidColor() {} }, line: {} },
          setXAxisValues: source => record('categories', label, source.address),
          setValues: source => record('seriesValues', label, source.address),
        };
      },
    },
  });
  const sheet = {
    id: 'generated-id',
    get name() { return name; },
    set name(value) { name = value; },
    load: property => record('loadSheet', property),
    getRange: range,
    activate() { active = this.id; record('activate', this.id); },
    tables: { add(source, hasHeaders) { record('table', source.address, hasHeaders); return {}; } },
    charts: { add(type, source, orientation) { record('chart', type, source.address, orientation); return chart(); } },
    onChanged: {
      add(fn) {
        assert.equal(handler, undefined);
        handler = fn;
        return { context, remove() { assert.equal(currentContext, context); handler = undefined; record('remove'); } };
      },
    },
  };
  const worksheets = {
    items: [{ name: 'Budget' }, { name: 'Existing' }],
    load: property => record('loadSheets', property),
    add(title) { nextSheet++; name = title; record('add', title); return sheet; },
    getItem(id) { assert.equal(id, sheet.id); record('getItem', id); return sheet; },
    getActiveWorksheet() { assert.fail('must not resolve by active worksheet'); },
  };
  const context = { workbook: { worksheets }, sync: async () => record('sync') };
  let currentContext;
  const Excel = {
    run: async (boundContext, callback) => {
      if (!callback) { callback = boundContext; boundContext = context; }
      currentContext = boundContext;
      try { return await callback(boundContext); } finally { currentContext = undefined; }
    },
  };
  const Office = {
    context: { requirements: { isSetSupported(set, version) {
      assert.equal(set, 'ExcelApi');
      if (version === '1.18') return checkbox;
      if (version === '1.6') return dataBar;
      return true;
    } } },
  };
  const before = { Excel: globalThis.Excel, Office: globalThis.Office };
  Object.assign(globalThis, { Excel, Office });
  t.after(() => Object.assign(globalThis, before));
  return {
    log, cells,
    get active() { return active; },
    set active(value) { active = value; },
    get nextSheet() { return nextSheet; },
    rename(value) { sheet.name = value; },
    async change(address, value, extra = {}) {
      cells.set(address.split('!').at(-1).replaceAll('$', ''), [[value]]);
      await handler?.({ address, source: 'Local', changeType: 'RangeEdited', worksheetId: sheet.id, ...extra });
    },
  };
}

const op = (kind, id, row, args) => ({ kind, id, row, label: id, ...args });
const table = op('table', 'periods', 13, {
  headers: ['Period', 'Actual', 'Forecast'],
  rows: [['=Q1', 20, { formula: '=C15*(1+$C$7)' }], ['Q2', 40, { formula: '=C16*(1+$C$7)' }]],
});

test('Office.js recorder: compiled operations become native cells, validation, tables, and live charts', async t => {
  const r = recorder(t);
  const surface = new ExcelSurface();
  await surface.open('Budget');
  assert.equal(r.nextSheet, 1);
  assert.deepEqual(r.log.find(e => e[0] === 'add'), ['add', 'Budget (2)']);
  assert.deepEqual(r.cells.get('B2'), [['Budget']]);
  assert.match(r.cells.get('B3')[0][0], /edit/i);
  r.rename('User-renamed sheet');
  r.active = 'different-sheet';
  await surface.write(op('heading', 'heading', 5, { text: 'Assumptions' }));
  await surface.write(op('number', 'sales', 6, { value: 20, min: 0, max: 200, format: 'money' }));
  await surface.write(op('slider', 'growth', 7, { value: 0.25, min: 0, max: 1, step: 0.25, format: 'percent' }));
  await surface.write(op('dropdown', 'case', 8, { value: 'Base, case', options: ['Base, case', '=Other'] }));
  await surface.write(op('input', 'customer', 9, { value: ' \t=1+2' }));
  await surface.write(op('metric', 'total', 10, { formula: '=$C$6*(1+$C$7)', format: 'money' }));
  await surface.write(op('note', 'note', 11, { text: '+literal note' }));
  await surface.write(op('dropdown', 'region', 12, { value: 'East', options: ['East', 'West'] }));
  await surface.write(table);
  await surface.write(op('chart', 'trend', 17, { source: table, type: 'line' }));
  await surface.write(op('chart', 'columns', 32, { source: table, type: 'column' }));
  await surface.write(op('chart', 'bars', 47, { source: table, type: 'bar' }));
  await surface.finish();
  await surface.focus();
  assert.equal(r.active, 'generated-id');
  const has = (...entry) => assert.ok(r.log.some(e => JSON.stringify(e) === JSON.stringify(entry)), JSON.stringify(entry));
  has('values', 'B5', [['Assumptions']]);
  has('validation', 'C6', { decimal: { operator: 'Between', formula1: 0, formula2: 200 } });
  assert.match(r.log.find(e => e[0] === 'validation' && e[1] === 'C7')[2].custom.formula, /ISNUMBER\(C7\).*ROUND/);
  has('conditionalFormat', 'C7', 'DataBar');
  has('style', 'C7', 'dataBar.lowerBoundRule', { type: 'Number', formula: '0' });
  has('style', 'C7', 'dataBar.upperBoundRule', { type: 'Number', formula: '1' });
  has('style', 'C7', 'dataBar.showDataBarOnly', false);
  has('numberFormat', 'C7', [['0.0%']]);
  const list = r.log.find(e => e[0] === 'validation' && e[1] === 'C8')[2].list;
  assert.equal(list.inCellDropDown, true);
  assert.deepEqual(r.cells.get(list.source), [['Base, case'], ["'=Other"]]);
  const secondList = r.log.find(e => e[0] === 'validation' && e[1] === 'C12')[2].list;
  assert.notEqual(secondList.source, list.source);
  assert.deepEqual(r.cells.get(secondList.source), [['East'], ['West']]);
  has('values', 'C9', [["' \t=1+2"]]);
  has('formulas', 'C10', [['=$C$6*(1+$C$7)']]);
  has('values', 'B11', [["'+literal note"]]);
  has('values', 'B13', [['periods']]);
  has('table', 'B14:D16', true);
  assert.ok(r.log.some(e => e[0] === 'values' && JSON.stringify(e).includes("'=Q1")));
  has('formulas', 'D15', [['=C15*(1+$C$7)']]);
  has('chart', 'Line', 'B14:D16', 'Columns');
  has('chart', 'ColumnClustered', 'B14:D16', 'Columns');
  has('chart', 'BarClustered', 'B14:D16', 'Columns');
  has('categories', 'Actual', 'B15:B16');
  has('seriesValues', 'Actual', 'C15:C16');
  has('categories', 'Forecast', 'B15:B16');
  has('seriesValues', 'Forecast', 'D15:D16');
  has('position', 'B17', 'H30');
  has('position', 'B32', 'H45');
  has('position', 'B47', 'H60');
  assert.equal(r.log.some(e => e[0] === 'formulas' && e[1] === 'C9'), false);
});

for (const checkbox of [true, false]) {
  test(`Office.js recorder: ${checkbox ? 'checkbox' : 'Run dropdown'} resets editable values on local action only`, async t => {
    const r = recorder(t, { checkbox, dataBar: false });
    const surface = new ExcelSurface();
    assert.equal(await surface.open('=Risk / report'), 'generated-id');
    assert.equal(surface.sheetId, 'generated-id');
    await assert.rejects(surface.open('Do not reuse'));
    assert.equal(r.nextSheet, 1);
    assert.deepEqual(r.cells.get('B2'), [["'=Risk / report"]]);
    await surface.write(op('slider', 'growth', 5, { value: 0.25, min: 0, max: 1, step: 0.25, format: 'percent' }));
    await surface.write(op('input', 'customer', 6, { value: '001' }));
    await surface.write(op('metric', 'total', 7, { formula: '=C5*2', format: 'number' }));
    await surface.write(op('action', 'reset', 8, { action: 'reset' }));
    await surface.finish();
    await surface.finish();
    assert.equal(r.log.some(e => e[0] === 'conditionalFormat'), false);
    if (checkbox) assert.deepEqual(r.log.find(e => e[0] === 'control'), ['control', 'C8', { type: 'Checkbox' }]);
    else assert.deepEqual(r.log.find(e => e[0] === 'validation' && e[1] === 'C8')[2], { list: { inCellDropDown: true, source: 'Run' } });
    const idle = checkbox ? false : '';
    const trigger = checkbox ? true : 'Run';
    const seen = [];
    const unwatch = surface.watch(change => seen.push(change));
    await r.change('C6', 'sheet edit');
    await r.change('C5', 0.5);
    assert.deepEqual(seen, [{ id: 'customer', value: 'sheet edit' }, { id: 'growth', value: 0.5 }]);
    unwatch();
    await surface.set('growth', 0.75);
    await surface.set('customer', '@literal');
    assert.deepEqual(r.cells.get('C6'), [["'@literal"]]);
    await assert.rejects(surface.set('growth', 0.1));
    await assert.rejects(surface.set('total', 30));
    await r.change('C8', trigger, { source: 'Remote' });
    await r.change('C8', trigger, { worksheetId: 'unrelated' });
    await r.change('C8', trigger, { triggerSource: 'ThisLocalAddin' });
    await r.change('C8', trigger, { changeType: 'CellDeleted' });
    await r.change('B8:C8', trigger);
    assert.deepEqual(r.cells.get('C5'), [[0.75]]);
    await r.change("'Renamed! tab'!$C$8", trigger);
    assert.deepEqual(r.cells.get('C5'), [[0.25]]);
    assert.deepEqual(r.cells.get('C6'), [['001']]);
    assert.deepEqual(r.cells.get('C8'), [[idle]]);
    assert.equal(r.log.filter(e => e[0] === 'formulas' && e[1] === 'C7').length, 1);
    await surface.set('growth', 1);
    await surface.reset();
    assert.deepEqual(r.cells.get('C5'), [[0.25]]);
    await surface.close();
    assert.deepEqual(r.log.filter(e => e[0] === 'remove'), [['remove']]);
    await r.change('C8', trigger);
    assert.deepEqual(r.cells.get('C8'), [[trigger]]);
  });
}
