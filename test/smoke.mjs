// Headless end-to-end smoke test: boot the inlined wasm, run the full
// DOM -> payload -> xlsx pipeline via jsdom, and validate the output zip.
//
// Run: node test/smoke.mjs   (requires `npm install jsdom`)

import { JSDOM } from 'jsdom';
import { writeFileSync } from 'node:fs';
import { execSync } from 'node:child_process';

const html = `<!doctype html><html><head><style>
  .good { background: rgb(217,234,211); }
  thead th { background: rgb(43,87,151); color: rgb(255,255,255); }
</style></head><body>
<table id="sales" data-sheet-name="Sales">
  <colgroup><col data-width="22"><col data-width="14" data-number-format="#,##0"></colgroup>
  <thead>
    <tr><th>Region</th><th colspan="2">Performance</th></tr>
    <tr><th>Name</th><th>Units</th><th>Revenue</th></tr>
  </thead>
  <tbody>
    <tr>
      <td>North</td><td class="num">1200</td><td class="good">48250.5</td>
    </tr>
    <tr>
      <td>South</td><td>860</td>
      <td>
        <table id="inner" data-sheet-name="South detail">
          <thead><tr><th>Rep</th><th>Deals</th></tr></thead>
          <tbody><tr><td>Ana</td><td>7</td></tr></tbody>
        </table>
      </td>
    </tr>
    <tr><td>Total</td><td>2060</td><td data-formula="SUM(C3:C4)"></td></tr>
  </tbody>
</table>
<table id="people" data-sheet-name="People">
  <thead><tr><th>Name</th><th>Active</th></tr></thead>
  <tbody><tr><td>Alice</td><td data-type="bool">true</td></tr></tbody>
</table>
</body></html>`;

const dom = new JSDOM(html, { pretendToBeVisual: true });
// Expose the browser globals extract.js/tabxel.js expect.
globalThis.window = dom.window;
globalThis.document = dom.window.document;
globalThis.getComputedStyle = dom.window.getComputedStyle.bind(dom.window);
globalThis.Blob = dom.window.Blob;
globalThis.Node = dom.window.Node;
if (!globalThis.atob) globalThis.atob = (b) => Buffer.from(b, 'base64').toString('binary');

// Entry module under test: defaults to the full build; pass a path to test another
// (e.g. `node test/smoke.mjs dist/tabxel.min.js`). Only the file name is used.
const entryArg = process.argv[2] || 'dist/tabxel.js';
const entryFile = entryArg.split('/').pop();
const entryUrl = new URL(`../dist/${entryFile}`, import.meta.url);
console.log(`\n[smoke] testing dist/${entryFile}`);
const { Tabxel } = await import(entryUrl);

const tx = new Tabxel();
tx.addTable(document.getElementById('sales'));
tx.addTable(document.getElementById('people'));

const bytes = await tx.toUint8Array();

function assert(cond, msg) {
  if (!cond) {
    console.error('FAIL:', msg);
    process.exit(1);
  }
  console.log('ok  -', msg);
}

assert(bytes instanceof Uint8Array, 'generate returns a Uint8Array');
assert(bytes.length > 1000, `output is non-trivial (${bytes.length} bytes)`);
assert(bytes[0] === 0x50 && bytes[1] === 0x4b, 'output has the zip (PK) magic');

const out = '/tmp/tabxel-smoke.xlsx';
writeFileSync(out, bytes);

const list = execSync(`unzip -l ${out}`).toString();
for (const entry of [
  'xl/workbook.xml',
  'xl/worksheets/sheet1.xml',
  'xl/worksheets/sheet2.xml',
  'xl/worksheets/sheet3.xml', // Sales, South detail (nested), People
]) {
  assert(list.includes(entry), `archive contains ${entry}`);
}

// Spot-check sheet contents.
const wb = execSync(`unzip -p ${out} xl/workbook.xml`).toString();
for (const name of ['Sales', 'South detail', 'People']) {
  assert(wb.includes(name), `workbook declares sheet "${name}"`);
}

const sheet1 = execSync(`unzip -p ${out} xl/worksheets/sheet1.xml`).toString();
assert(/mergeCell[^>]*ref="B1:C1"/.test(sheet1), 'colspan header merged as B1:C1');
assert(sheet1.includes('autoFilter'), 'autofilter present on Sales');
assert(sheet1.includes('hyperlink') || /r:id/.test(sheet1), 'nested-table hyperlink present');

// --- Spilling mode -----------------------------------------------------------
// A 70,000-char cell needs 3 chunks (32767 + 32767 + 4466), so column B expands
// into B:D and the original column C ("After") shifts over to E.
const LONG = 'x'.repeat(70000);
const spillDoc = document.createElement('div');
spillDoc.innerHTML = `<table id="spill">
  <thead><tr><th>Id</th><th>Body</th><th>After</th></tr></thead>
  <tbody>
    <tr><td>1</td><td>${LONG}</td><td>kept</td></tr>
    <tr><td>2</td><td>short</td><td>also kept</td></tr>
  </tbody>
</table>`;
document.body.appendChild(spillDoc);
const spillTable = document.getElementById('spill');

// Without spill mode an over-long cell is rejected by the core.
let rejected = false;
try {
  await Tabxel.fromTable(spillTable).toUint8Array();
} catch {
  rejected = true;
}
assert(rejected, 'over-long cell fails without spill mode');

const spillBytes = await Tabxel.fromTable(spillTable, { spill: true }).toUint8Array();
const spillOut = '/tmp/tabxel-smoke-spill.xlsx';
writeFileSync(spillOut, spillBytes);
const spillSheet = execSync(`unzip -p ${spillOut} xl/worksheets/sheet1.xml`).toString();
const spillStrings = execSync(`unzip -p ${spillOut} xl/sharedStrings.xml`, {
  maxBuffer: 1 << 24,
}).toString();
const shared = [...spillStrings.matchAll(/<t[^>]*>([^<]*)<\/t>/g)].map((m) => m[1]);
const cellStr = (ref) => {
  const m = spillSheet.match(new RegExp(`<c r="${ref}"[^>]*t="s"[^>]*><v>(\\d+)</v>`));
  return m ? shared[Number(m[1])] : undefined;
};
assert(cellStr('B2')?.length === 32767, 'spill chunk 1 in B2 is 32767 chars');
assert(cellStr('C2')?.length === 32767, 'spill chunk 2 in C2 is 32767 chars');
assert(cellStr('D2')?.length === 70000 - 2 * 32767, 'spill remainder in D2');
assert(cellStr('E2') === 'kept', 'next column shifted from C to E');
assert(cellStr('B3') === 'short' && cellStr('E3') === 'also kept', 'other rows shift too');
assert(cellStr('E1') === 'After', 'header shifted to E1');
assert(/mergeCell[^>]*ref="B1:D1"/.test(spillSheet), 'spilled column header merged B1:D1');
assert(/autoFilter[^>]*ref="A1:E3"/.test(spillSheet), 'autofilter widened to A1:E3');

console.log('\nALL SMOKE CHECKS PASSED ->', out);
