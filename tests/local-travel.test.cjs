const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const html = fs.readFileSync(path.join(__dirname, '../tools/local-travel.html'), 'utf8');
const elements = new Map();
const context = vm.createContext({
  Date, Uint8Array, ArrayBuffer, DataView, Buffer, TextEncoder, TextDecoder,
  setTimeout, clearTimeout, setImmediate, clearImmediate, console, Blob,
  document: {getElementById(id) {
    if (!elements.has(id)) elements.set(id,{innerHTML:'',style:{}});
    return elements.get(id);
  }}
});
context.window = context;
context.self = context;
for (const match of html.matchAll(/<script>([\s\S]*?)<\/script>/g))
  vm.runInContext(match[1], context);
const cases = fs.readFileSync(path.join(__dirname,'local-travel-cases.js'),'utf8');
const test = require('node:test');
const assert = require('node:assert/strict');
test('관내출장여비 XLSX 생성 및 검산', async t => {
  const results = await vm.runInContext('('+cases+')()', context);
  for (const result of results) {
    await t.test(result.name, () => assert.ok(result.pass, result.error));
  }
});
