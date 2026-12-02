const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function setup() {
  const properties = {};
  let releases = 0;
  const context = vm.createContext({
    PropertiesService: { getScriptProperties: () => ({
      getProperty: key => properties[key] || null,
      setProperty: (key, value) => { properties[key] = value; }
    }) },
    LockService: { getScriptLock: () => ({
      waitLock() {},
      releaseLock() { releases++; }
    }) }
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8'), context);
  return { context, properties, releases: () => releases };
}

test('shared products include requested options and persist without duplicates', () => {
  const { context, properties, releases } = setup();
  assert.deepEqual(Array.from(context.getIdsProducts()), [
    'TOMATILLO', 'PEPPER PASILLA', 'PASILLA CORTADO', 'RED BELL PEPPER',
    'RED BELL PEPPER CORTADO', 'ROASTED GREEN VEGETABLES-TJ',
    'BRUSSEL SPROUTS FANCY', 'BRUSSEL SPROUT PARA CORTAR'
  ]);
  assert.equal(context.saveIdsProduct('  nuevo   producto  ').name, 'NUEVO PRODUCTO');
  context.saveIdsProduct('Nuevo Producto');
  context.saveIdsProduct('tomatillo');
  assert.deepEqual(JSON.parse(properties.IDS_CUSTOM_PRODUCTS), ['NUEVO PRODUCTO']);
  assert.equal(context.getIdsProducts().at(-1), 'NUEVO PRODUCTO');
  assert.equal(releases(), 3);
});

test('invalid input and corrupted saved catalog are reported', () => {
  const { context, properties, releases } = setup();
  assert.throws(() => context.saveIdsProduct('  '), /1 y 80/);
  assert.throws(() => context.saveIdsProduct('x'.repeat(81)), /1 y 80/);
  properties.IDS_CUSTOM_PRODUCTS = '{}';
  assert.throws(() => context.saveIdsProduct('otro'), /formato válido/);
  assert.equal(releases(), 1);
});
