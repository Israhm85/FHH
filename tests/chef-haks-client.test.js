const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

class Element {
  constructor() {
    this.children = [];
    this.listeners = {};
    this.value = '';
    this.classList = { add() {}, remove() {} };
  }
  set innerHTML(value) { this.html = value; this.children = []; }
  get innerHTML() { return this.html; }
  appendChild(child) { this.children.push(child); return child; }
  addEventListener(name, callback) { this.listeners[name] = callback; }
  fire(name) { this.listeners[name]({ preventDefault() {} }); }
  scrollIntoView() {}
}

function setup() {
  const elements = {};
  const el = id => elements[id] ||= new Element();
  const context = {
    document: { getElementById: el, createElement: () => new Element() },
    window: {},
    escapeHtml: value => value
  };
  const source = fs.readFileSync(path.join(__dirname, '..', 'ChefHaksApp.html'), 'utf8');
  vm.runInNewContext(source.replace(/<\/?script>/gi, ''), context);
  el('ch-destination').value = 'MIRA LOMA, CA';
  return el;
}

for (const product of [
  { option: 'ORGANIC RAINBOW CARROTS W/MAPLE DIJON GLAZE 18/31 oz', item: '1486657', capacity: 20, lines: 'ORGANIC RAINBOW<br>CARROTS W/MAPLE<br>DIJON GLAZE' },
  { option: 'KOREAN STYLE CHICKEN POWER BOWLS 12/3-12 oz', item: '2113283', capacity: 15, lines: 'KOREAN STYLE CHICKEN<br>POWER BOWLS' }
]) {
  test(`${product.option} generates placards with the correct pallet count`, () => {
    const el = setup();
    const option = el('ch-productSelect').children.find(child => child.textContent === product.option);
    assert.ok(option);
    el('ch-productSelect').value = option.value;
    el('ch-totalCases').value = String(product.capacity);
    el('chPlacardForm').fire('submit');
    assert.equal(el('ch-printArea').children.length, 1);
    const card = el('ch-printArea').children[0].innerHTML;
    assert.ok(card.includes('ITEM# ' + product.item));
    assert.ok(card.includes(product.lines));
    assert.ok(card.includes('(1) OF (1)'));
    el('ch-totalCases').value = String(product.capacity + 1);
    el('chPlacardForm').fire('submit');
    assert.equal(el('ch-printArea').children.length, 2);
    assert.ok(el('ch-printArea').children[1].innerHTML.includes('(2) OF (2)'));
  });
}
