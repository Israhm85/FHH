const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

class Element {
  constructor(tagName = 'div') {
    this.tagName = tagName.toUpperCase();
    this.children = [];
    this.listeners = {};
    this.validity = { valid: true };
    this.value = '';
    this.classList = {
      toggle: (name, enabled) => {
        const classes = new Set((this.className || '').split(' ').filter(Boolean));
        if (enabled) classes.add(name);
        else classes.delete(name);
        this.className = [...classes].join(' ');
      }
    };
  }
  appendChild(child) { this.children.push(child); return child; }
  setAttribute(name, value) { this[name] = value; }
  addEventListener(name, callback) { (this.listeners[name] ||= []).push(callback); }
  setCustomValidity() {}
  fire(name) { (this.listeners[name] || []).forEach(callback => callback({ preventDefault() {} })); }
}

test('IDs form renders the requested options and updates the print card', () => {
  const roots = Object.fromEntries(
    ['idsHeroField', 'idsDetailsFields', 'idsPrintArea', 'idsForm', 'idsBtnPrint']
      .map(id => [id, Object.assign(new Element(), { id })])
  );
  function findById(id, element) {
    if (element.id === id) return element;
    for (const child of element.children) {
      const match = findById(id, child);
      if (match) return match;
    }
  }
  const document = {
    createElement: tag => new Element(tag),
    getElementById: id => Object.values(roots).map(root => findById(id, root)).find(Boolean)
  };
  const source = fs.readFileSync(path.join(__dirname, '..', 'IdsApp.html'), 'utf8');
  vm.runInNewContext(source.replace(/<\/?script>/gi, ''), { document, window: {} });

  const [header, product, details] = roots.idsPrintArea.children[0].children;
  assert.equal(header.children[0].textContent, 'PRODUCT / PRODUCTO');
  assert.equal(header.children[1].textContent, 'WIP');
  assert.equal(product.children.length, 1);
  assert.equal(product.children[0].textContent, 'IQF COOKED WHITE RICE (U.S.D.A.)');
  assert.equal(roots.idsHeroField.children[0].children[0].textContent, 'Product / Producto');
  assert.equal(details.children.length, 8);
  const qty = details.children[6];
  const allergen = details.children[7];
  assert.equal(qty.children[0].textContent, 'Qty');
  assert.equal(allergen.children[0].textContent, 'Allergen');
  assert.equal(allergen.children[1].textContent, '\u00a0');
  assert.doesNotMatch(qty.className, /ids-print-card__cell--last-column/);
  assert.match(allergen.className, /ids-print-card__cell--last-column/);
  assert.match(allergen.className, /ids-print-card__cell--last-row/);

  const allergenInput = document.getElementById('idsAllergen');
  assert.equal(allergenInput.required, undefined);
  allergenInput.value = 'Milk / Leche';
  allergenInput.fire('input');
  assert.equal(allergen.children[1].textContent, 'Milk / Leche');
  allergenInput.value = '';
  allergenInput.fire('change');
  assert.equal(allergen.children[1].textContent, '\u00a0');

  const productSelect = document.getElementById('idsProduct');
  assert.equal(productSelect.tagName, 'SELECT');
  assert.equal(productSelect.children.length, 83);
  assert.deepEqual(
    productSelect.children.slice(0, 3).map(option => option.value),
    [
      'IQF COOKED WHITE RICE (U.S.D.A.)',
      'IQF COOKED BLACK BEANS (U.S.D.A.)',
      'YELLOW CORN PUREE'
    ]
  );
  const vendorInput = document.getElementById('idsVendor');
  assert.equal(vendorInput.value, 'SEENERGY FOODS');
  assert.equal(vendorInput.children.length, 0);
  const vendorList = roots.idsDetailsFields.children
    .find(field => field.children[0].textContent === 'Vendor')
    .children[2];
  assert.ok(vendorList.children.some(option => option.value === 'PERDUE'));

  productSelect.value = 'IQF COOKED BLACK BEANS (U.S.D.A.)';
  productSelect.fire('change');
  assert.equal(product.children[0].textContent, 'IQF COOKED BLACK BEANS (U.S.D.A.)');
  assert.equal(vendorInput.value, 'SEENERGY FOODS');
  productSelect.value = 'ROASTED GREEN VEGETABLES - TJ';
  productSelect.fire('change');
  assert.equal(vendorInput.value, '');
  vendorInput.value = 'New vendor';
  assert.equal(vendorInput.value, 'New vendor');

  const supervisorSelect = document.getElementById('idsSupervisor');
  assert.deepEqual(
    supervisorSelect.children.map(option => option.value),
    ['Freddy', 'William']
  );
  const qaSelect = document.getElementById('idsQa');
  assert.deepEqual(
    qaSelect.children.map(option => option.value),
    ['Silvia', 'Rosibel', 'Amilkar', 'Ceci', 'Marjorie']
  );
});
