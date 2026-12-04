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

test('IDs print card shows one product heading and updates the product value', () => {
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
  assert.equal(product.children[0].textContent, 'tomatillo');
  assert.equal(roots.idsHeroField.children[0].children[0].textContent, 'Product / Producto');
  assert.equal(details.children.length, 8);
  const qty = details.children[6];
  const allergen = details.children[7];
  assert.equal(qty.children[0].textContent, 'Qty');
  assert.equal(allergen.children[0].textContent, 'Alérgeno / Allergen');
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

  const input = document.getElementById('idsProduct');
  input.value = 'red bell pepper';
  input.fire('input');
  assert.equal(product.children[0].textContent, 'red bell pepper');
});
