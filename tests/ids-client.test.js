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
  set textContent(value) { this._text = value; this.children = []; }
  get textContent() { return this._text; }
  setAttribute(name, value) { this[name] = value; }
  addEventListener(name, callback) { (this.listeners[name] ||= []).push(callback); }
  setCustomValidity() {}
  fire(name) { (this.listeners[name] || []).forEach(callback => callback({ preventDefault() {} })); }
  dispatchEvent(event) { this.fire(event.type); }
}

function setup() {
  const roots = Object.fromEntries(
    ['idsHeroField', 'idsDetailsFields', 'idsPrintArea', 'idsForm', 'idsBtnPrint', 'idsAllergen', 'idsNewProduct', 'idsSaveProduct', 'idsProductStatus']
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
  const requests = [];
  const google = { script: { run: {
    withSuccessHandler(success) {
      return { withFailureHandler(failure) {
        return {
          getIdsProducts() { requests.push({ success, failure }); },
          saveIdsProduct(name) { requests.push({ name, success, failure }); }
        };
      } };
    }
  } } };
  const source = fs.readFileSync(path.join(__dirname, '..', 'IdsApp.html'), 'utf8');
  vm.runInNewContext(source.replace(/<\/?script>/gi, ''), {
    document, window: {}, google, Event: class { constructor(type) { this.type = type; } }
  });
  return { roots, document, requests };
}

test('IDs print card shows one product heading and updates the product value', () => {
  const { roots, document } = setup();

  const [header, product, details] = roots.idsPrintArea.children[0].children;
  assert.equal(header.children[0].textContent, 'PRODUCT / PRODUCTO');
  assert.equal(header.children[1].textContent, 'WIP');
  assert.equal(product.children.length, 1);
  assert.equal(product.children[0].textContent, 'TOMATILLO');
  assert.equal(roots.idsHeroField.children[0].children[0].textContent, 'Product / Producto');
  assert.equal(details.children.length, 8);
  const qty = details.children[6];
  const allergen = details.children[7];
  assert.equal(qty.children[0].textContent, 'Qty');
  assert.equal(allergen.textContent, 'ALÉRGENO');
  assert.equal(allergen.hidden, true);
  assert.match(qty.className, /ids-print-card__cell--last-column/);

  roots.idsAllergen.checked = true;
  roots.idsAllergen.fire('change');
  assert.equal(allergen.hidden, false);
  assert.doesNotMatch(qty.className, /ids-print-card__cell--last-column/);

  roots.idsAllergen.checked = false;
  roots.idsAllergen.fire('change');
  assert.equal(allergen.hidden, true);
  assert.match(qty.className, /ids-print-card__cell--last-column/);

  const input = document.getElementById('idsProduct');
  input.value = 'RED BELL PEPPER';
  input.fire('change');
  assert.equal(product.children[0].textContent, 'RED BELL PEPPER');
});

test('shared products are selectable, can be saved, and errors are reported', () => {
  const { roots, document, requests } = setup();
  const select = document.getElementById('idsProduct');
  assert.equal(select.tagName, 'SELECT');
  assert.equal(roots.idsSaveProduct.disabled, true);
  requests[0].success(['TOMATILLO', 'PEPPER PASILLA']);
  assert.equal(select.children[1].value, 'PEPPER PASILLA');
  select.value = 'PEPPER PASILLA';
  select.fire('change');
  assert.equal(document.getElementById('idsProductDisplay').textContent, 'PEPPER PASILLA');
  roots.idsNewProduct.value = 'new item';
  roots.idsSaveProduct.fire('click');
  assert.equal(requests[1].name, 'new item');
  requests[1].success({ name: 'NEW ITEM', products: ['TOMATILLO', 'PEPPER PASILLA', 'NEW ITEM'] });
  assert.equal(select.value, 'NEW ITEM');
  assert.equal(document.getElementById('idsProductDisplay').textContent, 'NEW ITEM');
  assert.equal(roots.idsNewProduct.value, '');
  assert.match(roots.idsProductStatus.textContent, /guardado/);
  roots.idsNewProduct.value = 'another';
  roots.idsSaveProduct.fire('click');
  requests[2].failure({ message: 'Sin acceso' });
  assert.match(roots.idsProductStatus.textContent, /Sin acceso/);
  assert.equal(roots.idsSaveProduct.disabled, false);
});
