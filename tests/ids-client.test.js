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
    this.style = {};
    this.classList = {
      toggle: (name, enabled) => {
        const classes = new Set((this.className || '').split(' ').filter(Boolean));
        if (enabled) classes.add(name);
        else classes.delete(name);
        this.className = [...classes].join(' ');
      }
    };
  }
  appendChild(child) { this.children.push(child); child.parentNode = this; return child; }
  setAttribute(name, value) { this[name] = value; }
  removeAttribute(name) { delete this[name]; }
  addEventListener(name, callback) { (this.listeners[name] ||= []).push(callback); }
  setCustomValidity(message) { this.customValidity = message; }
  select() { this.selectedAll = true; }
  dispatchEvent(event) { this.fire(event.type, event); return true; }
  fire(name, event = {}) {
    (this.listeners[name] || []).forEach(callback => callback({ preventDefault() {}, ...event }));
  }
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
  const windowListeners = {};
  vm.runInNewContext(source.replace(/<\/?script>/gi, ''), {
    document,
    window: {
      setTimeout: callback => callback(),
      addEventListener: (name, callback) => { windowListeners[name] = callback; },
      matchMedia: () => ({ addEventListener: (name, callback) => { windowListeners.printMedia = callback; } }),
      getComputedStyle: () => ({ paddingTop: '0', paddingBottom: '0', paddingLeft: '0', paddingRight: '0' })
    },
    Event: class {
      constructor(type) { this.type = type; }
    }
  });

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

  const productInput = document.getElementById('idsProduct');
  assert.equal(productInput.tagName, 'INPUT');
  const productList = document.getElementById('idsProductListbox');
  assert.equal(productList.children.length, 83);
  assert.equal(productList.hidden, true);
  const vendorInput = document.getElementById('idsVendor');
  assert.equal(vendorInput.value, 'SEENERGY FOODS');
  assert.equal(vendorInput.children.length, 0);
  const vendorList = roots.idsDetailsFields.children
    .find(field => field.children[0].textContent === 'Vendor')
    .children[2];
  assert.ok(vendorList.children.some(option => option.value === 'PERDUE'));

  productInput.fire('focus');
  assert.equal(productInput.selectedAll, true);
  assert.equal(productList.hidden, false);
  productInput.value = 'chicken breast';
  productInput.fire('input');
  const matchingProducts = productList.children.filter(option => !option.hidden);
  assert.ok(matchingProducts.length > 1);
  assert.ok(matchingProducts.every(option => option.textContent.toLowerCase().includes('chicken breast')));
  productInput.value = 'rice';
  productInput.fire('input');
  assert.deepEqual(
    productList.children.filter(option => !option.hidden).map(option => option.textContent),
    ['IQF COOKED WHITE RICE (U.S.D.A.)']
  );
  let prevented = false;
  productInput.fire('keydown', {
    key: 'Enter',
    preventDefault() { prevented = true; }
  });
  assert.equal(prevented, true);
  assert.equal(productInput.value, 'IQF COOKED WHITE RICE (U.S.D.A.)');
  assert.equal(productList.hidden, true);
  assert.equal(product.children[0].textContent, 'IQF COOKED WHITE RICE (U.S.D.A.)');
  assert.equal(vendorInput.value, 'SEENERGY FOODS');

  productInput.value = 'ROASTED GREEN VEGETABLES - TJ';
  productInput.fire('input');
  productInput.fire('change');
  assert.equal(product.children[0].textContent, 'ROASTED GREEN VEGETABLES - TJ');
  assert.equal(vendorInput.value, '');
  assert.equal(productInput.customValidity, '');
  productInput.value = 'not a product';
  productInput.fire('input');
  assert.notEqual(productInput.customValidity, '');
  vendorInput.value = 'New vendor';
  assert.equal(vendorInput.value, 'New vendor');

  const supervisorSelect = document.getElementById('idsSupervisor');
  assert.deepEqual(
    supervisorSelect.children.map(option => option.value),
    ['FREDDY GUERRERO', 'William']
  );
  assert.equal(details.children[1].children[1].textContent, 'FREDDY GUERRERO');
  const qaSelect = document.getElementById('idsQa');
  assert.deepEqual(
    qaSelect.children.map(option => option.value),
    ['Silvia', 'Rosibel', 'Amilkar', 'Ceci', 'Marjorie']
  );

  product.clientWidth = 300;
  product.clientHeight = 120;
  const productDisplay = product.children[0];
  Object.defineProperties(productDisplay, {
    scrollWidth: { get: () => Number.parseInt(productDisplay.style.fontSize, 10) * 3 },
    scrollHeight: { get: () => Number.parseInt(productDisplay.style.fontSize, 10) * 2 }
  });
  const vendorDisplay = details.children[3].children[1];
  vendorDisplay.clientWidth = 100;
  Object.defineProperty(vendorDisplay, 'scrollWidth', {
    get: () => Math.max(100, Number.parseInt(vendorDisplay.style.fontSize, 10) * 5)
  });
  windowListeners.printMedia({ matches: true });
  assert.equal(productDisplay.style.fontSize, '60px');
  assert.equal(vendorDisplay.style.fontSize, '20px');
  windowListeners.afterprint();
  assert.equal(productDisplay.style.fontSize, '');
  assert.equal(vendorDisplay.style.fontSize, '');
});
