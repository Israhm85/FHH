function doGet(e) {
  return HtmlService.createTemplateFromFile('placard')
    .evaluate()
    .setTitle('FHH Placard Generator');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

var IDS_DEFAULT_PRODUCTS = [
  'TOMATILLO',
  'PEPPER PASILLA',
  'PASILLA CORTADO',
  'RED BELL PEPPER',
  'RED BELL PEPPER CORTADO',
  'ROASTED GREEN VEGETABLES-TJ',
  'BRUSSEL SPROUTS FANCY',
  'BRUSSEL SPROUT PARA CORTAR'
];

function getIdsProducts() {
  var raw = PropertiesService.getScriptProperties().getProperty('IDS_CUSTOM_PRODUCTS');
  var custom = raw ? JSON.parse(raw) : [];
  if (!Array.isArray(custom) || custom.some(function (name) { return typeof name !== 'string'; })) {
    throw new Error('El catálogo de productos IDs no tiene un formato válido.');
  }
  return IDS_DEFAULT_PRODUCTS.concat(custom);
}

function saveIdsProduct(name) {
  if (typeof name !== 'string') {
    throw new Error('Ingresa un nombre de producto válido.');
  }
  name = name.trim().replace(/\s+/g, ' ').toUpperCase();
  if (!name || name.length > 80 || /[\u0000-\u001f\u007f]/.test(name)) {
    throw new Error('El nombre del producto debe tener entre 1 y 80 caracteres.');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var products = getIdsProducts();
    if (!products.some(function (product) { return product.toUpperCase() === name; })) {
      var custom = products.slice(IDS_DEFAULT_PRODUCTS.length);
      custom.push(name);
      PropertiesService.getScriptProperties().setProperty('IDS_CUSTOM_PRODUCTS', JSON.stringify(custom));
    }
    return { name: name, products: getIdsProducts() };
  } finally {
    lock.releaseLock();
  }
}

function getEastCoastCatalogJson_() {
  var products;
  try {
    products = getEastCoastProducts_();
  } catch (err) {
    // Invalid EAST_COAST_PRODUCTS must not break the Manual form; the error is
    // still reported when sheet orders are loaded.
    products = getEastCoastProducts_(true);
  }
  return JSON.stringify(products).replace(/</g, '\\u003c');
}
