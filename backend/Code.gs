/**
 * REI PET HOME — versão individual inicial.
 * Acesso protegido pela implantação do Apps Script: execute como proprietário
 * e permita acesso somente à sua conta Google.
 * Não execute initializeReiPet novamente: as 12 abas já existem.
 */
const REI_PET_SHEETS = {
  Products: ['id','name','unit','active','minimum_stock','sale_price','created_at','updated_at'],
  StockLots: ['id','product_id','purchase_id','quantity_initial','quantity_remaining','unit_cost','received_at','created_at'],
  Sales: ['id','occurred_at','operator_email','payment_method','gross_total','discount_total','net_total','status','offline_id','created_at'],
  SaleItems: ['id','sale_id','product_id','product_name_snapshot','quantity','unit','unit_price','line_total','cost_total'],
  Expenses: ['id','occurred_at','operator_email','description','category','payment_method','amount','status','created_at'],
  Purchases: ['id','supplier','invoice_number','purchased_at','due_date','payment_status','subtotal','freight','discount','total','created_by','created_at'],
  PurchaseItems: ['id','purchase_id','product_id','product_name_snapshot','quantity','unit','unit_cost','line_total'],
  CashSessions: ['id','opened_at','opened_by','opening_amount','closed_at','closed_by','expected_amount','counted_amount','difference','status'],
  CashMovements: ['id','cash_session_id','occurred_at','type','description','payment_method','amount','reference_id','operator_email'],
  Users: ['email','display_name','role','active','created_at','updated_at'],
  AuditLog: ['id','occurred_at','actor_email','action','entity_type','entity_id','details_json'],
  Settings: ['key','value','updated_at']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('REI PET HOME')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getReiPetDatabaseInfo() {
  const id = PropertiesService.getScriptProperties().getProperty('REI_PET_SPREADSHEET_ID');
  if (!id) throw new Error('Banco ainda não inicializado.');
  const ss = SpreadsheetApp.openById(id);
  return {name:ss.getName(), url:ss.getUrl(), sheets:ss.getSheets().map(s=>s.getName())};
}

function reiPetListProducts() {
  const ss = reiPetOpenDatabase_();
  const sh = ss.getSheetByName('Products');
  const values = sh.getDataRange().getValues();
  const lots = ss.getSheetByName('StockLots').getDataRange().getValues();
  const stockByProduct = {};
  lots.slice(1).forEach(row => {
    const pid = String(row[1] || '');
    if (pid) stockByProduct[pid] = (stockByProduct[pid] || 0) + (Number(row[4]) || 0);
  });
  if (values.length < 2) return [];
  return values.slice(1).filter(row => row[0] && row[3] !== false)
    .map(row => ({
      id:String(row[0]), name:String(row[1]), unit:String(row[2]),
      active:row[3] !== false, minimum_stock:Number(row[4]) || 0,
      sale_price:Number(row[5]) || 0, stock:stockByProduct[String(row[0])] || 0
    }));
}

function reiPetCreateProduct(product) {
  if (!product || !String(product.name || '').trim()) throw new Error('Informe o nome do produto.');
  const unit = String(product.unit || 'un').toLowerCase();
  if (!['un','kg','saco'].includes(unit)) throw new Error('Unidade inválida.');
  const stock = Number(product.stock || 0);
  const minimumStock = Number(product.minimum_stock || 0);
  const salePrice = Number(product.sale_price || 0);
  if (![stock, minimumStock, salePrice].every(Number.isFinite) || stock < 0 || minimumStock < 0 || salePrice < 0) {
    throw new Error('Estoque e preço devem ser números iguais ou maiores que zero.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = reiPetOpenDatabase_();
    const products = ss.getSheetByName('Products');
    const now = new Date();
    const id = Utilities.getUuid();
    products.appendRow([id, String(product.name).trim(), unit, true, minimumStock, salePrice, now, now]);
    if (stock > 0) {
      ss.getSheetByName('StockLots').appendRow([Utilities.getUuid(), id, '', stock, stock, 0, now, now]);
    }
    reiPetAudit_('CREATE', 'Product', id, {name:String(product.name).trim(), unit, stock, sale_price:salePrice});
    return {id, name:String(product.name).trim(), unit, stock, sale_price:salePrice};
  } finally {
    lock.releaseLock();
  }
}

function reiPetTestConnection() {
  const info = getReiPetDatabaseInfo();
  return {ok:true, database:info.name, sheetCount:info.sheets.length, sheets:info.sheets};
}

function reiPetOpenDatabase_() {
  const id = PropertiesService.getScriptProperties().getProperty('REI_PET_SPREADSHEET_ID');
  if (!id) throw new Error('Banco não inicializado. Entre em contato com o administrador.');
  return SpreadsheetApp.openById(id);
}

function reiPetAudit_(action, entityType, entityId, details) {
  const sh = reiPetOpenDatabase_().getSheetByName('AuditLog');
  const email = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || 'proprietario';
  sh.appendRow([Utilities.getUuid(), new Date(), email, action, entityType, entityId, JSON.stringify(details || {})]);
}
