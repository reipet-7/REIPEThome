/**
 * REI PET HOME — banco de dados e serviços internos.
 * Não publique como aplicativo da Web nesta etapa.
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

function initializeReiPet() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('REI_PET_SPREADSHEET_ID');
  let ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('REI PET HOME — Banco de Dados');
  if (!id) {
    id = ss.getId();
    props.setProperty('REI_PET_SPREADSHEET_ID', id);
  }
  Object.keys(REI_PET_SHEETS).forEach(function(name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = REI_PET_SHEETS[name];
    if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#183b32').setFontColor('#ffffff');
    sh.autoResizeColumns(1, headers.length);
  });
  const email = Session.getEffectiveUser().getEmail();
  if (email) {
    const users = ss.getSheetByName('Users');
    const rows = users.getDataRange().getValues();
    if (!rows.slice(1).some(function(r) { return String(r[0]).toLowerCase() === email.toLowerCase(); })) {
      users.appendRow([email, 'Administrador REI PET', 'owner', true, new Date(), new Date()]);
    }
    props.setProperty('REI_PET_ADMIN_EMAIL', email);
  }
  const settings = ss.getSheetByName('Settings');
  if (settings.getLastRow() < 2) {
    settings.appendRow(['database_version', '1', new Date()]);
    settings.appendRow(['timezone', 'America/Recife', new Date()]);
    settings.appendRow(['currency', 'BRL', new Date()]);
  }
  return {message: 'Estrutura inicial criada.', spreadsheetName: ss.getName(), spreadsheetUrl: ss.getUrl(), tabsCreated: Object.keys(REI_PET_SHEETS)};
}

function getReiPetDatabaseInfo() {
  const id = PropertiesService.getScriptProperties().getProperty('REI_PET_SPREADSHEET_ID');
  if (!id) throw new Error('Banco ainda não inicializado. Execute initializeReiPet().');
  const ss = SpreadsheetApp.openById(id);
  return {name: ss.getName(), url: ss.getUrl(), sheets: ss.getSheets().map(function(sh) { return sh.getName(); })};
}

/** Serviços internos: serão chamados pelo aplicativo após configurarmos a autenticação. */
function reiPetListProducts() {
  const ss = reiPetOpenDatabase_();
  const sh = ss.getSheetByName('Products');
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).filter(function(row) { return row[0]; }).map(function(row) {
    const item = {};
    headers.forEach(function(key, index) { item[key] = row[index]; });
    return item;
  });
}

function reiPetCreateProduct(product) {
  if (!product || !String(product.name || '').trim()) throw new Error('Informe o nome do produto.');
  const allowedUnits = ['un', 'kg', 'saco'];
  const unit = String(product.unit || 'un').toLowerCase();
  if (allowedUnits.indexOf(unit) === -1) throw new Error('Unidade inválida. Use un, kg ou saco.');
  const minimumStock = Number(product.minimum_stock || 0);
  const salePrice = Number(product.sale_price || 0);
  if (!Number.isFinite(minimumStock) || minimumStock < 0 || !Number.isFinite(salePrice) || salePrice < 0) {
    throw new Error('Estoque mínimo e preço devem ser números iguais ou maiores que zero.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = reiPetOpenDatabase_().getSheetByName('Products');
    const now = new Date();
    const record = [Utilities.getUuid(), String(product.name).trim(), unit, true, minimumStock, salePrice, now, now];
    sh.appendRow(record);
    reiPetAudit_('CREATE', 'Product', record[0], {name: record[1], unit: unit});
    return {id: record[0], name: record[1], unit: unit, active: true, minimum_stock: minimumStock, sale_price: salePrice};
  } finally {
    lock.releaseLock();
  }
}

function reiPetTestConnection() {
  const info = getReiPetDatabaseInfo();
  return {ok: true, database: info.name, sheetCount: info.sheets.length, sheets: info.sheets};
}

function reiPetOpenDatabase_() {
  const id = PropertiesService.getScriptProperties().getProperty('REI_PET_SPREADSHEET_ID');
  if (!id) throw new Error('Banco não inicializado. Execute initializeReiPet().');
  return SpreadsheetApp.openById(id);
}

function reiPetAudit_(action, entityType, entityId, details) {
  const sh = reiPetOpenDatabase_().getSheetByName('AuditLog');
  sh.appendRow([Utilities.getUuid(), new Date(), Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail(), action, entityType, entityId, JSON.stringify(details || {})]);
}


/**
 * Versão inicial individual: sem cadastro de funcionários, cargos ou permissões.
 * O acesso ao projeto e à planilha deve permanecer restrito à conta Google da REI PET.
 * A conexão segura do aplicativo ao banco será configurada em uma etapa posterior.
 */
