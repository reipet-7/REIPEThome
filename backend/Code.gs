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
 * REI PET HOME — usuários e permissões.
 * A identidade é obtida da sessão Google, nunca de um e-mail enviado pelo navegador.
 * A implantação final deverá executar como o usuário que acessa para que a sessão
 * represente o funcionário. Essa configuração será validada antes de liberar o app.
 */
const REI_PET_ROLES = ['owner', 'manager', 'cashier', 'stock'];

function reiPetGetCurrentUser() {
  const user = reiPetRequireUser_();
  return {
    email: user.email,
    display_name: user.display_name,
    role: user.role,
    permissions: reiPetPermissionsForRole_(user.role)
  };
}

function reiPetListUsers() {
  reiPetRequireUser_(['owner']);
  const sh = reiPetOpenDatabase_().getSheetByName('Users');
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(function(row) { return row[0]; }).map(function(row) {
    return {
      email: String(row[0]),
      display_name: String(row[1] || ''),
      role: String(row[2] || ''),
      active: row[3] === true || String(row[3]).toLowerCase() === 'true'
    };
  });
}

function reiPetSaveUser(email, displayName, role) {
  const actor = reiPetRequireUser_(['owner']);
  email = String(email || '').trim().toLowerCase();
  displayName = String(displayName || '').trim();
  role = String(role || '').trim().toLowerCase();
  if (!/^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/.test(email)) throw new Error('Informe um e-mail válido.');
  if (!displayName) throw new Error('Informe o nome do funcionário.');
  if (REI_PET_ROLES.indexOf(role) === -1 || role === 'owner') {
    throw new Error('Perfil inválido. O perfil administrador só pode ser atribuído manualmente pelo responsável principal.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = reiPetOpenDatabase_().getSheetByName('Users');
    const values = sh.getDataRange().getValues();
    const now = new Date();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]).toLowerCase() === email) {
        if (String(values[i][2]) === 'owner') throw new Error('A conta principal não pode ser alterada por este cadastro.');
        sh.getRange(i + 1, 2, 1, 5).setValues([[displayName, role, true, values[i][4] || now, now]]);
        reiPetAudit_('UPDATE_USER', 'User', email, {role: role, active: true, by: actor.email});
        return {email: email, display_name: displayName, role: role, active: true};
      }
    }
    sh.appendRow([email, displayName, role, true, now, now]);
    reiPetAudit_('CREATE_USER', 'User', email, {role: role, by: actor.email});
    return {email: email, display_name: displayName, role: role, active: true};
  } finally {
    lock.releaseLock();
  }
}

function reiPetSetUserActive(email, active) {
  const actor = reiPetRequireUser_(['owner']);
  email = String(email || '').trim().toLowerCase();
  if (email === actor.email) throw new Error('Você não pode bloquear seu próprio acesso.');
  const sh = reiPetOpenDatabase_().getSheetByName('Users');
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).toLowerCase() === email) {
      if (String(values[i][2]) === 'owner') throw new Error('A conta principal não pode ser bloqueada por esta função.');
      sh.getRange(i + 1, 4).setValue(active === true);
      sh.getRange(i + 1, 6).setValue(new Date());
      reiPetAudit_(active === true ? 'ACTIVATE_USER' : 'DEACTIVATE_USER', 'User', email, {by: actor.email});
      return {email: email, active: active === true};
    }
  }
  throw new Error('Funcionário não encontrado.');
}

function reiPetRequireUser_(allowedRoles) {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email) throw new Error('Não foi possível confirmar a conta Google ativa. Acesso negado.');
  const sh = reiPetOpenDatabase_().getSheetByName('Users');
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim().toLowerCase() === email) {
      const active = values[i][3] === true || String(values[i][3]).toLowerCase() === 'true';
      const user = {email: email, display_name: String(values[i][1] || ''), role: String(values[i][2] || '')};
      if (!active) throw new Error('Seu acesso à REI PET HOME está desativado. Procure o administrador.');
      if (REI_PET_ROLES.indexOf(user.role) === -1) throw new Error('Perfil de acesso inválido.');
      if (allowedRoles && allowedRoles.indexOf(user.role) === -1) throw new Error('Você não tem permissão para esta ação.');
      return user;
    }
  }
  throw new Error('Conta Google ainda não cadastrada na REI PET HOME. Procure o administrador.');
}

function reiPetPermissionsForRole_(role) {
  const permissions = {
    owner: ['dashboard.view','sales.create','sales.cancel','products.view','products.manage','stock.manage','purchases.manage','expenses.view','expenses.create','expenses.edit','expenses.delete','cash.manage','users.manage','reports.view','audit.view'],
    manager: ['dashboard.view','sales.create','sales.cancel','products.view','products.manage','stock.manage','purchases.manage','expenses.view','expenses.create','cash.manage','reports.view'],
    cashier: ['dashboard.view','sales.create','products.view'],
    stock: ['dashboard.view','products.view','products.manage','stock.manage','purchases.manage']
  };
  return permissions[role] || [];
}
