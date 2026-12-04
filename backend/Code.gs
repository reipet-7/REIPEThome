/**
 * REI PET HOME — estrutura inicial do banco Google Planilhas.
 * Execute initializeReiPet() no editor do Google Apps Script da conta REI PET.
 * Esta etapa cria as abas; ainda não publica uma API nem conecta o frontend.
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
  const props=PropertiesService.getScriptProperties();
  let id=props.getProperty('REI_PET_SPREADSHEET_ID');
  let ss=id?SpreadsheetApp.openById(id):SpreadsheetApp.create('REI PET HOME — Banco de Dados');
  if(!id){id=ss.getId();props.setProperty('REI_PET_SPREADSHEET_ID',id);}
  Object.keys(REI_PET_SHEETS).forEach(function(name){
    let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);
    const headers=REI_PET_SHEETS[name];
    if(sh.getLastRow()===0)sh.getRange(1,1,1,headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#183b32').setFontColor('#ffffff');
    sh.autoResizeColumns(1,headers.length);
  });
  const email=Session.getEffectiveUser().getEmail();
  if(email){
    const users=ss.getSheetByName('Users'), rows=users.getDataRange().getValues();
    if(!rows.slice(1).some(r=>String(r[0]).toLowerCase()===email.toLowerCase()))
      users.appendRow([email,'Administrador REI PET','owner',true,new Date(),new Date()]);
    props.setProperty('REI_PET_ADMIN_EMAIL',email);
  }
  const settings=ss.getSheetByName('Settings');
  if(settings.getLastRow()<2){
    settings.appendRow(['database_version','1',new Date()]);
    settings.appendRow(['timezone','America/Recife',new Date()]);
    settings.appendRow(['currency','BRL',new Date()]);
  }
  return {message:'Estrutura inicial criada.',spreadsheetName:ss.getName(),spreadsheetUrl:ss.getUrl(),tabsCreated:Object.keys(REI_PET_SHEETS)};
}
function getReiPetDatabaseInfo(){
  const id=PropertiesService.getScriptProperties().getProperty('REI_PET_SPREADSHEET_ID');
  if(!id)throw new Error('Banco ainda não inicializado. Execute initializeReiPet().');
  const ss=SpreadsheetApp.openById(id);
  return {name:ss.getName(),url:ss.getUrl(),sheets:ss.getSheets().map(s=>s.getName())};
}