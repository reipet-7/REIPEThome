/**
 * REI PET HOME — backend individual com Google Planilhas.
 * Restrinja a implantação a "Somente eu". Não execute initializeReiPet novamente.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('REI PET HOME')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getReiPetDatabaseInfo() {
  const ss = reiPetOpenDatabase_();
  return {name:ss.getName(), url:ss.getUrl(), sheets:ss.getSheets().map(s=>s.getName())};
}

function reiPetListProducts() {
  const ss = reiPetOpenDatabase_();
  const values = ss.getSheetByName('Products').getDataRange().getValues();
  const lots = ss.getSheetByName('StockLots').getDataRange().getValues();
  const stock = {};
  lots.slice(1).forEach(r => {
    const id = String(r[1] || '');
    if (id) stock[id] = (stock[id] || 0) + (Number(r[4]) || 0);
  });
  return values.slice(1).filter(r => r[0] && r[3] !== false).map(r => ({
    id:String(r[0]), name:String(r[1]), unit:String(r[2]), active:r[3] !== false,
    minimum_stock:Number(r[4]) || 0, sale_price:Number(r[5]) || 0,
    stock:Number(stock[String(r[0])] || 0)
  }));
}

function reiPetCreateProduct(p) {
  if (!p || !String(p.name || '').trim()) throw new Error('Informe o nome do produto.');
  const unit = String(p.unit || 'un').toLowerCase();
  if (!['un','kg','saco'].includes(unit)) throw new Error('Unidade inválida.');
  const stock = Number(p.stock || 0), min = Number(p.minimum_stock || 0), price = Number(p.sale_price || 0);
  if (![stock,min,price].every(Number.isFinite) || stock < 0 || min < 0 || price < 0) throw new Error('Confira estoque e preço.');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const ss = reiPetOpenDatabase_(), now = new Date(), id = Utilities.getUuid();
    ss.getSheetByName('Products').appendRow([id,String(p.name).trim(),unit,true,min,price,now,now]);
    if (stock > 0) ss.getSheetByName('StockLots').appendRow([Utilities.getUuid(),id,'',stock,stock,0,now,now]);
    reiPetAudit_('CREATE','Product',id,{name:p.name,unit,stock,sale_price:price});
    return {id,name:String(p.name).trim(),unit,stock,sale_price:price};
  } finally { lock.releaseLock(); }
}

function reiPetCreateSale(p) {
  if (!p || !p.product_id) throw new Error('Selecione um produto.');
  const qty = Number(p.quantity), unitPrice = Number(p.unit_price), payment = String(p.payment_method || 'Dinheiro');
  if (!Number.isFinite(qty) || qty <= 0 || !Number.isFinite(unitPrice) || unitPrice < 0) throw new Error('Confira quantidade e preço.');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const ss = reiPetOpenDatabase_(), productRows = ss.getSheetByName('Products').getDataRange().getValues();
    const product = productRows.slice(1).find(r => String(r[0]) === String(p.product_id) && r[3] !== false);
    if (!product) throw new Error('Produto não encontrado ou inativo.');
    const lotsSh = ss.getSheetByName('StockLots'), lots = lotsSh.getDataRange().getValues();
    // FIFO real: consome primeiro os lotes mais antigos pela data de recebimento.
    const candidates = [];
    for (let i=1;i<lots.length;i++) {
      if (String(lots[i][1]) === String(p.product_id) && Number(lots[i][4]) > 0) {
        const received = lots[i][6] instanceof Date ? lots[i][6].getTime() : (new Date(lots[i][6]).getTime() || 0);
        candidates.push({row:i+1,remaining:Number(lots[i][4]),cost:Number(lots[i][5])||0,received});
      }
    }
    candidates.sort((a,b)=>a.received-b.received || a.row-b.row);
    const available = candidates.reduce((a,x)=>a+x.remaining,0);
    if (qty > available + 0.000001) throw new Error('Estoque insuficiente. Disponível: '+Number(available.toFixed(3))+' '+product[2]+'.');

    // Calcula todas as baixas antes de gravar, para não alterar estoque durante a validação.
    let needed=qty, costTotal=0;
    const deductions=[];
    candidates.forEach(lot=>{
      if (needed <= 0.0000001) return;
      const take=Math.min(needed,lot.remaining);
      deductions.push({row:lot.row,newRemaining:Number(Math.max(0,lot.remaining-take).toFixed(3))});
      costTotal += take*lot.cost;
      needed=Number((needed-take).toFixed(6));
    });
    if (needed > 0.000001) throw new Error('Não foi possível calcular a baixa completa do estoque.');
    const now=new Date(), saleId=Utilities.getUuid(), itemId=Utilities.getUuid(), total=Number((qty*unitPrice).toFixed(2));
    const email=Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '';
    ss.getSheetByName('Sales').appendRow([saleId,now,email,payment,total,0,total,'completed',String(p.offline_id||''),now]);
    ss.getSheetByName('SaleItems').appendRow([itemId,saleId,String(product[0]),String(product[1]),qty,String(product[2]),unitPrice,total,costTotal]);
    // Só aplica a baixa depois de validar estoque e registrar a venda.
    deductions.forEach(d=>lotsSh.getRange(d.row,5).setValue(d.newRemaining));
    ss.getSheetByName('CashMovements').appendRow([Utilities.getUuid(),' ',now,'SALE','Venda: '+String(product[1]),payment,total,saleId,email]);
    reiPetAudit_('CREATE','Sale',saleId,{product:String(product[1]),quantity:qty,total,payment});
    return {id:saleId,product:String(product[1]),quantity:qty,total,stock:Number((available-qty).toFixed(3))};
  } finally { lock.releaseLock(); }
}

function reiPetCreateExpense(p) {
  if (!p || !String(p.description||'').trim()) throw new Error('Informe a descrição da despesa.');
  const amount=Number(p.amount), payment=String(p.payment_method||'Dinheiro');
  if (!Number.isFinite(amount) || amount <= 0) throw new Error('Informe um valor válido.');
  const lock=LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const ss=reiPetOpenDatabase_(), now=new Date(), id=Utilities.getUuid();
    const email=Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '';
    ss.getSheetByName('Expenses').appendRow([id,now,email,String(p.description).trim(),String(p.category||'Geral'),payment,amount,'completed',now]);
    ss.getSheetByName('CashMovements').appendRow([Utilities.getUuid(),' ',now,'EXPENSE',String(p.description).trim(),payment,-amount,id,email]);
    reiPetAudit_('CREATE','Expense',id,{description:p.description,amount,payment});
    return {id,description:String(p.description).trim(),amount};
  } finally { lock.releaseLock(); }
}

function reiPetListRecentMovements() {
  const ss=reiPetOpenDatabase_();
  const sales=ss.getSheetByName('Sales').getDataRange().getValues();
  const items=ss.getSheetByName('SaleItems').getDataRange().getValues();
  const expenses=ss.getSheetByName('Expenses').getDataRange().getValues();
  const nameBySale={};
  items.slice(1).forEach(r=>{nameBySale[String(r[1])]=String(r[3])+' ('+r[4]+' '+r[5]+')';});
  const out=[];
  sales.slice(1).filter(r=>r[0]).forEach(r=>out.push({type:'Venda',description:nameBySale[String(r[0])]||'Venda',date:r[1],amount:Number(r[6])||0}));
  expenses.slice(1).filter(r=>r[0]).forEach(r=>out.push({type:'Despesa',description:String(r[3]),date:r[1],amount:Number(r[6])||0}));
  out.sort((a,b)=>new Date(b.date)-new Date(a.date));
  return out.slice(0,100).map(x=>({type:x.type,description:x.description,date:new Date(x.date).toISOString(),amount:x.amount}));
}

function reiPetTestConnection() {
  const info=getReiPetDatabaseInfo();
  return {ok:true,database:info.name,sheetCount:info.sheets.length,sheets:info.sheets};
}

function reiPetOpenDatabase_() {
  const id=PropertiesService.getScriptProperties().getProperty('REI_PET_SPREADSHEET_ID');
  if (!id) throw new Error('Banco não inicializado. A configuração existente não foi encontrada.');
  return SpreadsheetApp.openById(id);
}

function reiPetAudit_(action,entityType,entityId,details) {
  reiPetOpenDatabase_().getSheetByName('AuditLog').appendRow([
    Utilities.getUuid(),new Date(),
    Session.getActiveUser().getEmail()||Session.getEffectiveUser().getEmail()||'proprietario',
    action,entityType,entityId,JSON.stringify(details||{})
  ]);
}
