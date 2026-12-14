/**
 * SISTEMA COMERCIAL - Google Sheets + Apps Script
 * Base compatível com a planilha Sistema_Gestao_Comercial_PDV.xlsx.
 *
 * Instalação:
 * 1) Importe o XLSX para o Google Drive e abra como Planilhas Google.
 * 2) Extensões > Apps Script. Substitua o conteúdo de Code.gs por este arquivo.
 * 3) Crie um arquivo HTML chamado Index e cole Index.html.
 * 4) Execute setupSystem() uma vez, autorize e depois implante como Aplicativo da Web.
 *
 * Segurança: os PINs são armazenados como hashes com salt no Script Properties.
 * O token de sessão fica no CacheService e expira após 6 horas.
 */

const CFG = {
  SHEETS: {
    products: 'Produtos', sales: 'Vendas', clients: 'Clientes',
    suppliers: 'Fornecedores', expenses: 'Despesas', cash: 'Caixa',
    purchases: 'Compras', movements: 'Movimentações', bills: 'Contas a Pagar'
  },
  HEADERS: {
    Produtos: ['Código de barras','Nome do produto','Categoria','Fornecedor','Custo unitário','Preço de venda','Estoque inicial','Estoque mínimo','Estoque atual','Status'],
    Vendas: ['Data','Código de barras','Produto','Quantidade','Preço unitário','Total','Forma de pagamento','Vendedor','Observações','Custo unitário','Lucro bruto','Margem bruta','Cliente','Desconto rateado','Modalidade crédito','Parcelas','Data prevista pagamento a prazo','Telefone cliente','Status recebimento','Máquina'],
    Clientes: ['Código cliente','Nome / Razão social','CPF / CNPJ','Telefone','E-mail','Cidade','Data de cadastro','Observações'],
    Fornecedores: ['Código fornecedor','Fornecedor','CNPJ','Contato','Telefone','E-mail','Observações'],
    Despesas: ['Data de vencimento','Categoria','Descrição','Data do pagamento','Valor','Status','Forma de pagamento','Observações','ID'],
    Caixa: ['Data','Tipo','Categoria','Descrição','Entrada','Saída','Forma de pagamento','Observações'],
    Compras: ['Data','Código de barras','Produto','Quantidade','Custo unitário','Total da compra','Fornecedor','Nº documento','Observações'],
    'Movimentações': ['Data','Código de barras','Produto','Quantidade (+/-)','Tipo de movimentação','Observações'],
    'Contas a Pagar': ['ID','Fornecedor','Descrição','Valor','Vencimento','Data de pagamento','Local de pagamento','Status','Forma de pagamento','Observações']
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Sistema de Gestão Comercial')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Execute uma vez após importar a planilha. */
function setupSystem() {
  const ss = SpreadsheetApp.getActive();
  migrateExpensesSchema_(ss);
  Object.keys(CFG.HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headerRow = (name === 'Produtos' || name === 'Vendas' || name === 'Clientes' ||
      name === 'Fornecedores' || name === 'Despesas' || name === 'Caixa' ||
      name === 'Compras' || name === 'Movimentações') ? 4 : 1;
    const existing = sh.getRange(headerRow, 1, 1, CFG.HEADERS[name].length).getValues()[0];
    CFG.HEADERS[name].forEach((header, i) => {
      if (existing[i] === '' || existing[i] === null) sh.getRange(headerRow, i + 1).setValue(header);
    });
    sh.setFrozenRows(headerRow);
  });
  let users = ss.getSheetByName('_Usuarios');
  if (!users) {
    users = ss.insertSheet('_Usuarios');
    users.getRange(1,1,1,5).setValues([['Nome','Perfil','Salt','Hash PIN','Ativo']]);
    users.hideSheet();
  }
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PIN_SETUP_DONE')) {
    const salt = Utilities.getUuid();
    users.appendRow(['Administrador','ADMIN',salt,hashPin_('246810', salt),true]);
    [['Vendedor 1','1357'],['Vendedor 2','2468'],['Vendedor 3','9753']].forEach(v => {
      const s = Utilities.getUuid();
      users.appendRow([v[0],'VENDEDOR',s,hashPin_(v[1],s),true]);
    });
    props.setProperty('PIN_SETUP_DONE','1');
  }
  SpreadsheetApp.flush();
  return 'Configuração concluída. PINs temporários: administrador 246810; vendedores 1357, 2468 e 9753. Troque-os antes de operar.';
}

/** Migra a aba Despesas do layout antigo para vencimento/pagamento sem perder registros. */
function migrateExpensesSchema_(ss) {
  const sh = ss.getSheetByName('Despesas');
  if (!sh) return;
  const target = CFG.HEADERS.Despesas;
  const rawHeaders = sh.getRange(4,1,1,9).getValues()[0];
  const norm = rawHeaders.map(v => String(v || '').trim().toLowerCase());
  const targetNorm = target.map(v => v.toLowerCase());
  if (targetNorm.every((h,i) => norm[i] === h)) return;

  const last = sh.getLastRow();
  const rows = last >= 5 ? sh.getRange(5,1,last-4,9).getValues() : [];
  let migrated;

  // Layout intermediário da versão anterior: vencimento, pagamento, categoria,
  // descrição, valor, forma, status, observações, ID.
  if (norm[0] === 'data de vencimento' && norm[1] === 'data do pagamento') {
    migrated = rows.map(r => [r[0], r[2] || '', r[3] || '', r[1] || '',
      Number(r[4]) || 0, r[6] || 'Pendente', r[5] || '', r[7] || '', r[8] || '']);
  // Layout antigo: Data, Categoria, Descrição, Valor, Forma, Status, Vencimento, Observações, ID.
  } else if (norm[1] === 'categoria') {
    migrated = rows.map(r => [r[6] || r[0] || '', r[1] || '', r[2] || '', '',
      Number(r[3]) || 0, r[5] || 'Pendente', r[4] || '', r[7] || '', r[8] || '']);
  } else {
    // Não reorganiza dados de uma estrutura desconhecida automaticamente.
    return;
  }

  sh.getRange(4,1,1,9).setValues([target]);
  if (migrated.length) sh.getRange(5,1,migrated.length,9).setValues(migrated);
  SpreadsheetApp.flush();
}
function hashPin_(pin, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + ':' + String(pin), Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

function login(pin) {
  const users = SpreadsheetApp.getActive().getSheetByName('_Usuarios');
  if (!users) throw new Error('Execute setupSystem() primeiro.');
  const rows = users.getDataRange().getValues();
  for (let i=1; i<rows.length; i++) {
    const [name, role, salt, hash, active] = rows[i];
    if (active === true && hashPin_(pin, salt) === hash) {
      const token = Utilities.getUuid() + Utilities.getUuid();
      CacheService.getScriptCache().put('sess_'+token, JSON.stringify({name,role}), 21600);
      return {token, name, role};
    }
  }
  throw new Error('PIN inválido ou usuário inativo.');
}

function logout(token) {
  CacheService.getScriptCache().remove('sess_'+token);
  return true;
}

function auth_(token, adminOnly) {
  const raw = CacheService.getScriptCache().get('sess_'+token);
  if (!raw) throw new Error('Sessão expirada. Entre novamente.');
  const user = JSON.parse(raw);
  if (adminOnly && user.role !== 'ADMIN') throw new Error('Acesso restrito ao administrador.');
  return user;
}

function getInitialData(token) {
  const user = auth_(token, false);
  return {
    user,
    products: listProducts_(),
    summary: user.role === 'ADMIN' ? getSummary_() : null
  };
}

function listProducts_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Produtos');
  const last = sh.getLastRow();
  if (last < 5) return [];
  return sh.getRange(5,1,last-4,10).getValues().filter(r => r[0] && r[1] && String(r[9]||'Ativo') !== 'Inativo').map(r => ({
    barcode:String(r[0]), name:String(r[1]), category:r[2] || '', supplier:r[3]||'',
    cost:Number(r[4])||0, price:Number(r[5])||0, initial:Number(r[6])||0,
    stock:(r[8]!==''&&r[8]!==null)?(Number(r[8])||0):(Number(r[6])||0), min:Number(r[7])||0
  }));
}

function searchProducts(token, term) {
  auth_(token, false);
  const q = String(term||'').toLowerCase().trim();
  if (!q) return [];
  return listProducts_().filter(p => p.barcode.toLowerCase().includes(q) || p.name.toLowerCase().includes(q)).slice(0,30);
}

/** Finaliza uma venda com vários itens em uma transação protegida por LockService. */
function finalizeSale(token, payload) {
  const user = auth_(token, false);
  if (!payload || !Array.isArray(payload.items) || !payload.items.length) throw new Error('Carrinho vazio.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss=SpreadsheetApp.getActive(), prodSh=ss.getSheetByName('Produtos'), salesSh=ss.getSheetByName('Vendas');
    const productRows=prodSh.getRange(5,1,Math.max(prodSh.getLastRow()-4,1),9).getValues(), map={};
    productRows.forEach((r,i)=>{if(r[0])map[String(r[0])]={row:i+5,name:r[1],cost:Number(r[4])||0,price:Number(r[5])||0,stock:Number(r[8])||0};});
    const normalized=payload.items.map(it=>{const p=map[String(it.barcode)],qty=Number(it.qty);if(!p)throw new Error('Produto não encontrado: '+it.barcode);if(!Number.isFinite(qty)||qty<=0)throw new Error('Quantidade inválida.');if(p.stock<qty && payload.allowOversell!==true)throw new Error('Estoque insuficiente para '+p.name+'. Disponível: '+p.stock+'. Confirme a liberação para continuar.');return {barcode:String(it.barcode),qty,p};});
    const subtotal=normalized.reduce((a,x)=>a+x.qty*x.p.price,0), discount=Math.max(0,Number(payload.discount)||0);
    if(discount>subtotal)throw new Error('O desconto não pode ser maior que o subtotal.');
    const payment=String(payload.payment||'Dinheiro'), creditMode=payment==='Cartão de crédito'?String(payload.creditMode||'À vista'):'', installments=creditMode==='Parcelado'?Math.max(2,Math.min(24,Number(payload.installments)||2)):1;
    const machine=['Pix','Cartão de débito','Cartão de crédito'].includes(payment)?String(payload.machine||''):'';
    if(['Pix','Cartão de débito','Cartão de crédito'].includes(payment) && !['INFINITY','PIC PAY','TON','M Pago'].includes(machine)) throw new Error('Selecione a máquina: INFINITY, PIC PAY, TON ou M Pago.');
    const paymentLabel=payment==='Cartão de crédito'?`Cartão de crédito - ${creditMode.toLowerCase()}${creditMode==='Parcelado'?' ('+installments+'x)':''}`:payment;
    const date=new Date(), client=String(payload.client||''), phone=String(payload.clientPhone||''), notes=String(payload.notes||''), dueDate=payment==='A prazo'?(payload.dueDate?new Date(payload.dueDate+'T12:00:00'):'') : '';
    if(payment==='A prazo' && (!client.trim() || !phone.trim())) throw new Error('Para venda a prazo, informe nome e telefone do cliente.');
    if(payment==='A prazo' && !dueDate) throw new Error('Informe a data prevista para pagamento.');
    const rows=normalized.map(x=>{const grossLine=x.qty*x.p.price, lineDiscount=subtotal?discount*(grossLine/subtotal):0, net=grossLine-lineDiscount, gross=net-x.qty*x.p.cost;return [date,x.barcode,x.p.name,x.qty,x.p.price,net,paymentLabel,user.name,notes,x.p.cost,gross,net?gross/net:0,client,lineDiscount,creditMode,installments,dueDate,phone,payment==='A prazo'?'Pendente':'Recebido',machine];});
    const row=Math.max(salesSh.getLastRow()+1,5);salesSh.getRange(row,1,rows.length,20).setValues(rows);SpreadsheetApp.flush();
    return {ok:true,count:rows.length,total:subtotal-discount,subtotal,discount,seller:user.name};
  } finally {lock.releaseLock();}
}

function getSummary_() {
  const ss = SpreadsheetApp.getActive();
  const sales = ss.getSheetByName('Vendas');
  const expenses = ss.getSheetByName('Despesas');
  const products = listProducts_();
  let revenue=0, profit=0, count=0;
  if (sales.getLastRow() >= 5) {
    sales.getRange(5,1,sales.getLastRow()-4,13).getValues().forEach(r => {
      if (r[0] && r[5] !== '') { revenue += Number(r[5])||0; profit += Number(r[10])||0; count++; }
    });
  }
  let expenseTotal=0;
  if (expenses.getLastRow() >= 5) expenses.getRange(5,1,expenses.getLastRow()-4,9).getValues().forEach(r => {
    if (String(r[5]).toLowerCase() === 'pago') expenseTotal += Number(r[4])||0;
  });
  return {revenue, profit, expenses:expenseTotal, net:profit-expenseTotal, salesCount:count,
    products:products.length, lowStock:products.filter(p=>p.stock<=p.min).length};
}

function getManagementData(token, year, month) {
  auth_(token,true); const ss=SpreadsheetApp.getActive(), salesSh=ss.getSheetByName('Vendas'), expSh=ss.getSheetByName('Despesas');
  const tz=Session.getScriptTimeZone(), y=String(year||Utilities.formatDate(new Date(),tz,'yyyy')), m=String(month||'0');
  const sales=salesSh.getLastRow()>=5?salesSh.getRange(5,1,salesSh.getLastRow()-4,20).getValues():[];
  const expenses=expSh.getLastRow()>=5?expSh.getRange(5,1,expSh.getLastRow()-4,9).getValues():[];
  const years=[...new Set(sales.filter(r=>r[0] instanceof Date).map(r=>Utilities.formatDate(r[0],tz,'yyyy')))]; if(!years.includes(y))years.push(y); years.sort().reverse();
  const inPeriod=d=>d instanceof Date && Utilities.formatDate(d,tz,'yyyy')===y && (m==='0'||Utilities.formatDate(d,tz,'M')===String(Number(m)));
  let revenue=0, discount=0, units=0, count=0, creditRevenue=0; const rank={}, sellerRank={}; const machineTotals={'INFINITY':0,'PIC PAY':0,'TON':0,'M Pago':0,'Dinheiro':0}; const machineCounts={'INFINITY':0,'PIC PAY':0,'TON':0,'M Pago':0,'Dinheiro':0}; const monthly=Array.from({length:12},(_,i)=>({month:i+1,revenue:0,expenses:0}));
  sales.forEach(r=>{if(!(r[0] instanceof Date))return;const yy=Utilities.formatDate(r[0],tz,'yyyy'), mm=Number(Utilities.formatDate(r[0],tz,'M'));if(yy===y){monthly[mm-1].revenue+=Number(r[5])||0;}if(inPeriod(r[0])){revenue+=Number(r[5])||0;discount+=Number(r[13])||0;units+=Number(r[3])||0;count++;const name=String(r[2]||'Sem nome');rank[name]=(rank[name]||0)+(Number(r[3])||0);const seller=String(r[7]||'Sem vendedor');sellerRank[seller]=(sellerRank[seller]||0)+(Number(r[5])||0);if(String(r[6]||'').toLowerCase().includes('prazo'))creditRevenue+=Number(r[5])||0;const saleValue=Number(r[5])||0;const machine=String(r[19]||'').trim();const payment=String(r[6]||'').toLowerCase();if(machineTotals.hasOwnProperty(machine)){machineTotals[machine]+=saleValue;machineCounts[machine]++;}else if(payment==='dinheiro'){machineTotals['Dinheiro']+=saleValue;machineCounts['Dinheiro']++;}}});
  let expenseTotal=0, pendingExpenseTotal=0; expenses.forEach(r=>{if(inPeriod(r[0])){const v=Number(r[4])||0;expenseTotal+=v;if(String(r[5]||'Pendente').trim().toLowerCase()!=='pago')pendingExpenseTotal+=v;}});
  expenses.forEach(r=>{if(r[0] instanceof Date && Utilities.formatDate(r[0],tz,'yyyy')===y){monthly[Number(Utilities.formatDate(r[0],tz,'M'))-1].expenses+=Number(r[4])||0;}});
  const annualRevenue=monthly.reduce((a,x)=>a+x.revenue,0), annualExpenses=monthly.reduce((a,x)=>a+x.expenses,0);
  return {year:y,month:m,years,revenue,expenses:expenseTotal,pendingExpenses:pendingExpenseTotal,annualRevenue,annualExpenses,units,count,discount,paymentBreakdown:Object.keys(machineTotals).map(name=>({name,total:machineTotals[name],count:machineCounts[name]})),ranking:Object.keys(rank).map(name=>({name,qty:rank[name]})).sort((a,b)=>b.qty-a.qty).slice(0,10),sellerRanking:Object.keys(sellerRank).map(name=>({name,total:sellerRank[name]})).sort((a,b)=>b.total-a.total),creditRevenue,monthly};
}

function addProduct(token, p) {
  auth_(token, true);
  const lock=LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss=SpreadsheetApp.getActive(), sh=ss.getSheetByName('Produtos');
    const barcode=String(p.barcode||'').trim(), name=String(p.name||'').trim();
    if (!barcode || !name) throw new Error('Informe código de barras e nome.');
    if (listProducts_().some(x=>x.barcode===barcode)) throw new Error('Código de barras já cadastrado.');
    const qty=Number(p.stock);
    if(!Number.isFinite(qty)||qty<0) throw new Error('Informe uma quantidade válida para o estoque.');
    const row=Math.max(sh.getLastRow()+1,5);
    // Grava a quantidade tanto como saldo inicial quanto como saldo visível antes de ativar a fórmula.
    sh.getRange(row,1,1,10).setValues([[barcode,name,p.category||'',p.supplier||'',Number(p.cost)||0,Number(p.price)||0,qty,Number(p.min)||0,qty,'Ativo']]);
    sh.getRange(row,9).setFormula(`=IF(B${row}="","",N(G${row})+SUMIF('Movimentações'!B:B,A${row},'Movimentações'!D:D)+SUMIF(Compras!B:B,A${row},Compras!D:D)-SUMIF(Vendas!B:B,A${row},Vendas!D:D))`);
    SpreadsheetApp.flush();
    return {ok:true,stock:Number(sh.getRange(row,9).getValue())||qty};
  } finally {lock.releaseLock();}
}

function addExpense(token, e) {
  auth_(token, true);
  const sh = SpreadsheetApp.getActive().getSheetByName('Despesas');
  const row = Math.max(sh.getLastRow() + 1, 5);
  const id = Utilities.getUuid();
  sh.getRange(row,1,1,9).setValues([[
    e.dueDate ? new Date(e.dueDate + 'T12:00:00') : '',
    e.category || '',
    e.description || '',
    e.paidDate ? new Date(e.paidDate + 'T12:00:00') : '',
    Number(e.value) || 0,
    e.status || 'Pendente',
    e.payment || '',
    e.notes || '',
    id
  ]]);
  SpreadsheetApp.flush();
  return {ok:true,id,row};
}
function listRecentSales(token) {
  auth_(token,true);
  const sh=SpreadsheetApp.getActive().getSheetByName('Vendas');
  if (sh.getLastRow()<5) return [];
  const tz=Session.getScriptTimeZone();
  return sh.getRange(5,1,sh.getLastRow()-4,20).getValues().map((r,i)=>({
    row:i+5, date:r[0] ? Utilities.formatDate(new Date(r[0]),tz,'dd/MM/yyyy HH:mm') : '',
    product:r[2], barcode:String(r[1]||''), qty:Number(r[3])||0, price:Number(r[4])||0,
    discount:Number(r[13])||0, total:Number(r[5])||0, payment:r[6], seller:r[7], notes:r[8]||'',
    client:r[12]||'', dueDate:r[16]?dateInput_(r[16]):'', phone:r[17]||'', status:r[18]||'', machine:r[19]||''
  })).slice(-300).reverse();
}
function updateRecentSale(token, e) {
  auth_(token,true);
  const sh=SpreadsheetApp.getActive().getSheetByName('Vendas'), row=Number(e.row);
  if(!Number.isInteger(row)||row<5||row>sh.getLastRow()) throw new Error('Venda não encontrada. Atualize a lista.');
  const old=sh.getRange(row,1,1,20).getValues()[0];
  if(String(old[1])!==String(e.barcode)) throw new Error('Este registro mudou. Atualize a lista antes de editar.');
  const qty=Number(e.qty), price=Number(e.price), discount=Number(e.discount)||0;
  if(!Number.isFinite(qty)||qty<=0||!Number.isFinite(price)||price<0||discount<0||discount>qty*price) throw new Error('Revise quantidade, preço e desconto.');
  const payment=String(e.payment||old[6]||'Dinheiro');
  const machine=['Pix','Cartão de débito','Cartão de crédito'].includes(payment)?String(e.machine||''):'';
  if(['Pix','Cartão de débito','Cartão de crédito'].includes(payment)&&!['INFINITY','PIC PAY','TON','M Pago'].includes(machine)) throw new Error('Selecione INFINITY, PIC PAY, TON ou M Pago para cartão ou PIX.');
  const client=String(e.client||''), phone=String(e.phone||''), due=e.dueDate?new Date(e.dueDate+'T12:00:00'):'';
  if(payment==='A prazo'&&(!client.trim()||!phone.trim()||!due)) throw new Error('Para venda a prazo, informe cliente, telefone e vencimento.');
  const net=qty*price-discount, cost=Number(old[9])||0, gross=net-qty*cost;
  const creditMode=payment==='Cartão de crédito'?String(e.creditMode||old[14]||'À vista'):'';
  const installments=creditMode==='Parcelado'?Math.max(2,Math.min(24,Number(e.installments)||Number(old[15])||2)):1;
  const paymentLabel=payment==='Cartão de crédito'?`Cartão de crédito - ${creditMode.toLowerCase()}${creditMode==='Parcelado'?' ('+installments+'x)':''}`:payment;
  const values=[old[0],old[1],old[2],qty,price,net,paymentLabel,old[7],String(e.notes??old[8]??''),cost,gross,net?gross/net:0,client,discount,creditMode,installments,due,phone,payment==='A prazo'?'Pendente':'Recebido',machine];
  sh.getRange(row,1,1,20).setValues([values]); SpreadsheetApp.flush(); return true;
}
function deleteRecentSale(token,row,barcode) {
  auth_(token,true); const sh=SpreadsheetApp.getActive().getSheetByName('Vendas'); row=Number(row);
  if(!Number.isInteger(row)||row<5||row>sh.getLastRow()||String(sh.getRange(row,2).getValue())!==String(barcode)) throw new Error('Venda não encontrada ou lista desatualizada. Atualize a lista.');
  sh.deleteRow(row); SpreadsheetApp.flush(); return true;
}

/** Troca o PIN de um usuário pelo nome. Apenas administrador. */
function changeUserPin(token, name, newPin) {
  auth_(token, true);
  if (!/^\d{4,8}$/.test(String(newPin))) throw new Error('Use PIN numérico de 4 a 8 dígitos.');
  const sh=SpreadsheetApp.getActive().getSheetByName('_Usuarios');
  const data=sh.getDataRange().getValues();
  for(let i=1;i<data.length;i++) if(data[i][0]===name) {
    const salt=Utilities.getUuid();
    sh.getRange(i+1,3,1,2).setValues([[salt,hashPin_(newPin,salt)]]);
    return true;
  }
  throw new Error('Usuário não encontrado.');
}

function listUsers(token) {
  auth_(token,true);
  const rows=SpreadsheetApp.getActive().getSheetByName('_Usuarios').getDataRange().getValues();
  return rows.slice(1).map(r=>({name:r[0],role:r[1],active:r[4]===true}));
}


// ===== Gestão de estoque (somente administrador) =====
function listInventory(token) { auth_(token,true); ensureStockFormulas_(); return listProducts_(); }
function ensureStockFormulas_(){const sh=SpreadsheetApp.getActive().getSheetByName('Produtos');if(sh.getLastRow()<5)return;for(let row=5;row<=sh.getLastRow();row++){const barcode=sh.getRange(row,1).getValue();if(!barcode)continue;const cell=sh.getRange(row,9);if(!cell.getFormula()){const current=Number(cell.getValue())||Number(sh.getRange(row,7).getValue())||0;sh.getRange(row,7).setValue(current);cell.setFormula(`=IF(B${row}="","",G${row}+SUMIF('Movimentações'!B:B,A${row},'Movimentações'!D:D)+SUMIF(Compras!B:B,A${row},Compras!D:D)-SUMIF(Vendas!B:B,A${row},Vendas!D:D))`);}}SpreadsheetApp.flush();}
function updateProduct(token,p) {
  auth_(token,true); ensureStockFormulas_(); const ss=SpreadsheetApp.getActive(), sh=ss.getSheetByName('Produtos');
  const last=sh.getLastRow(); if(last<5)throw new Error('Produto não encontrado.');
  const rows=sh.getRange(5,1,last-4,10).getValues(), idx=rows.findIndex(r=>String(r[0])===String(p.barcode)); if(idx<0)throw new Error('Produto não encontrado.');
  const row=idx+5,old=rows[idx],name=String(p.name||'').trim();if(!name)throw new Error('Informe o nome do produto.');
  const newCost=Number(p.cost),newPrice=Number(p.price),newStock=Number(p.stock),newMin=Number(p.min);
  if(!Number.isFinite(newCost)||newCost<0||!Number.isFinite(newPrice)||newPrice<0||!Number.isFinite(newStock)||newStock<0)throw new Error('Informe custo, preço e quantidade válidos (zero ou maior).');
  sh.getRange(row,2,1,6).setValues([[name,p.category||'',p.supplier||'',newCost,newPrice,Number(old[6])||0]]);sh.getRange(row,8).setValue(Math.max(0,Number.isFinite(newMin)?newMin:0));
  const stockCell=sh.getRange(row,9); if(!stockCell.getFormula())stockCell.setFormula(`=IF(B${row}="","",G${row}+SUMIF('Movimentações'!B:B,A${row},'Movimentações'!D:D)+SUMIF(Compras!B:B,A${row},Compras!D:D)-SUMIF(Vendas!B:B,A${row},Vendas!D:D))`);
  SpreadsheetApp.flush(); const current=Number(stockCell.getValue())||0,delta=newStock-current;
  if(delta!==0)ss.getSheetByName('Movimentações').appendRow([new Date(),String(p.barcode),name,delta,'Ajuste de estoque','Ajuste manual pelo administrador']);
  return true;
}

function deleteProduct(token, barcode) {
  auth_(token,true); const sh=SpreadsheetApp.getActive().getSheetByName('Produtos');
  const last=sh.getLastRow(); if(last<5) throw new Error('Produto não encontrado.');
  const vals=sh.getRange(5,1,last-4,10).getValues(); const i=vals.findIndex(r=>String(r[0])===String(barcode));
  if(i<0) throw new Error('Produto não encontrado.'); sh.getRange(i+5,10).setValue('Inativo'); return true;
}

// ===== Despesas: listar, editar e excluir =====
function listExpenses(token) {
  auth_(token,true);
  const sh = SpreadsheetApp.getActive().getSheetByName('Despesas');
  if (sh.getLastRow() < 5) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getRange(5,1,sh.getLastRow()-4,9).getValues().map((r,i)=>({
    id:String(r[8] || ('LEG-'+(i+5))),
    row:i+5,
    dueDate:dateInput_(r[0]),
    category:r[1] || '',
    description:r[2] || '',
    paidDate:dateInput_(r[3]),
    value:Number(r[4]) || 0,
    status:r[5] || 'Pendente',
    payment:r[6] || '',
    notes:r[7] || ''
  })).reverse();
}

function updateExpense(token,e) {
  auth_(token,true);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('Despesas');
    const last = sh.getLastRow();
    let row = Number(e.row);
    const id = String(e.id || '').replace(/^LEG-/,'');
    // Prioriza localizar pelo ID único; assim a edição não depende de uma linha
    // antiga caso outro registro tenha sido excluído/reordenado.
    if (id) {
      const ids = last >= 5 ? sh.getRange(5,9,last-4,1).getDisplayValues().flat() : [];
      const found = ids.findIndex(v => String(v) === id);
      if (found >= 0) row = found + 5;
    }
    if (!row || row < 5 || row > last) throw new Error('Despesa não encontrada. Atualize a lista e tente novamente.');
    const currentId = String(sh.getRange(row,9).getValue() || '');
    if (id && currentId !== id) throw new Error('Esta despesa foi alterada ou não existe mais. Atualize a lista e tente novamente.');
    sh.getRange(row,1,1,8).setValues([[
      e.dueDate ? new Date(e.dueDate+'T12:00:00') : '',
      e.category || '',
      e.description || '',
      e.paidDate ? new Date(e.paidDate+'T12:00:00') : '',
      Number(e.value) || 0,
      e.status || 'Pendente',
      e.payment || '',
      e.notes || ''
    ]]);
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}

function deleteExpense(token,row,id) {
  auth_(token,true);
  const sh=SpreadsheetApp.getActive().getSheetByName('Despesas');
  const targetRow=Number(row);
  if(targetRow<5 || targetRow>sh.getLastRow() || String(sh.getRange(targetRow,9).getValue()||'')!==String(id).replace(/^LEG-/,'')) {
    throw new Error('Despesa não encontrada ou lista desatualizada.');
  }
  sh.deleteRow(targetRow);
  return true;
}
// ===== Contas / boletos a pagar =====
function listBills(token) {
  auth_(token,true); const sh=SpreadsheetApp.getActive().getSheetByName('Contas a Pagar'); if(sh.getLastRow()<5)return [];
  return sh.getRange(5,1,sh.getLastRow()-4,10).getValues().map((r,i)=>({id:String(r[0]),row:i+5,supplier:r[1]||'',description:r[2]||'',value:Number(r[3])||0,due:dateInput_(r[4]),paidDate:dateInput_(r[5]),place:r[6]||'',status:r[7]||'Pendente',payment:r[8]||'',notes:r[9]||''})).reverse();
}
function saveBill(token,b) {
  auth_(token,true); const sh=SpreadsheetApp.getActive().getSheetByName('Contas a Pagar');
  if(!String(b.description||'').trim()) throw new Error('Informe a descrição do boleto/conta.');
  if(!(Number(b.value)>0)) throw new Error('Informe um valor válido.');
  const status=b.status||'Pendente'; const paidDate=status==='Pago'?(b.paidDate||dateInput_(new Date())):'';
  const values=[b.id||Utilities.getUuid(),b.supplier||'',b.description,Number(b.value),b.due?new Date(b.due+'T12:00:00'):'',paidDate?new Date(paidDate+'T12:00:00'):'',b.place||'',status,b.payment||'',b.notes||''];
  if(b.row){ if(Number(b.row)<5 || Number(b.row)>sh.getLastRow() || String(sh.getRange(Number(b.row),1).getValue())!==String(b.id)) throw new Error('Boleto não encontrado ou lista desatualizada.'); sh.getRange(Number(b.row),1,1,10).setValues([values]); }
  else sh.getRange(Math.max(sh.getLastRow()+1,5),1,1,10).setValues([values]); return true;
}
function deleteBill(token,row,id) {
  auth_(token,true); const sh=SpreadsheetApp.getActive().getSheetByName('Contas a Pagar');
  if(Number(row)<5 || Number(row)>sh.getLastRow() || String(sh.getRange(Number(row),1).getValue())!==String(id)) throw new Error('Boleto não encontrado ou lista desatualizada.'); sh.deleteRow(Number(row)); return true;
}
function dateInput_(v){ if(!v)return ''; const d=new Date(v); return Utilities.formatDate(d,Session.getScriptTimeZone(),'yyyy-MM-dd'); }

function confirmBillPayment(token,id,row,place,payment) {
  auth_(token,true); const sh=SpreadsheetApp.getActive().getSheetByName('Contas a Pagar');
  if(Number(row)<5||Number(row)>sh.getLastRow()||String(sh.getRange(Number(row),1).getValue())!==String(id))throw new Error('Boleto não encontrado ou lista desatualizada.');
  sh.getRange(Number(row),6).setValue(new Date()); sh.getRange(Number(row),7).setValue(place||''); sh.getRange(Number(row),8).setValue('Pago'); if(payment)sh.getRange(Number(row),9).setValue(payment); return true;
}


// ===== Importação/exportação de estoque em Excel (.xlsx) =====
function createStockTemplate(token) {
  auth_(token,true);
  const temp=SpreadsheetApp.create('Modelo de Importação de Estoque');
  const sh=temp.getSheets()[0]; sh.setName('Estoque');
  const headers=['Código de barras','Nome do produto','Categoria','Fornecedor','Custo unitário','Preço de venda','Quantidade em estoque','Estoque mínimo'];
  sh.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold');
  sh.getRange(2,1,1,headers.length).setValues([['789000000001','Produto exemplo','Categoria exemplo','Fornecedor exemplo',10,20,5,2]]);
  sh.setFrozenRows(1); sh.autoResizeColumns(1,headers.length);
  const file=DriveApp.getFileById(temp.getId());
  const blob=file.getAs('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet').setName('Modelo_Importacao_Estoque.xlsx');
  const result={name:blob.getName(),mimeType:blob.getContentType(),data:Utilities.base64Encode(blob.getBytes())};
  DriveApp.getFileById(temp.getId()).setTrashed(true);
  return result;
}
function importStockExcel(token, base64, fileName) {
  auth_(token,true);
  if(!base64) throw new Error('Selecione o arquivo Excel preenchido.');
  const bytes=Utilities.base64Decode(base64);
  const blob=Utilities.newBlob(bytes,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',fileName||'estoque.xlsx');
  // Requer ativar o serviço avançado Google Drive API (v2) no Apps Script.
  let converted;
  try { converted=Drive.Files.insert({title:'Importacao temporaria estoque',mimeType:MimeType.GOOGLE_SHEETS},blob,{convert:true}); }
  catch(err){ throw new Error('Para importar .xlsx, ative Serviços > Google Drive API no Apps Script e habilite a Google Drive API no projeto. Detalhe: '+err.message); }
  try {
    const imported=SpreadsheetApp.openById(converted.id).getSheets()[0].getDataRange().getValues();
    if(imported.length<2) throw new Error('A planilha não contém produtos para importar.');
    const norm=v=>String(v||'').trim().toLowerCase();
    const header=imported[0].map(norm);
    const aliases=[['código de barras','codigo de barras','codigo','barcode'],['nome do produto','produto','nome'],['categoria'],['fornecedor'],['custo unitário','custo unitario','custo'],['preço de venda','preco de venda','preço','preco'],['quantidade em estoque','quantidade','estoque'],['estoque mínimo','estoque minimo','mínimo','minimo']];
    const idx=aliases.map(a=>header.findIndex(h=>a.includes(h)));
    if(idx[0]<0||idx[1]<0) throw new Error('Cabeçalhos não reconhecidos. Baixe e use o modelo fornecido.');
    const sh=SpreadsheetApp.getActive().getSheetByName('Produtos'); let added=0,updated=0,skipped=0;
    const existing={}; if(sh.getLastRow()>=5) sh.getRange(5,1,sh.getLastRow()-4,10).getValues().forEach((r,i)=>{if(r[0])existing[String(r[0])]=i+5;});
    imported.slice(1).forEach(row=>{
      const barcode=String(row[idx[0]]||'').trim(),name=String(row[idx[1]]||'').trim(); if(!barcode||!name){skipped++;return;}
      const get=(i,def='')=>i<0?def:row[i];
      const cost=Number(get(idx[4],0))||0, price=Number(get(idx[5],0))||0, qty=Number(get(idx[6],0))||0, min=Number(get(idx[7],0))||0;
      const target=existing[barcode]||Math.max(sh.getLastRow()+1,5); const isNew=!existing[barcode];
      const old=isNew?[]:sh.getRange(target,1,1,10).getValues()[0];
      let baseline=qty,delta=0;
      if(!isNew){const stockCell=sh.getRange(target,9);const current=Number(stockCell.getValue())||0;if(!stockCell.getFormula()){baseline=Number(old[6])||current;sh.getRange(target,7).setValue(baseline);stockCell.setFormula(`=IF(B${target}="","",G${target}+SUMIF('Movimentações'!B:B,A${target},'Movimentações'!D:D)+SUMIF(Compras!B:B,A${target},Compras!D:D)-SUMIF(Vendas!B:B,A${target},Vendas!D:D))`);SpreadsheetApp.flush();}const now=Number(stockCell.getValue())||0;delta=qty-now;baseline=Number(sh.getRange(target,7).getValue())||0;}
      const values=[barcode,name,get(idx[2],old[2]||''),get(idx[3],old[3]||''),cost,price,baseline,min,'','Ativo'];
      sh.getRange(target,1,1,10).setValues([values]);
      sh.getRange(target,9).setFormula(`=IF(B${target}="","",G${target}+SUMIF('Movimentações'!B:B,A${target},'Movimentações'!D:D)+SUMIF(Compras!B:B,A${target},Compras!D:D)-SUMIF(Vendas!B:B,A${target},Vendas!D:D))`);
      if(!isNew&&delta!==0)SpreadsheetApp.getActive().getSheetByName('Movimentações').appendRow([new Date(),barcode,name,delta,'Importação de estoque','Ajuste via planilha Excel']);
      if(isNew)added++;else updated++;
    });
    SpreadsheetApp.flush(); return {added,updated,skipped};
  } finally { DriveApp.getFileById(converted.id).setTrashed(true); }
}
