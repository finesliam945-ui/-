// חרוזי המזל של אוריה - צד שרת (Google Apps Script)
const OWNER_EMAIL = 'PUT_YOUR_EMAIL@gmail.com'; // <<< שנה למייל שלך
const H = {
  Products: ['id','name','price','desc','emoji','stock'],
  Orders: ['id','time','first','last','phone','address','pay','notes','items','subtotal','discount','total','status'],
  Promos: ['id','text','percent','active'],
  Settings: ['key','value']
};
const DEF_PAYS = 'מזומן, ביט, פייבוקס, העברה בנקאית';

function sh(n){const ss=SpreadsheetApp.getActiveSpreadsheet();let s=ss.getSheetByName(n);if(!s){s=ss.insertSheet(n);s.appendRow(H[n])}return s}
function rows(n){const v=sh(n).getDataRange().getValues(),h=v.shift();return v.map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]])))}
function put(n,o){const s=sh(n),v=s.getDataRange().getValues(),row=H[n].map(k=>o[k]===undefined?'':o[k]);
  for(let i=1;i<v.length;i++)if(String(v[i][0])===String(o[H[n][0]])){s.getRange(i+1,1,1,row.length).setValues([row]);return}
  s.appendRow(row)}
function del(n,id){const s=sh(n),v=s.getDataRange().getValues();for(let i=v.length-1;i>0;i--)if(String(v[i][0])===String(id))s.deleteRow(i+1)}
function pays(){const r=rows('Settings').find(x=>x.key==='pays');return r?r.value:DEF_PAYS}
function auth(pw){if(!pw||pw!==PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD'))throw new Error('סיסמה שגויה')}

function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('חרוזי המזל של אוריה')
  .addMetaTag('viewport','width=device-width, initial-scale=1')}

// ---- לקוחות ----
function getShop(){return {products:rows('Products').filter(p=>p.stock!==false),promos:rows('Promos').filter(p=>p.active===true),pays:pays()}}
function submitOrder(o){
  const t=x=>String(x||'').slice(0,200);
  if(!t(o.first)||!t(o.last)||!t(o.phone))throw new Error('חסרים פרטים');
  const ps=rows('Products'),d=Math.max(0,...rows('Promos').filter(p=>p.active===true).map(p=>+p.percent||0));
  let sub=0;const items=[];
  (o.items||[]).forEach(i=>{const p=ps.find(x=>String(x.id)===String(i.id));
    if(p&&p.stock!==false&&i.qty>0){sub+=p.price*i.qty;items.push(p.name+' ×'+i.qty)}});
  if(!items.length)throw new Error('הסל ריק');
  const total=Math.round(sub*(100-d))/100;
  put('Orders',{id:Utilities.getUuid().slice(0,8),time:Date.now(),first:t(o.first),last:t(o.last),phone:t(o.phone),address:t(o.address),
    pay:t(o.pay),notes:t(o.notes),items:items.join(' | '),subtotal:sub,discount:d,total,status:'new'});
  MailApp.sendEmail(OWNER_EMAIL,'🛍️ הזמנה חדשה מ'+t(o.first)+' '+t(o.last)+' – ₪'+total,
    items.join('\n')+'\n\nטלפון: '+t(o.phone)+'\nתשלום: '+t(o.pay)+'\nכתובת: '+t(o.address)+'\nהערות: '+t(o.notes));
  return true}

// ---- בעלים ----
function adminData(pw){auth(pw);return {orders:rows('Orders'),products:rows('Products'),promos:rows('Promos'),pays:pays()}}
function adminPut(pw,n,o){auth(pw);if(!H[n])throw new Error('x');put(n,o);return true}
function adminDel(pw,n,id){auth(pw);if(!H[n])throw new Error('x');del(n,id);return true}
