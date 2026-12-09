/**
 * Pedidos Maggi – registro de pedidos en Google Sheets.
 * Proyecto de Apps Script conectado a la planilla (HOJA_ID). Guardar y
 * ejecutar una vez "configurar" (crea las hojas y pide permisos).
 * Después: Implementar > Nueva implementación > App web,
 * Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario.
 */
const TOKEN = 'PEGAR_TOKEN_AQUI';           // clave interna del equipo
const HOJA_ID = '1P9BxmQIy6e_Xb_6IAQIv86BBTEJTwAse8QtdfKzi74M';  // planilla Pedidos Maggi
const AVISO = 'maggi_ferreteria@hotmail.com';   // recibe un mail por cada pedido
const ZONA = 'America/Argentina/Buenos_Aires';
const COLS = ['N.º','Fecha','Origen','Cargado por','Cliente','Cuenta','CUIT','Teléfono','Entrega','Dirección',
  'Fecha pedida','Artículos','Observaciones','Chofer','Estado','Cargado en Mernet','Entregado','Recibió','Remito firmado'];

function configurar(){
  const ss = SpreadsheetApp.openById(HOJA_ID);
  let h = ss.getSheetByName('Pedidos') || ss.insertSheet('Pedidos');
  if (h.getLastRow() === 0){ h.appendRow(COLS); h.setFrozenRows(1); h.getRange(1,1,1,COLS.length).setFontWeight('bold').setBackground('#f74521').setFontColor('#ffffff'); }
  let it = ss.getSheetByName('Artículos') || ss.insertSheet('Artículos');
  if (it.getLastRow() === 0){ it.appendRow(['N.º pedido','Fecha','Cliente','Código Mernet','Descripción','Cantidad','Unidad']); it.setFrozenRows(1); it.getRange(1,1,1,7).setFontWeight('bold').setBackground('#1d1f22').setFontColor('#ffffff'); }
  carpeta_();
}
function carpeta_(){
  const n='Remitos firmados Pedidos Maggi', f=DriveApp.getFoldersByName(n);
  return f.hasNext()? f.next() : DriveApp.createFolder(n);
}
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function txt_(v,n){ v=String(v==null?'':v).trim(); if(/^[=+\-@]/.test(v)) v="'"+v; return v.slice(0,n||300); }
function ahora_(){ return Utilities.formatDate(new Date(), ZONA, 'dd/MM/yyyy HH:mm'); }

function doGet(){ return out_({ok:true, app:'Pedidos Maggi'}); }

function doPost(e){
  let r; try { r = JSON.parse(e.postData.contents); } catch(err){ return out_({ok:false, error:'formato'}); }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (r.a === 'nuevo') return out_(nuevo_(r.p||{}));
    if (r.t !== TOKEN) return out_({ok:false, error:'sin permiso'});
    if (r.a === 'lista') return out_(lista_(r));
    if (r.a === 'marcar') return out_(marcar_(r));
    if (r.a === 'entrega') return out_(entrega_(r));
    if (r.a === 'compartir') return out_(compartir_(r));
    return out_({ok:false, error:'acción'});
  } finally { lock.releaseLock(); }
}

function nuevo_(p){
  const items = (Array.isArray(p.items)?p.items:[]).slice(0,80).filter(i=>i && i.c && +i.q>0);
  if (!items.length) return {ok:false, error:'sin artículos'};
  const ss = SpreadsheetApp.openById(HOJA_ID), h = ss.getSheetByName('Pedidos');
  const id = Math.max(1000, ...h.getRange(2,1,Math.max(h.getLastRow()-1,1),1).getValues().map(x=>+x[0]||0)) + 1;
  const f = ahora_();
  const art = items.map(i=>`${String(i.q).replace('.',',')} ${txt_(i.u,20)} – ${txt_(i.d,120)} [${txt_(i.c,20)}]`).join('\n');
  h.appendRow([id, f, p.origen==='equipo'?'Equipo':'Cliente', txt_(p.por,80), txt_(p.cli,150), txt_(p.cod,20), txt_(p.cuit,60), txt_(p.tel,40),
    p.ret?'Retira en el local':'Envío', txt_(p.dir,200), txt_(p.fecha,60), art, txt_(p.obs,500), txt_(p.chofer,60), p.chofer?'En reparto':'Pendiente', 'No', '', '', '']);
  ss.getSheetByName('Artículos').getRange(ss.getSheetByName('Artículos').getLastRow()+1,1,items.length,7)
    .setValues(items.map(i=>[id, f, txt_(p.cli,150), txt_(i.c,20), txt_(i.d,120), +i.q, txt_(i.u,20)]));
  try {
    MailApp.sendEmail({to: AVISO, subject: `Pedido N.º ${id} – ${txt_(p.cli,80)} (${p.origen==='equipo'?'Equipo':'Cliente'})`,
      body: [`Pedido N.º ${id} · ${f}`, `Origen: ${p.origen==='equipo'?'Equipo':'Cliente'}${p.por?' ('+txt_(p.por,80)+')':''}`,
        `Cliente: ${txt_(p.cli,150)}${p.cod?' (cuenta '+txt_(p.cod,20)+')':''}`, p.cuit?`CUIT: ${txt_(p.cuit,60)}`:'', `Teléfono: ${txt_(p.tel,40)}`,
        p.ret?'Retira en el local':`Entrega en: ${txt_(p.dir,200)}`, p.fecha?`Fecha pedida: ${txt_(p.fecha,60)}`:'',
        p.chofer?`Chofer: ${txt_(p.chofer,60)}`:'', '', 'Artículos (código Mernet entre corchetes):', art, p.obs?`\nObservaciones: ${txt_(p.obs,500)}`:''
      ].filter(x=>x!=='').join('\n')});
  } catch(err) {}
  return {ok:true, id:id};
}

function lista_(r){
  const h = SpreadsheetApp.openById(HOJA_ID).getSheetByName('Pedidos'), n = h.getLastRow()-1;
  if (n < 1) return {ok:true, pedidos:[]};
  const desde = Math.max(2, h.getLastRow() - Math.min(+r.max||300, 1000) + 1);
  const v = h.getRange(desde,1,h.getLastRow()-desde+1,COLS.length).getDisplayValues();
  return {ok:true, pedidos: v.reverse().map(x=>({id:x[0],f:x[1],origen:x[2],por:x[3],cli:x[4],cod:x[5],cuit:x[6],tel:x[7],ent:x[8],dir:x[9],
    fecha:x[10],art:x[11],obs:x[12],chofer:x[13],estado:x[14],mernet:x[15],entregado:x[16],recibio:x[17],firma:x[18]}))};
}
function fila_(id){
  const h = SpreadsheetApp.openById(HOJA_ID).getSheetByName('Pedidos');
  const ids = h.getRange(2,1,Math.max(h.getLastRow()-1,1),1).getValues();
  for (let i=ids.length-1;i>=0;i--) if (String(ids[i][0])===String(id)) return [h, i+2];
  return [h, 0];
}
function marcar_(r){
  const [h,row] = fila_(r.id); if(!row) return {ok:false, error:'no existe'};
  if (r.campo==='mernet') h.getRange(row,16).setValue(r.v?'Sí':'No');
  else if (r.campo==='chofer') { h.getRange(row,14).setValue(txt_(r.v,60)); h.getRange(row,15).setValue('En reparto'); }
  else if (r.campo==='estado') h.getRange(row,15).setValue(txt_(r.v,30));
  else return {ok:false, error:'campo'};
  return {ok:true};
}
function entrega_(r){
  const [h,row] = fila_(r.id); if(!row) return {ok:false, error:'no existe'};
  const cuando = /^\d{2}\/\d{2}\/\d{4} \d{2}:\d{2}$/.test(String(r.cuando||''))? String(r.cuando) : ahora_();
  const recibio = txt_(r.recibio,80);
  let link='';
  const m = /^data:image\/png;base64,(.+)$/.exec(String(r.firma||''));
  if (m){
    const firma = Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/png', 'firma.png');
    const x = h.getRange(row,1,1,COLS.length).getDisplayValues()[0];
    link = remito_(x, firma, cuando, recibio);
  }
  h.getRange(row,15).setValue('Entregado');
  h.getRange(row,17,1,3).setValues([[cuando, recibio, link]]);
  return {ok:true, firma:link};
}
// Arma el remito en PDF con los datos del pedido y la firma del cliente.
function remito_(x, firma, cuando, recibio){
  const doc = DocumentApp.create('Remito pedido '+x[0]), b = doc.getBody();
  b.setMarginTop(36).setMarginBottom(36).setMarginLeft(48).setMarginRight(48);
  b.appendParagraph('FERRETERÍA Y CORRALÓN MAGGI').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  b.appendParagraph('Av. R. Dunckler 405, Vedia · Tel. 236-4649090');
  b.appendParagraph('REMITO DE ENTREGA · Pedido N.º '+x[0]).setHeading(DocumentApp.ParagraphHeading.HEADING2);
  const filas = [['Fecha del pedido', x[1]], ['Cliente', x[4]+(x[5]?' (cuenta '+x[5]+')':'')], ['CUIT', x[6]], ['Teléfono', x[7]],
    ['Entrega', x[8]+(x[9]?': '+x[9]:'')], ['Chofer', x[13]], ['Cargó el pedido', x[2]==='Cliente'?'El cliente desde la app':x[3]]].filter(f=>f[1]);
  b.appendTable(filas);
  b.appendParagraph('Artículos entregados').setHeading(DocumentApp.ParagraphHeading.HEADING3);
  String(x[11]).split('\n').forEach(l=>b.appendListItem(l));
  if (x[12]) b.appendParagraph('Observaciones: '+x[12]);
  b.appendParagraph('Recibí conforme').setHeading(DocumentApp.ParagraphHeading.HEADING3);
  const img = b.appendParagraph('').appendInlineImage(firma), w = img.getWidth(), k = Math.min(1, 300/w);
  img.setWidth(Math.round(w*k)).setHeight(Math.round(img.getHeight()*k));
  b.appendParagraph('Recibió: '+recibio+' · Fecha y hora de entrega: '+cuando);
  doc.saveAndClose();
  const f = DriveApp.getFileById(doc.getId());
  const pdf = carpeta_().createFile(f.getAs('application/pdf').setName('Remito pedido '+x[0]+' - '+String(x[4]).slice(0,40)+'.pdf'));
  f.setTrashed(true);
  return pdf.getUrl();
}
// Deja el remito firmado visible para quien tenga el link, para mandarlo al cliente.
function compartir_(r){
  const [h,row] = fila_(r.id); if(!row) return {ok:false, error:'no existe'};
  const url = String(h.getRange(row,19).getValue()), m = /\/d\/([\w-]+)/.exec(url);
  if (!m) return {ok:false, error:'sin remito'};
  const f = DriveApp.getFileById(m[1]);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return {ok:true, url:f.getUrl()};
}
