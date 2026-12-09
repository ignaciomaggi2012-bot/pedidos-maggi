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
// Arma el remito en PDF (formato como el presupuesto de Mernet) con la firma del cliente.
function remito_(x, firma, cuando, recibio){
  const ss = SpreadsheetApp.openById(HOJA_ID), it = ss.getSheetByName('Artículos');
  const items = it.getLastRow()>1 ? it.getRange(2,1,it.getLastRow()-1,7).getDisplayValues().filter(r=>String(r[0])===String(x[0])).map(r=>[r[3],r[4],r[5],r[6]]) : [];
  const d = {n:x[0], fecha:x[1], cli:x[4], cod:x[5], cuit:x[6], tel:x[7], ent:x[8], dir:x[9], obs:x[12], chofer:x[13],
    cargo: x[2]==='Cliente'?'El cliente (app)':x[3], recibio:recibio, cuando:cuando,
    items: items.length? items : String(x[11]).split('\n').map(l=>['',l,'',''])};
  const html = remitoHtml_(d, 'data:image/png;base64,'+Utilities.base64Encode(firma.getBytes()), LOGO);
  const pdf = Utilities.newBlob(html, 'text/html', 'remito.html').getAs('application/pdf')
    .setName('Remito '+x[0]+' - '+String(x[4]).slice(0,40)+'.pdf');
  return carpeta_().createFile(pdf).getUrl();
}
function remitoHtml_(d, firma, logo){
  const e = s => String(s==null?'':s).replace(/[&<>"]/g, c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
  const filas = d.items.map(i=>`<tr><td class="c">${e(i[0])}</td><td>${e(i[1])}</td><td class="n">${e(i[2])}</td><td>${e(i[3])}</td></tr>`).join('');
  return `<html><head><meta charset="utf-8"><style>
  body{font-family:Arial,Helvetica,sans-serif;font-size:10.5pt;color:#111;margin:0}
  table{border-collapse:collapse;width:100%}
  .hd td{vertical-align:top;padding:0}
  .emp{text-align:center;font-size:9pt;line-height:1.5}
  .tit{font-size:20pt}.num{font-size:11pt}
  .box{border:1px solid #333;padding:6px 8px;margin-top:8px}
  .box td{padding:3px 4px;font-size:10pt}
  .it{margin-top:10px}.it th{background:#dcdcdc;font-size:9pt;padding:5px;border-bottom:1px solid #999}
  .it td{padding:4px 5px;border-bottom:1px solid #e3e3e3;font-size:10pt}
  .c{text-align:right;width:12%}.n{text-align:right;width:12%}
  .obs{border:1px solid #333;padding:6px 8px;margin-top:14px;min-height:40px;font-size:10pt}
  .fir{border:1px solid #333;padding:8px;margin-top:14px}
  .fir td{vertical-align:bottom;font-size:10pt;padding:4px}
  .lin{border-top:1px solid #333;padding-top:3px;text-align:center;font-size:9pt}
  .pie{font-size:8.5pt;color:#444;margin-top:8px}
  </style></head><body>
  <table class="hd"><tr>
    <td style="width:22%"><img src="${logo}" style="height:62px"></td>
    <td class="emp" style="width:46%">MAGGI FERRETERIA Y CORRALÓN<br>D ONOFRIO GLADYS ARACELI<br>27-16713528-0<br>DUNCKLER Y SANTIAGO DEL ESTERO - Vedia - Tél.: 2364649090<br>E-mail: maggi_ferreteria@hotmail.com</td>
    <td style="width:32%;text-align:center"><span class="tit">Remito</span> <span class="num">N.º ${e(d.n)}</span><br>Fecha: ${e(d.fecha)}<br><br><span style="font-size:9pt">Documento No Válido Como Factura</span></td>
  </tr></table>
  <div class="box"><table>
    <tr><td style="width:14%">Cliente:</td><td style="width:46%">${e(d.cod?d.cod+' - ':'')}${e(d.cli)}</td><td style="width:14%">Teléfono:</td><td>${e(d.tel)}</td></tr>
    <tr><td>Dirección:</td><td>${e(d.dir)}</td><td>CUIT:</td><td>${e(d.cuit)}</td></tr>
    <tr><td>Entrega:</td><td>${e(d.ent)}</td><td>Cargó:</td><td>${e(d.cargo)}</td></tr>
    <tr><td>Chofer:</td><td>${e(d.chofer)}</td><td></td><td></td></tr>
  </table></div>
  <table class="it"><tr><th>Código</th><th style="text-align:left">Descripción</th><th>Cantidad</th><th style="text-align:left">Unidad</th></tr>${filas}</table>
  <div class="obs">Observaciones: ${e(d.obs)}</div>
  <div class="fir"><div style="font-weight:bold;margin-bottom:4px">Recibí conforme la mercadería detallada</div>
    <table><tr><td style="width:45%;text-align:center">${firma?`<img src="${firma}" style="height:80px">`:'<div style="height:80px"></div>'}<div class="lin">Firma</div></td>
    <td style="width:30%;text-align:center"><div style="height:20px">${e(d.recibio)}</div><div class="lin">Aclaración</div></td>
    <td style="width:25%;text-align:center"><div style="height:20px">${e(d.cuando)}</div><div class="lin">Fecha y hora de entrega</div></td></tr></table></div>
  <div class="pie">Remito generado por la app Pedidos Maggi.</div>
  </body></html>`;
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

const LOGO = 'data:image/jpeg;base64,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';
