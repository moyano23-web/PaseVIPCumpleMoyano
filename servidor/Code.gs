// Pase VIP: servidor de registro. Copiar en un proyecto nuevo de Apps Script.
// Ejecutar prepararRegistro una vez desde el editor. No compartir la hoja ni la carpeta.
const CABECERAS = ['ID', 'Fecha', 'Nombre', 'Apellidos', 'Color', 'HEX', 'Mezcla', 'Ciudad', 'Foto privada', 'Instagram'];
function prepararRegistro() {
  const p = PropertiesService.getScriptProperties();
  let sheetId = p.getProperty('SHEET_ID'), folderId = p.getProperty('FOLDER_ID');
  if (!sheetId) {
    const ss = SpreadsheetApp.create('Pase VIP Cumple Moyano - Invitados');
    const sh = ss.getSheets()[0];
    sh.setName('Invitados');
    sh.getRange(1,1,1,CABECERAS.length).setValues([CABECERAS]).setFontWeight('bold').setBackground('#312e81').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 120);
    sh.setColumnWidths(2, 7, 150);
    sh.setColumnWidth(9, 280);
    sheetId = ss.getId();
    p.setProperty('SHEET_ID', sheetId);
    const sum = ss.insertSheet('Resumen');
    sum.getRange('A1:B2').setValues([['Confirmaciones','Total'],['Invitados', '=COUNTA(Invitados!A2:A)']]);
    sum.getRange('A4').setFormula(`=IFERROR(QUERY(Invitados!G2:G,"select G, count(G) where G is not null group by G order by count(G) desc label G 'Mezcla', count(G) 'Cantidad'",0),"Sin respuestas")`);
    sum.getRange('D4').setFormula(`=IFERROR(QUERY(Invitados!H2:H,"select H, count(H) where H is not null group by H order by count(H) desc label H 'Ciudad', count(H) 'Cantidad'",0),"Sin respuestas")`);
    sum.getRange('A1:B1').setFontWeight('bold').setBackground('#312e81').setFontColor('#ffffff');
    sum.setColumnWidths(1,5,170);
  }
  if (!folderId) {
    folderId = DriveApp.createFolder('Pase VIP Cumple Moyano - Fotos privadas').getId();
    p.setProperty('FOLDER_ID',folderId);
  }
  asegurarInstagram_(getSheet_());
  console.log('PANEL PRIVADO: https://docs.google.com/spreadsheets/d/' + sheetId + '/edit');
  console.log('FOTOS PRIVADAS: https://drive.google.com/drive/folders/' + folderId);
}
function getSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Registro sin configurar');
  return SpreadsheetApp.openById(id).getSheetByName('Invitados');
}
// Añade la columna J sin borrar ni desplazar los registros existentes.
function asegurarInstagram_(sh) {
  if (sh.getMaxColumns() < 10) sh.insertColumnsAfter(sh.getMaxColumns(), 10-sh.getMaxColumns());
  const cell=sh.getRange(1,10);
  const title=String(cell.getValue()).trim();
  if (title && title !== 'Instagram') throw new Error('La columna J ya tiene otra cabecera; revisar antes de migrar');
  if (!title) cell.setValue('Instagram').setFontWeight('bold').setBackground('#312e81').setFontColor('#ffffff');
  sh.setColumnWidth(10,180);
}
function instagram_(v) {
  if (v === undefined || v === null || v === '') return '';
  if (typeof v !== 'string') throw new Error('Instagram inválido');
  const name=v.trim().replace(/^@/,'');
  if(!/^[A-Za-z0-9._]{1,30}$/.test(name)) throw new Error('Instagram inválido');
  return '@'+name;
}
function validId_(id) { return typeof id === 'string' && /^[a-f0-9]{32}$/.test(id); }
function existing_(sh,id) {
  const n=sh.getLastRow();
  return n > 1 && !!sh.getRange(2,1,n-1,1).createTextFinder(id).matchEntireCell(true).findNext();
}
function text_(value,max) {
  if(typeof value !== 'string') throw new Error('Dato inválido');
  const v=value.trim();
  if(!v || v.length>max || /[\u0000-\u001f]/.test(v)) throw new Error('Dato inválido');
  return v;
}
function cell_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function doGet(e) {
  const q = e && e.parameter || {};
  let result = {ok:false};
  try {
    if (q.health === '1') result = {ok:!!getSheet_() && !!PropertiesService.getScriptProperties().getProperty('FOLDER_ID')};
    else if (q.photoHD === '1') result = {ok:!!getSheet_() && !!PropertiesService.getScriptProperties().getProperty('FOLDER_ID')};
    else if (q.instagram === '1') result = {ok: getSheet_().getMaxColumns() >= 10 && getSheet_().getRange(1,10).getValue() === 'Instagram'};
    else if (validId_(q.receipt)) result = {ok:existing_(getSheet_(),q.receipt)};
  } catch(err) { result={ok:false}; }
  // Solo devuelve un booleano, nunca nombres, fotos ni otros datos de invitados.
  if (/^vipcb_[a-f0-9]{32}$/.test(q.callback || '')) {
    return ContentService.createTextOutput(q.callback+'('+JSON.stringify(result)+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return json_(result);
}
function doPost(e) {
  let lock, photo;
  try {
    const raw = e && e.postData && e.postData.contents;
    if (!raw || raw.length > 900000) return json_({ok:false});
    const d = JSON.parse(raw);
    if (!validId_(d.id) || d.consent !== true || !/^#[0-9a-f]{6}$/i.test(d.colorHex || '')) return json_({ok:false});
    const values=[text_(d.nombre,80),text_(d.apellidos,120),text_(d.colorNombre,100),d.colorHex,text_(d.bebida,120),text_(d.ciudad,120)];
    const instagram=instagram_(d.instagram);
    const image=d.fotoBase64 || '';
    if (typeof image !== 'string' || (image && !/^data:image\/jpeg;base64,[A-Za-z0-9+/]+={0,2}$/.test(image))) return json_({ok:false});
    lock=LockService.getScriptLock();
    lock.waitLock(20000);
    const sh=getSheet_();
    asegurarInstagram_(sh);
    if(existing_(sh,d.id)) return json_({ok:true});
    let url='';
    if(image){
      const bytes=Utilities.base64Decode(image.split(',')[1]);
      if(bytes.length>500000 || bytes.length<4 || (bytes[0]&255)!==255 || (bytes[1]&255)!==216) return json_({ok:false});
      const folder=DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
      photo=folder.createFile(Utilities.newBlob(bytes,'image/jpeg','Avatar_'+d.id+'.jpg'));
      url=photo.getUrl();
    }
    sh.appendRow([d.id,new Date(),...values.map(cell_),url,cell_(instagram)]);
    SpreadsheetApp.flush();
    photo=null;
    return json_({ok:true});
  } catch(err){
    if(photo) { try{photo.setTrashed(true);}catch(ignore){} }
    console.error('Error de registro: '+String(err));
    return json_({ok:false});
  } finally { if(lock && lock.hasLock()) lock.releaseLock(); }
}
