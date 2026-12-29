const BOOK_ID = '13QduGV2YSAkHSHe-DZJaRScndvNIwKX5_oCA0d2lz9c';
const ZONE = 'Asia/Ho_Chi_Minh';
const LOG_HEADERS = ['Bill', 'Thời gian', 'Trung tâm', 'User', 'Tên vé', 'Số lượng', 'Ecode'];
function doGet() { return HtmlService.createHtmlOutputFromFile('Index').setTitle('Funny Kids • Sử dụng vé').addMetaTag('viewport', 'width=device-width, initial-scale=1'); }
function doPost(e) {
  let response;
  try {
    const text=e&&e.postData&&e.postData.contents;
    if(!text||text.length>2000000)throw Error('Yêu cầu không hợp lệ.');
    const input=JSON.parse(text);
    const routes={login,logout,bootstrap,validateCodes,redeem,report,recentBills,changePassword,ecodeInventory,exportEcodeInventory,ecodeImportTemplate,previewEcodeImport,importEcodes,listEcodeImports,deleteEcodeImport,searchCancelableBills,cancelBill};
    if(!Object.prototype.hasOwnProperty.call(routes,input.method)||!Array.isArray(input.args)||input.args.length>4)throw Error('Chức năng không hợp lệ.');
    const result=routes[input.method].apply(null,input.args);
    response={ok:true,data:result===undefined?null:result};
  } catch(error) {response={ok:false,error:error.message||'Không thể xử lý yêu cầu.'};}
  return ContentService.createTextOutput(JSON.stringify(response)).setMimeType(ContentService.MimeType.JSON);
}
function book_() { return SpreadsheetApp.openById(BOOK_ID); }
function table_(name, headers) {
  const s = book_().getSheetByName(name);
  if (!s) throw Error('Không tìm thấy sheet ' + name);
  const rows = s.getDataRange().getValues(), head = rows.shift().map(x => String(x).trim());
  headers.forEach(h => { if (!head.includes(h)) throw Error(name + ': thiếu cột ' + h); });
  return { sheet:s, head, rows:rows.map((r,i) => ({ row:i+2, ...Object.fromEntries(head.map((h,j)=>[h,r[j]])) })) };
}
function str_(v) { return String(v == null ? '' : v).trim(); }
function day_(d) { return Utilities.formatDate(new Date(d), ZONE, 'yyyy-MM-dd'); }
function digest_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)); }
function pass_(plain, stored) {
  stored = str_(stored);
  if (!stored.startsWith('sha256$')) return String(plain) === stored;
  const p = stored.split('$'); return digest_(p[1] + String(plain)) === p[2];
}
function hashed_(s) { const salt = Utilities.getUuid(); return 'sha256$' + salt + '$' + digest_(salt+s); }
function users_() { return table_('Trung tâm', ['Trung tâm','User','Pass']); }
function auth_(token) {
  const store=PropertiesService.getScriptProperties(),key='remember:'+digest_(String(token||''));
  const raw = store.getProperty(key)||CacheService.getScriptCache().get('session:'+token);
  if (!raw) throw Error('Phiên đăng nhập hết hạn. Vui lòng đăng nhập lại.');
  const session = JSON.parse(raw);
  if(session.expires&&session.expires<=Date.now()){store.deleteProperty(key);throw Error('Phiên đăng nhập hết hạn. Vui lòng đăng nhập lại.');}
  const matches = users_().rows.filter(r=>str_(r.User)===session.user);
  if (matches.length !== 1 || digest_(str_(matches[0].Pass)) !== session.version) throw Error('Tài khoản đã thay đổi. Vui lòng đăng nhập lại.');
  const r=matches[0]; return {user:str_(r.User),center:str_(r['Trung tâm']),admin:str_(r['Trung tâm']).toLowerCase()==='admin'};
}
function login(user, password) {
  user=str_(user); const cache=CacheService.getScriptCache(), key='attempt:'+digest_(user), tries=Number(cache.get(key)||0);
  if(tries>=8) throw Error('Thử lại sau 10 phút.');
  const rows=users_().rows.filter(r=>str_(r.User)===user);
  if(!user || !String(password||'') || rows.length!==1 || !pass_(password,rows[0].Pass)) { cache.put(key,String(tries+1),600); throw Error('Tên đăng nhập hoặc mật khẩu không đúng.'); }
  cache.remove(key); const token=Utilities.getUuid()+Utilities.getUuid();
  const store=PropertiesService.getScriptProperties();
  Object.entries(store.getProperties()).forEach(([key,value])=>{if(key.startsWith('remember:')){try{if(JSON.parse(value).expires<=Date.now())store.deleteProperty(key);}catch(e){store.deleteProperty(key);}}});
  store.setProperty('remember:'+digest_(token),JSON.stringify({user,version:digest_(str_(rows[0].Pass)),expires:Date.now()+30*24*60*60*1000}));
  return {token,profile:auth_(token)};
}
function logout(token) { PropertiesService.getScriptProperties().deleteProperty('remember:'+digest_(String(token||'')));CacheService.getScriptCache().remove('session:'+token); }
function log_() {
  const b=book_(); let s=b.getSheetByName('Lịch sử vé');
  if(!s) { s=b.insertSheet('Lịch sử vé'); s.appendRow(LOG_HEADERS); s.setFrozenRows(1); }
  return table_('Lịch sử vé',LOG_HEADERS);
}
function catalog_() {
  const table=table_('Loại vé',['Loại']);
  const nameColumn=table.head.includes('Tên vé')?'Tên vé':table.head.includes('Loại vé')?'Loại vé':null;
  if(!nameColumn)throw Error('Loại vé: thiếu cột Tên vé hoặc Loại vé.');
  const rows=table.rows.filter(r=>str_(r[nameColumn])),seen=new Set();
  return rows.map(r=>{const name=str_(r[nameColumn]),day=str_(r['Ngày']);if(seen.has(name))throw Error('Tên vé bị trùng: '+name);seen.add(name);const reason=ticketDayError_(day);return {name,image:ticketImageUrl_(r['Hình ảnh']),ecode:str_(r['Loại']).toLowerCase()==='ecode',day,available:!reason,unavailableReason:reason};});
}
function ticketImageUrl_(value) {
  let url='';
  try { url=value && typeof value.getContentUrl==='function' ? value.getContentUrl() : str_(value); } catch(e) { return ''; }
  if(!/^https?:\/\/[^\s]+$/i.test(url))return '';
  const drive=url.match(/^https?:\/\/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/i)||url.match(/^https?:\/\/drive\.google\.com\/(?:open|uc)\?[^#]*?id=([a-zA-Z0-9_-]+)/i);
  return drive ? 'https://drive.google.com/thumbnail?id='+drive[1]+'&sz=w600' : url;
}
function ticketDayError_(value, date) {
  const rule=str_(value).toLowerCase();
  if(!rule||rule==='cuối tuần')return '';
  if(rule!=='ngày thường')return 'Cột Ngày không hợp lệ: '+value;
  const weekday=new Date((date||day_(new Date()))+'T00:00:00Z').getUTCDay();
  return weekday===0||weekday===6?'Vé Ngày thường chỉ sử dụng từ thứ 2 đến thứ 6.':'';
}
function bootstrap(token) {
  const profile=auth_(token);
  return {profile,tickets:catalog_(),centers:[...new Set(users_().rows.map(r=>str_(r['Trung tâm'])).filter(c=>c&&c.toLowerCase()!=='admin'))],users:profile.admin?users_().rows.map(r=>str_(r.User)):[],today:day_(new Date())};
}
function expiry_(value) {
  if(value instanceof Date && !isNaN(value)) return day_(value);
  const s=str_(value); let m=s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/); let y,mo,d;
  if(m) {y=+m[3];mo=+m[2];d=+m[1];} else {m=s.match(/^(\d{4})-(\d{2})-(\d{2})$/);if(!m) return '';y=+m[1];mo=+m[2];d=+m[3];}
  const dt=new Date(Date.UTC(y,mo-1,d)); if(dt.getUTCFullYear()!==y||dt.getUTCMonth()!==mo-1||dt.getUTCDate()!==d)return '';
  return [y,String(mo).padStart(2,'0'),String(d).padStart(2,'0')].join('-');
}
function centerAllowed_(value, center) {
  const allowed=str_(value).split(',').map(str_).filter(Boolean);
  return !allowed.length||allowed.includes(center);
}
function ecodeTable_(){return table_('Ecode',['Ecode','Tên vé','HSD','Trung tâm','Đã dùng']);}
function alreadyUsed_(row){return str_(row['Đã dùng']).toLowerCase()==='đã sử dụng';}
function markCodesUsed_(items, table){
  const used=new Set(items.flatMap(item=>item.codes));if(!used.size)return;
  table=table||ecodeTable_();let column=table.head.indexOf('Đã dùng')+1,letter='';
  while(column>0){column--;letter=String.fromCharCode(65+column%26)+letter;column=Math.floor(column/26);}
  const ranges=table.rows.filter(r=>used.has(str_(r.Ecode))).map(r=>letter+r.row);
  if(ranges.length)table.sheet.getRangeList(ranges).setValue('Đã sử dụng');
  SpreadsheetApp.flush();
}
function checkCodes_(name, text, center, codes, used) {
  const list=String(text||'').split(/[\n,;]+/).map(str_).filter(Boolean), seen=new Set();
  if(list.length>500) throw Error('Chỉ nhập tối đa 500 mã mỗi bill.');
  return list.map(code=>{
    let reason=''; const matches=codes.filter(r=>str_(r.Ecode)===code), r=matches[0];
    if(seen.has(code))reason='Mã nhập trùng';
    else if(matches.length!==1)reason=matches.length?'Mã trùng trong dữ liệu':'Mã không tồn tại';
    else if(str_(r['Tên vé'])!==name)reason='Sai loại vé';
    else if(!center)reason='Chọn trung tâm để kiểm tra';
    else if(!centerAllowed_(r['Trung tâm'],center))reason='Sai trung tâm';
    else if(!expiry_(r.HSD))reason='HSD không hợp lệ';
    else if(expiry_(r.HSD)<day_(new Date()))reason='Mã đã hết hạn';
    else if(used.has(code)||alreadyUsed_(r))reason='Mã đã sử dụng';
    seen.add(code); return {code,valid:!reason,message:reason||'Hợp lệ'};
  });
}
function validateCodes(token, request) {
  const p=auth_(token),center=p.admin?str_(request.center):p.center;
  const ticket=catalog_().find(t=>t.name===request.name&&t.ecode);
  if(!ticket)throw Error('Loại vé không hợp lệ.');
  if(!ticket.available)throw Error(ticket.unavailableReason);
  const codes=ecodeTable_().rows;
  const used=new Set(activeHistory_().flatMap(r=>str_(r.Ecode).split('\n').filter(Boolean)));
  return checkCodes_(request.name,request.codes,center,codes,used);
}
function recentBills(token) {
  const p=auth_(token), rows=activeHistory_().filter(r=>p.admin||str_(r['Trung tâm'])===p.center);
  const ids=[...new Set(rows.map(r=>str_(r.Bill)))].slice(-5).reverse();
  return ids.map(id=>bill_(rows.filter(r=>str_(r.Bill)===id)));
}
function inventoryData_(token){
  if(!auth_(token).admin)throw Error('Chỉ Admin được xem kho Ecode.');
  const used=new Set(activeHistory_().flatMap(r=>str_(r.Ecode).split('\n').filter(Boolean))),today=day_(new Date()),groups=new Map();
  catalog_().filter(t=>t.ecode).forEach(t=>groups.set(t.name,{name:t.name,total:0,used:0,unused:0,valid:0,expired:0,invalid:0}));
  const details=ecodeTable_().rows.filter(r=>str_(r.Ecode)).map(r=>{
    const name=str_(r['Tên vé'])||'(Chưa có tên vé)',isUsed=alreadyUsed_(r)||used.has(str_(r.Ecode)),end=expiry_(r.HSD);
    const validity=!end?'HSD không hợp lệ':end<today?'Hết hạn':'Còn hạn';
    if(!groups.has(name))groups.set(name,{name,total:0,used:0,unused:0,valid:0,expired:0,invalid:0});
    const group=groups.get(name);group.total++;if(isUsed)group.used++;else{group.unused++;group[!end?'invalid':end<today?'expired':'valid']++;}
    return {code:str_(r.Ecode),name,expiry:end||str_(r.HSD),center:str_(r['Trung tâm']),status:isUsed?'Đã sử dụng':'Chưa sử dụng',validity,row:r.row};
  });
  return {asOf:new Date().toISOString(),groups:[...groups.values()].sort((a,b)=>a.name.localeCompare(b.name,'vi')),details};
}
function ecodeInventory(token){const data=inventoryData_(token);return {asOf:data.asOf,groups:data.groups,total:data.details.length,unused:data.groups.reduce((n,g)=>n+g.unused,0)};}
function xml_(value){return String(value==null?'':value).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]));}
function xlsxSheet_(rows,widths,textColumns){
  const column=index=>{let out='';for(index++;index>0;index=Math.floor((index-1)/26))out=String.fromCharCode(65+(index-1)%26)+out;return out;};
  const cells=rows.map((row,i)=>'<row r="'+(i+1)+'">'+row.map((value,j)=>{const ref=column(j)+(i+1),style=i===0?' s="1"':'';return typeof value==='number'?'<c r="'+ref+'"'+style+'><v>'+value+'</v></c>':'<c r="'+ref+'" t="inlineStr"'+style+'><is><t xml:space="preserve">'+xml_(value)+'</t></is></c>';}).join('')+'</row>').join('');
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>'+widths.map((w,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+w+'" customWidth="1"'+(textColumns?' style="2"':'')+'/>').join('')+'</cols><sheetData>'+cells+'</sheetData><autoFilter ref="A1:'+column(rows[0].length-1)+rows.length+'"/></worksheet>';
}
function exportEcodeInventory(token){
  const data=inventoryData_(token),headers=['Ecode','Tên vé','HSD','Trung tâm','Đã dùng','Tình trạng HSD','Dòng trong sheet Ecode'];
  const detailRows=details=>[headers,...details.map(r=>[r.code,r.name,r.expiry,r.center,r.status,r.validity,r.row])];
  const sheets=[
    {name:'Tổng hợp',widths:[36,16,16,18,18,18,22],rows:[['Tên vé','Tổng Ecode','Đã sử dụng','Chưa sử dụng','Chưa dùng còn hạn','Chưa dùng hết hạn','Chưa dùng HSD lỗi'],...data.groups.map(g=>[g.name,g.total,g.used,g.unused,g.valid,g.expired,g.invalid])]},
    {name:'Chưa sử dụng',widths:[28,36,18,32,20,22,24],rows:detailRows(data.details.filter(r=>r.status==='Chưa sử dụng'))},
    {name:'Tất cả Ecode',widths:[28,36,18,32,20,22,24],rows:detailRows(data.details)}
  ];
  return xlsxFile_(sheets,'Kho-Ecode-'+day_(new Date())+'.xlsx');
}
function xlsxFile_(sheets,filename){
  const files=[],add=(name,text)=>files.push(Utilities.newBlob(text,'application/xml',name));
  add('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'+sheets.map((s,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('')+'</Types>');
  add('_rels/.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  add('xl/workbook.xml','<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+sheets.map((s,i)=>'<sheet name="'+xml_(s.name)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets></workbook>');
  add('xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+sheets.map((s,i)=>'<Relationship Id="rId'+(i+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join('')+'<Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  add('xl/styles.xml','<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FF20364F"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDCE8F6"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
  sheets.forEach((s,i)=>add('xl/worksheets/sheet'+(i+1)+'.xml',xlsxSheet_(s.rows,s.widths,s.textColumns)));
  return {filename,base64:Utilities.base64Encode(Utilities.zip(files,filename).getBytes())};
}
function importAdmin_(token){const profile=auth_(token);if(!profile.admin)throw Error('Chỉ Admin được sử dụng chức năng này.');return profile;}
function ecodeImportTemplate(token){
  importAdmin_(token);
  return xlsxFile_([
    {name:'Ecode',widths:[30,38,22,34,22],textColumns:true,rows:[['Ecode','Tên vé','HSD','Trung tâm','Đã dùng']]},
    {name:'Hướng dẫn',widths:[30,100],rows:[['Nội dung','Hướng dẫn'],['Nhập dữ liệu','Điền vào sheet Ecode, mỗi dòng một mã. Không đổi tiêu đề.'],['Ecode','Định dạng ô Text trước khi nhập để giữ số 0 đầu. Mỗi mã duy nhất.'],['Tên vé','Khớp tên vé có Loại = Ecode trong sheet Loại vé.'],['HSD','Dùng ngày Excel hoặc văn bản dd/MM/yyyy, yyyy-MM-dd.'],['Trung tâm','Để trống dùng mọi trung tâm; nhiều trung tâm phân cách dấu phẩy.'],['Đã dùng','Để trống cho mã mới; Đã sử dụng nếu là mã đã dùng.'],['Giới hạn','Tối đa 2000 mã mỗi file, định dạng .xlsx, dung lượng tối đa 2 MB.'],['Ghi dữ liệu','Chỉ thêm dòng mới sau khi xem trước và xác nhận. Không ghi đè mã cũ.']]}
  ],'Mau-import-Ecode.xlsx');
}
function importRows_(request){
  if(!request||!Array.isArray(request.rows)||!request.rows.length||request.rows.length>2000)throw Error('File cần có từ 1 đến 2000 dòng dữ liệu.');
  return request.rows.map((r,i)=>{
    if(!r||typeof r!=='object')throw Error('Dữ liệu nhập không hợp lệ.');
    const fields=['code','name','expiry','center','status'];fields.forEach(k=>{if(typeof r[k]!=='string'||r[k].length>1000)throw Error('Dòng '+(i+2)+': dữ liệu ô không hợp lệ hoặc quá dài.');});
    return {row:Number.isInteger(r.row)&&r.row>=2?r.row:i+2,code:str_(r.code),name:str_(r.name),expiry:str_(r.expiry),center:str_(r.center),status:str_(r.status),errors:Array.isArray(r.errors)?r.errors.map(str_).slice(0,10):[]};
  });
}
function validateImport_(rows,table){
  const existing=new Set(table.rows.map(r=>str_(r.Ecode))),historical=new Set(activeHistory_().flatMap(r=>str_(r.Ecode).split('\n').filter(Boolean)));
  const reserved=new Set(importLedger_().rows.filter(r=>str_(r['Trạng thái'])!=='Đã xóa').map(r=>str_(r.Ecode)));
  const tickets=new Set(catalog_().filter(t=>t.ecode).map(t=>t.name)),centers=new Set(users_().rows.map(r=>str_(r['Trung tâm'])).filter(c=>c.toLowerCase()!=='admin')),counts=new Map();
  rows.forEach(r=>counts.set(r.code,(counts.get(r.code)||0)+1));
  return rows.map(r=>{
    const errors=r.errors.slice(),end=expiry_(r.expiry),list=[...new Set(r.center.split(',').map(str_).filter(Boolean))],status=r.status.toLowerCase();
    if(!r.code)errors.push('Thiếu Ecode');
    else if(/[\n\r,;]/.test(r.code))errors.push('Ecode không được chứa xuống dòng, dấu phẩy hoặc chấm phẩy');
    if(counts.get(r.code)>1)errors.push('Mã trùng trong file');
    if(existing.has(r.code))errors.push('Mã đã có trong sheet Ecode');
    else if(historical.has(r.code))errors.push('Mã đã có lịch sử sử dụng');
    else if(reserved.has(r.code))errors.push('Mã thuộc lô nhập chưa được xóa hoàn tất');
    if(!tickets.has(r.name))errors.push('Tên vé không tồn tại hoặc không có Loại Ecode');
    if(!end)errors.push('HSD không hợp lệ');
    const unknown=list.filter(c=>!centers.has(c));if(unknown.length)errors.push('Trung tâm không tồn tại: '+unknown.join(', '));
    if(status&&!['đã sử dụng','chưa sử dụng'].includes(status))errors.push('Đã dùng chỉ nhận Đã sử dụng hoặc để trống');
    return {row:r.row,code:r.code,name:r.name,expiry:end||r.expiry,center:list.join(','),status:status==='đã sử dụng'?'Đã sử dụng':'',errors,warning:end&&end<day_(new Date())?'Mã đã hết hạn':'',valid:!errors.length};
  });
}
function previewEcodeImport(token,request){
  importAdmin_(token);const rows=validateImport_(importRows_(request),ecodeTable_());
  return {total:rows.length,valid:rows.filter(r=>r.valid).length,invalid:rows.filter(r=>!r.valid).length,rows};
}
const IMPORT_HEADERS=['Lô nhập','Thời gian','Admin','Tên file','Ecode','Tên vé','HSD','Trung tâm','Đã dùng lúc nhập','Trạng thái'];
function importLedger_(){
  const book=book_();let sheet=book.getSheetByName('Nhật ký nhập Ecode');
  if(!sheet){sheet=book.insertSheet('Nhật ký nhập Ecode');sheet.appendRow(IMPORT_HEADERS);sheet.setFrozenRows(1);}
  return table_('Nhật ký nhập Ecode',IMPORT_HEADERS);
}
function ensureImportLedger_(id,intent,rows){
  const ledger=importLedger_(),present=new Set(ledger.rows.filter(r=>str_(r['Lô nhập'])===id).map(r=>str_(r.Ecode)));
  const missing=rows.filter(r=>!present.has(r.code));if(!missing.length)return;
  const values=missing.map(r=>[id,new Date(intent.created).toISOString(),intent.user,intent.filename||'',r.code,r.name,expiry_(r.expiry),[...new Set(r.center.split(',').map(str_).filter(Boolean))].join(','),r.status.toLowerCase()==='đã sử dụng'?'Đã sử dụng':'','Đã nhập']);
  const start=ledger.sheet.getLastRow()+1;ledger.sheet.getRange(start,1,values.length,IMPORT_HEADERS.length).setNumberFormat('@');
  ledger.sheet.getRange(start,1,values.length,IMPORT_HEADERS.length).setValues(values.map(r=>r.map(v=>/^[=+\-@]/.test(v)?"'"+v:v)));SpreadsheetApp.flush();
}
function listEcodeImports(token){
  importAdmin_(token);const ledger=importLedger_(),codes=ecodeTable_().rows,used=new Set(activeHistory_().flatMap(r=>str_(r.Ecode).split('\n').filter(Boolean)));
  codes.filter(alreadyUsed_).forEach(r=>used.add(str_(r.Ecode)));
  const groups=new Map();ledger.rows.forEach(r=>{const id=str_(r['Lô nhập']);if(!id)return;if(!groups.has(id))groups.set(id,{id,time:str_(r['Thời gian']),user:str_(r.Admin),filename:str_(r['Tên file']),count:0,used:0,deleted:true});const group=groups.get(id);group.count++;if(used.has(str_(r.Ecode)))group.used++;if(str_(r['Trạng thái'])!=='Đã xóa')group.deleted=false;});
  return [...groups.values()].reverse();
}
function deleteEcodeImport(token,id){
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    importAdmin_(token);id=str_(id);const ledger=importLedger_(),entries=ledger.rows.filter(r=>str_(r['Lô nhập'])===id);
    if(!entries.length)throw Error('Không tìm thấy lô nhập.');
    if(entries.every(r=>str_(r['Trạng thái'])==='Đã xóa'))return {count:0,alreadyDeleted:true};
    const table=ecodeTable_(),used=new Set(activeHistory_().flatMap(r=>str_(r.Ecode).split('\n').filter(Boolean))),targets=[];
    const active=entries.filter(r=>str_(r['Trạng thái'])!=='Đã xóa');
    active.forEach(entry=>{
      const code=str_(entry.Ecode),matches=table.rows.filter(r=>str_(r.Ecode)===code);
      if(used.has(code)||matches.some(alreadyUsed_))throw Error('Không thể xóa lô: mã '+code+' đã được sử dụng.');
      if(matches.length>1)throw Error('Không thể xóa lô: mã '+code+' đang bị trùng trong Sheet.');
      if(!matches.length)return;
      const current=matches[0];
      if(str_(current['Tên vé'])!==str_(entry['Tên vé'])||expiry_(current.HSD)!==expiry_(entry.HSD)||str_(current['Trung tâm'])!==str_(entry['Trung tâm'])||str_(current['Đã dùng'])!==str_(entry['Đã dùng lúc nhập']))throw Error('Không thể xóa: dữ liệu mã '+code+' đã được sửa sau khi nhập.');
      targets.push(current.row);
    });
    // Delete from bottom to top so row shifts cannot target another code.
    const sorted=[...new Set(targets)].sort((a,b)=>a-b),ranges=[];
    sorted.forEach(row=>{const previous=ranges[ranges.length-1];if(previous&&previous.start+previous.count===row)previous.count++;else ranges.push({start:row,count:1});});
    ranges.reverse().forEach(r=>table.sheet.deleteRows(r.start,r.count));SpreadsheetApp.flush();
    let col=ledger.head.indexOf('Trạng thái')+1,letter='';while(col>0){col--;letter=String.fromCharCode(65+col%26)+letter;col=Math.floor(col/26);}
    ledger.sheet.getRangeList(active.map(r=>letter+r.row)).setValue('Đã xóa');SpreadsheetApp.flush();
    const store=PropertiesService.getScriptProperties(),key='ecode-import:'+id,receipt=store.getProperty(key);
    if(receipt){const data=JSON.parse(receipt);data.deleted=true;store.setProperty(key,JSON.stringify(data));}
    return {count:sorted.length,alreadyDeleted:false};
  }finally{lock.releaseLock();}
}
function importEcodes(token,request){
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const profile=importAdmin_(token),rows=importRows_(request),id=str_(request.id);
    if(!/^[a-zA-Z0-9-]{16,80}$/.test(id))throw Error('Mã lần nhập không hợp lệ.');
    const hash=digest_(JSON.stringify(rows)),store=PropertiesService.getScriptProperties(),key='ecode-import:'+id;
    const saved=store.getProperty(key),receipt=saved?JSON.parse(saved):null;
    if(receipt&&(receipt.user!==profile.user||receipt.hash!==hash))throw Error('Mã lần nhập đã được sử dụng cho dữ liệu khác.');
    if(receipt&&receipt.deleted)throw Error('Lô nhập này đã bị xóa. Chọn lại file để tạo lô nhập mới.');
    if(receipt&&receipt.done)return {id,count:receipt.count,alreadyImported:true};
    const table=ecodeTable_(),fields=['Ecode','Tên vé','HSD','Trung tâm','Đã dùng'];
    if(receipt){
      const same=rows.every((r,i)=>{
        const current=table.rows.find(x=>x.row===receipt.start+i);if(!current)return false;
        const expected=[r.code,r.name,expiry_(r.expiry),[...new Set(r.center.split(',').map(str_).filter(Boolean))].join(','),r.status.toLowerCase()==='đã sử dụng'?'Đã sử dụng':''];
        return fields.every((f,j)=>str_(current[f])===expected[j]);
      });
      if(same){ensureImportLedger_(id,receipt,rows);receipt.done=true;store.setProperty(key,JSON.stringify(receipt));return {id,count:receipt.count,alreadyImported:true};}
    }
    const validated=validateImport_(rows,table),invalid=validated.filter(r=>!r.valid);
    if(invalid.length)throw Error('Chưa nhập dữ liệu: '+invalid.length+' dòng lỗi. Dòng '+invalid[0].row+': '+invalid[0].errors.join('; '));
    const start=table.sheet.getLastRow()+1;
    const intent={user:profile.user,hash,count:validated.length,start,done:false,created:Date.now(),filename:str_(request.filename).slice(0,200)};store.setProperty(key,JSON.stringify(intent));
    const values=validated.map(r=>{
      const data={'Ecode':r.code,'Tên vé':r.name,'HSD':r.expiry,'Trung tâm':r.center,'Đã dùng':r.status};
      return table.head.map(h=>{const v=data[h]||'';return /^[=+\-@]/.test(v)?"'"+v:v;});
    });
    table.sheet.getRange(start,1,values.length,table.head.length).setNumberFormat('@');
    table.sheet.getRange(start,1,values.length,table.head.length).setValues(values);SpreadsheetApp.flush();
    ensureImportLedger_(id,intent,rows);
    intent.done=true;store.setProperty(key,JSON.stringify(intent));
    // Keep recent receipts for safe retries without filling Script Properties indefinitely.
    Object.entries(store.getProperties()).forEach(([k,v])=>{if(k.startsWith('ecode-import:')){try{const old=JSON.parse(v);if(old.created<Date.now()-30*86400000)store.deleteProperty(k);}catch(e){}}});
    return {id,count:validated.length,alreadyImported:false};
  }finally{lock.releaseLock();}
}
const CANCEL_HEADERS=['Bill','Thời gian hủy','Admin','Trung tâm','Lý do','Trạng thái'];
function cancellationLog_(create){
  const book=book_();let sheet=book.getSheetByName('Hủy bill');
  if(!sheet&&!create)return {sheet:null,head:CANCEL_HEADERS,rows:[]};
  if(!sheet){sheet=book.insertSheet('Hủy bill');sheet.appendRow(CANCEL_HEADERS);sheet.setFrozenRows(1);}
  return table_('Hủy bill',CANCEL_HEADERS);
}
function canceledIds_(){return new Set(cancellationLog_(false).rows.map(r=>str_(r.Bill)));}
function activeHistory_(rows){const canceled=canceledIds_();return (rows||log_().rows).filter(r=>!canceled.has(str_(r.Bill)));}
function displayBillCode_(id){return 'MDC'+String(id).replace(/[^a-zA-Z0-9]/g,'').slice(0,8).toUpperCase();}
function searchCancelableBills(token,filters){
  importAdmin_(token);filters=filters||{};const query=str_(filters.query).replace(/^#/,'').toUpperCase(),center=str_(filters.center),status=str_(filters.status);
  const rows=log_().rows,canceled=cancellationLog_(false).rows,audit=new Map(canceled.map(r=>[str_(r.Bill),r]));
  const grouped=new Map();rows.forEach(r=>{const id=str_(r.Bill);if(!grouped.has(id))grouped.set(id,[]);grouped.get(id).push(r);});
  const matches=[...grouped.entries()].reverse().filter(([id,list])=>(!center||str_(list[0]['Trung tâm'])===center)&&(!query||displayBillCode_(id).includes(query)||id.toUpperCase().includes(query))&&(status==='canceled'?audit.has(id):status==='active'?!audit.has(id):true));
  const offset=Math.max(0,Math.floor(Number(filters.offset)||0));
  return {total:matches.length,offset,history:matches.slice(offset,offset+50).map(([id,list])=>{const b=bill_(list),r=audit.get(id);return {...b,cancelled:!!r,cancellation:r?{time:str_(r['Thời gian hủy']),user:str_(r.Admin),reason:str_(r['Lý do']),pending:str_(r['Trạng thái'])!=='Đã hủy'}:null};})};
}
function cancelBill(token,id,reason){
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const admin=importAdmin_(token);id=str_(id);reason=str_(reason).slice(0,500)||'Admin hủy bill';
    const history=log_().rows,rows=history.filter(r=>str_(r.Bill)===id);if(!rows.length)throw Error('Không tìm thấy bill.');
    const ledger=cancellationLog_(true),existing=ledger.rows.find(r=>str_(r.Bill)===id);
    if(existing&&str_(existing['Trạng thái'])==='Đã hủy')return {id,alreadyCanceled:true,restored:0};
    const codes=new Set(rows.flatMap(r=>str_(r.Ecode).split('\n').filter(Boolean))),table=codes.size?ecodeTable_():null;
    if(table){for(const code of codes){if(table.rows.filter(r=>str_(r.Ecode)===code).length>1)throw Error('Mã '+code+' bị trùng trong sheet Ecode. Kiểm tra dữ liệu trước khi hủy.');}}
    let auditRow=existing?existing.row:ledger.sheet.getLastRow()+1;
    if(!existing){
      const values=[id,new Date().toISOString(),admin.user,str_(rows[0]['Trung tâm']),reason,'Đang hủy'];
      ledger.sheet.getRange(auditRow,1,1,CANCEL_HEADERS.length).setNumberFormat('@');
      ledger.sheet.getRange(auditRow,1,1,CANCEL_HEADERS.length).setValues([values.map(v=>/^[=+\-@]/.test(v)?"'"+v:v)]);SpreadsheetApp.flush();
    }
    // Exclude the canceled bill, then preserve any code consumed by a newer active bill.
    const otherUsed=new Set(activeHistory_(history).flatMap(r=>str_(r.Ecode).split('\n').filter(Boolean)));
    let restored=0;
    if(table){
      let column=table.head.indexOf('Đã dùng')+1,letter='';while(column>0){column--;letter=String.fromCharCode(65+column%26)+letter;column=Math.floor(column/26);}
      const clear=[],keep=[];table.rows.filter(r=>codes.has(str_(r.Ecode))).forEach(r=>{if(otherUsed.has(str_(r.Ecode)))keep.push(letter+r.row);else clear.push(letter+r.row);});
      if(clear.length)table.sheet.getRangeList(clear).setValue('');
      if(keep.length)table.sheet.getRangeList(keep).setValue('Đã sử dụng');
      restored=clear.length;SpreadsheetApp.flush();
    }
    ledger.sheet.getRange(auditRow,ledger.head.indexOf('Trạng thái')+1).setValue('Đã hủy');SpreadsheetApp.flush();
    return {id,alreadyCanceled:false,restored};
  }finally{lock.releaseLock();}
}
function redeem(token, request) {
  const lock=LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const p=auth_(token), center=p.admin?str_(request.center):p.center;
    if(!center || center.toLowerCase()==='admin') throw Error('Vui lòng chọn trung tâm sử dụng.');
    if(!users_().rows.some(r=>str_(r['Trung tâm'])===center)) throw Error('Trung tâm không hợp lệ.');
    const id=str_(request.id); if(!/^[a-zA-Z0-9-]{16,80}$/.test(id)) throw Error('Mã giao dịch không hợp lệ.');
    const history=log_(), old=history.rows.filter(r=>str_(r.Bill)===id);
    if(old.length) { if(old[0].User!==p.user) throw Error('Mã giao dịch đã tồn tại.');if(canceledIds_().has(id))throw Error('Bill đã hủy. Tạo phiếu mới để sử dụng vé.');const saved=bill_(old);markCodesUsed_(saved.items);return saved; }
    if(!Array.isArray(request.items)||!request.items.length) throw Error('Chưa chọn vé.');
    if(request.items.length!==1) throw Error('Mỗi bill chỉ được sử dụng một loại vé.');
    const catalog=catalog_(), needsCodes=request.items.some(item=>catalog.some(t=>t.name===item.name&&t.ecode));
    const codeTable=needsCodes?ecodeTable_():null,codes=codeTable?codeTable.rows:[];
    const used=new Set(activeHistory_(history.rows).flatMap(r=>str_(r.Ecode).split('\n').filter(Boolean))), seen=new Set(), names=new Set(), items=[];
    request.items.forEach(item=>{
      const t=catalog.find(t=>t.name===item.name); if(!t||names.has(t.name))throw Error('Loại vé không hợp lệ hoặc bị trùng.'); names.add(t.name);
      if(!t.available)throw Error(t.unavailableReason);
      let count=Number(item.quantity), list=[];
      if(t.ecode) {
        list=String(item.codes||'').split(/[\n,;]+/).map(str_).filter(Boolean);
        if(!list.length||list.length>500)throw Error(t.name+': cần nhập từ 1 đến 500 mã.');
        list.forEach(code=>{
          if(seen.has(code))throw Error('Mã nhập trùng: '+code);seen.add(code);
          const matches=codes.filter(r=>str_(r.Ecode)===code);
          if(matches.length!==1) throw Error('Mã không tồn tại hoặc bị trùng trong dữ liệu: '+code);
          const r=matches[0]; if(str_(r['Tên vé'])!==t.name) throw Error('Mã không thuộc vé '+t.name+': '+code);
          if(!centerAllowed_(r['Trung tâm'],center)) throw Error('Mã không thuộc trung tâm: '+code);
          const end=expiry_(r.HSD); if(!end) throw Error('HSD không hợp lệ: '+code);
          if(end<day_(new Date()))throw Error('Mã đã hết hạn: '+code);
          if(used.has(code)||alreadyUsed_(r)) throw Error('Mã đã sử dụng: '+code);
        });count=list.length;
      } else {
        if(!Number.isInteger(count)||count<1||count>500)throw Error('Số lượng phải từ 1 đến 500.');
        if(count>5&&request.confirmLargeQuantity!==true)throw Error('Bạn vui lòng check kỹ số lượng trước khi bấm');
      }
      items.push({name:t.name,quantity:count,codes:list});
    });
    const now=new Date(), values=items.map(i=>[id,now,center,p.user,i.name,i.quantity,i.codes.join('\n')]);
    const start=history.sheet.getLastRow()+1;
    // Plain text prevents codes/user-controlled labels being interpreted as spreadsheet formulas.
    history.sheet.getRange(start,1,values.length,7).setNumberFormat('@');
    history.sheet.getRange(start,1,values.length,7).setValues(values.map(r=>r.map((v,j)=>j===1?Utilities.formatDate(now,ZONE,"yyyy-MM-dd'T'HH:mm:ssXXX"):typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v)));
    SpreadsheetApp.flush();
    markCodesUsed_(items,codeTable);
    return {id,time:now.toISOString(),center,user:p.user,items};
  } finally {lock.releaseLock();}
}
function bill_(rows) {const r=rows[0]; return {id:str_(r.Bill),time:new Date(r['Thời gian']).toISOString(),center:str_(r['Trung tâm']),user:str_(r.User),items:rows.map(x=>({name:str_(x['Tên vé']),quantity:Number(x['Số lượng']),codes:str_(x.Ecode).split('\n').filter(Boolean)}))};}
function report(token, filters) {
  const p=auth_(token); filters=filters||{};const from=str_(filters.from)||day_(new Date()),to=str_(filters.to)||from;
  if(!/^\d{4}-\d{2}-\d{2}$/.test(from)||!/^\d{4}-\d{2}-\d{2}$/.test(to)||from>to)throw Error('Khoảng ngày không hợp lệ.');
  const rows=activeHistory_().filter(r=>{const d=day_(r['Thời gian']);return d>=from&&d<=to&&(p.admin?(!filters.center||str_(r['Trung tâm'])===filters.center):str_(r['Trung tâm'])===p.center);});
  const groups={};rows.forEach(r=>{const k=str_(r['Trung tâm'])+'\u0000'+str_(r['Tên vé']);if(!groups[k])groups[k]={center:str_(r['Trung tâm']),name:str_(r['Tên vé']),quantity:0};groups[k].quantity+=Number(r['Số lượng']);});
  const ids=[...new Set(rows.map(r=>str_(r.Bill)))];
  return {total:rows.reduce((a,r)=>a+Number(r['Số lượng']),0),bills:ids.length,ecodes:rows.reduce((a,r)=>a+str_(r.Ecode).split('\n').filter(Boolean).length,0),groups:Object.values(groups),history:ids.slice(-100).reverse().map(id=>bill_(rows.filter(r=>str_(r.Bill)===id)))};
}
function changePassword(token, current, next, target) {
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try { const p=auth_(token),t=users_(),self=t.rows.find(r=>str_(r.User)===p.user);
    if(!pass_(current,self.Pass))throw Error('Mật khẩu hiện tại không đúng.');
    if(typeof next!=='string'||next.length<8||next.length>128)throw Error('Mật khẩu mới cần 8–128 ký tự.');
    target=str_(target)||p.user; if(target!==p.user&&!p.admin)throw Error('Không có quyền đổi mật khẩu tài khoản khác.');
    const matches=t.rows.filter(r=>str_(r.User)===target);if(matches.length!==1)throw Error('Tài khoản không hợp lệ.');
    t.sheet.getRange(matches[0].row,t.head.indexOf('Pass')+1).setValue(hashed_(next));
    if(target===p.user)logout(token); return {relogin:target===p.user};
  } finally {lock.releaseLock();}
}
