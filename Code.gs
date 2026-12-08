// MKFC 라인업 v2 — Apps Script
// 팀 비밀번호: 따옴표 안에 넣으면 PIN을 아는 사람만 수정 가능 (예: '1234')
var PIN = '';

var P_HEAD = ['id','name','number','mainPos','subPos','captain','stats','updatedAt'];
var M_HEAD = ['id','json','updatedAt'];
var PH_HEAD = ['id','data','updatedAt'];

function doGet(e){
  if(e && e.parameter && e.parameter.photos) return out_(readPhotos_());
  return out_(readAll_());
}

function doPost(e){
  var lock = LockService.getScriptLock();
  try{
    lock.waitLock(15000);                       // 동시에 저장해도 한 명씩 처리
    var d = JSON.parse(e.postData.contents);
    if(!d.action) return out_({ok:false, error:'old_client'});
    if(PIN && String(d.pin||'') !== String(PIN)) return out_({ok:false, error:'pin'});
    return out_(handle_(d));
  }catch(err){
    return out_({ok:false, error:String(err)});
  }finally{
    try{ lock.releaseLock(); }catch(x){}
  }
}

function handle_(d){
  var now = Date.now(), s, r;
  if(d.action === 'checkPin') return {ok:true};
  if(d.action === 'setPhoto'){                   // 선수 사진 (작게 줄인 JPEG)
    if(!d.id) return {ok:false, error:'no id'};
    var data = String(d.data || '');
    if(data.length > 48000) return {ok:false, error:'too big'};
    if(data && !/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(data)) return {ok:false, error:'bad image'};
    s = sh_('photos', PH_HEAD); r = findRow_(s, d.id);
    if(!data){ if(r > 0) s.deleteRow(r); return {ok:true}; }
    var prow = [String(d.id), data, now];
    if(r > 0) s.getRange(r,1,1,3).setValues([prow]); else s.appendRow(prow);
    return {ok:true, updatedAt:now};
  }
  if(d.action === 'upsertPlayer'){
    var p = d.player || {};
    if(!p.id) return {ok:false, error:'no id'};
    s = sh_('roster', P_HEAD);
    var no = (p.number==null ? '' : (/^0\d/.test(String(p.number)) ? "'" + p.number : p.number));   // '00' 같은 번호는 글자로
    var row = [String(p.id), safe_(p.name), no, p.mainPos||'', p.subPos||'',
               !!p.captain, JSON.stringify(p.stats||{}), now];
    r = findRow_(s, p.id);
    if(r > 0) s.getRange(r,1,1,row.length).setValues([row]); else s.appendRow(row);
    return {ok:true, updatedAt:now};
  }
  if(d.action === 'deletePlayer'){
    s = sh_('roster', P_HEAD); r = findRow_(s, d.id);
    if(r > 0) s.deleteRow(r);
    return {ok:true};
  }
  if(d.action === 'saveMatch'){
    var m = d.match || {};
    if(!m.id) return {ok:false, error:'no id'};
    s = sh_('matches', M_HEAD); r = findRow_(s, m.id);
    if(r > 0 && !d.force){                       // 다른 사람이 먼저 고쳤는지 확인
      var cur = s.getRange(r,1,1,3).getValues()[0];
      var curAt = Number(cur[2]) || 0;
      if(curAt > (Number(d.base) || 0)){
        var cm = null; try{ cm = JSON.parse(cur[1]); cm.updatedAt = curAt; }catch(x){}
        return {ok:false, error:'conflict', match:cm};
      }
    }
    var mrow = [String(m.id), JSON.stringify(m), now];
    if(r > 0) s.getRange(r,1,1,3).setValues([mrow]); else s.appendRow(mrow);
    return {ok:true, updatedAt:now};
  }
  if(d.action === 'deleteMatch'){
    s = sh_('matches', M_HEAD); r = findRow_(s, d.id);
    if(r > 0) s.deleteRow(r);
    return {ok:true};
  }
  return {ok:false, error:'unknown action'};
}

function readAll_(){
  var roster = [], matches = [];
  rows_(sh_('roster', P_HEAD), P_HEAD.length).forEach(function(r, i){
    if(r[1] === '' || r[1] == null) return;
    var st = null; try{ st = r[6] ? JSON.parse(r[6]) : null; }catch(x){}
    roster.push({ id:String(r[0] || ('p' + i)), name:String(r[1]),
      number:(r[2] === '' ? null : (/^0\d/.test(String(r[2])) ? String(r[2]) : Number(r[2]))), mainPos:String(r[3] || ''), subPos:String(r[4] || ''),
      captain:(r[5] === true || String(r[5]).toUpperCase() === 'TRUE'), stats:st });
  });
  rows_(sh_('matches', M_HEAD), 3).forEach(function(r){
    if(!r[0]) return;
    try{ var m = JSON.parse(r[1]); m.updatedAt = Number(r[2]) || 0; matches.push(m); }catch(x){}
  });
  var ps = sh_('photos', PH_HEAD), plast = ps.getLastRow(), pat = {};
  if(plast >= 2){
    var pids = ps.getRange(2,1,plast-1,1).getValues(), pats = ps.getRange(2,3,plast-1,1).getValues();
    for(var k = 0; k < pids.length; k++) pat[String(pids[k][0])] = Number(pats[k][0]) || 0;
  }
  roster.forEach(function(p){ if(pat[p.id]) p.photoAt = pat[p.id]; });
  var res = {v:2, ok:true, roster:roster, matches:matches, pinRequired:!!PIN};
  if(!matches.length){                           // 예전 버전 데이터 옮겨오기
    var cs = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('config');
    if(cs){ var raw = cs.getRange('A1').getValue(); if(raw){ try{ res.legacyLineup = JSON.parse(raw); }catch(x){} } }
  }
  return res;
}

function readPhotos_(){
  var o = {};
  rows_(sh_('photos', PH_HEAD), 3).forEach(function(r){ if(r[0] && r[1]) o[String(r[0])] = {data:String(r[1]), at:Number(r[2]) || 0}; });
  return {ok:true, photos:o};
}

function sh_(name, head){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(name) || ss.insertSheet(name);
  var h = s.getRange(1,1,1,head.length).getValues()[0];
  if(h.join('|') !== head.join('|')) s.getRange(1,1,1,head.length).setValues([head]);
  return s;
}
function rows_(s, n){ var last = s.getLastRow(); return last < 2 ? [] : s.getRange(2,1,last-1,n).getValues(); }
function findRow_(s, id){
  var last = s.getLastRow(); if(last < 2) return -1;
  var ids = s.getRange(2,1,last-1,1).getValues();
  for(var i = 0; i < ids.length; i++) if(String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}
function safe_(v){ v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function out_(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}