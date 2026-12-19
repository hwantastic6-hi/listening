/**
 * 이니쌤 듣기 — 구글 시트 연결용 Apps Script  ♥BY 이니쌤♥
 * 1) 새 구글 시트를 만들고 [확장 프로그램 > Apps Script]에 이 코드를 붙여 넣기
 * 2) setup 함수를 한 번 실행 (시트 탭 '학생명단', '듣기결과' 생성)
 * 3) [배포 > 새 배포 > 웹 앱], 실행: 나, 액세스: 모든 사용자 → 배포
 * 4) 나온 웹 앱 주소를 index.html 맨 위 SCRIPT_URL = "" 따옴표 안에 붙여 넣기
 */
function setup(){
  const ss=SpreadsheetApp.getActive();
  if(!ss.getSheetByName('학생명단')){
    const first=ss.getSheets()[0];
    if(first.getLastRow()<=1){ first.setName('학생명단'); first.getRange(1,1,1,3).setValues([['이름','PIN','반']]); }
    else ss.insertSheet('학생명단').appendRow(['이름','PIN','반']);
  }
  ss.getSheetByName('학생명단').getRange('B:B').setNumberFormat('@');
  if(!ss.getSheetByName('듣기결과')) ss.insertSheet('듣기결과').appendRow(['제출시각','이름','반','회차','정답 수','점수(100점)','틀린 번호','학생 답안(1~17번)']);
}
function doPost(e){
  const p=JSON.parse(e.postData.contents);
  const ss=SpreadsheetApp.getActive();
  if(p.action==='login'){
    const rows=ss.getSheetByName('학생명단').getDataRange().getValues().slice(1);
    const r=rows.find(x=>String(x[0]).trim()===p.name && String(x[1]).padStart(4,'0')===p.pin);
    return out(r?{ok:true,cls:r[2]||''}:{ok:false,error:'nouser'});
  }
  if(p.action==='result'){
    ss.getSheetByName('듣기결과').appendRow([new Date(p.date),p.name,p.cls,p.examName,p.correct+'/17',p.score,p.wrong,"'"+p.answers]);
    return out({ok:true});
  }
  return out({ok:false});
}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
