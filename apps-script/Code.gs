// 새 비공개 스프레드시트 > 확장 프로그램 > Apps Script에서 붙여넣고 setup을 한 번 실행하세요.
// 배포 > 새 배포 > 웹 앱 > 실행: 나 / 액세스: 모든 사용자. /exec URL을 index.html의 API에 입력하세요.
// 공개 댓글 전용입니다. 시트 자체를 공유하지 마세요. 관리자는 해당 행을 삭제할 수 있습니다.
function setup(){
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const sheet=book.getSheetByName('OJM_comments')||book.insertSheet('OJM_comments');
  if(!sheet.getLastRow())sheet.appendRow(['timestamp','nickname','comment']);
  if(sheet.getRange('A1:C1').getValues()[0].join('|')!=='timestamp|nickname|comment')throw Error('댓글 전용 빈 시트를 사용하세요.');
  PropertiesService.getScriptProperties().setProperty('BOOK',book.getId());
}
function response_(data){return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON)}
function sheet_(){return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('BOOK')).getSheetByName('OJM_comments')}
function recent_(s){
  const n=Math.min(50,s.getLastRow()-1);
  if(n<1)return [];
  return s.getRange(s.getLastRow()-n+1,1,n,3).getValues().reverse().filter(r=>r[0] instanceof Date&&r[2]).map(r=>({at:r[0].getTime(),name:String(r[1]),text:String(r[2])}));
}
function doGet(){try{return response_({ok:true,rows:recent_(sheet_())})}catch(err){return response_({ok:false})}}
function doPost(e){
  const lock=LockService.getScriptLock();
  try{
    if(!e.postData||e.postData.length>2048)throw Error();
    const p=JSON.parse(e.postData.contents);
    const clean=v=>typeof v==='string'?v.replace(/[\x00-\x1f\x7f\u2028\u2029]/g,' ').trim():'';
    const name=clean(p.name)||'익명',text=clean(p.text);
    if(name.length>12||!text||text.length>100||!lock.tryLock(4000))throw Error();
    const s=sheet_(),last=recent_(s)[0];
    if(last&&Date.now()-last.at<1500)throw Error();
    // 입력을 수식이 아닌 일반 텍스트로 저장합니다.
    const literal=v=>"'"+v;
    s.appendRow([new Date(),literal(name),literal(text)]);
    SpreadsheetApp.flush();
    return response_({ok:true,rows:recent_(s)});
  }catch(err){return response_({ok:false})}finally{if(lock.hasLock())lock.releaseLock()}
}