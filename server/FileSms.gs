/**
 * 첨부파일 문자 발송 (대시보드 ②-3) — Apps Script 서버용 추가 코드
 *
 * 설치 (한 번만):
 *  1) 기존 Apps Script 프로젝트에 이 파일 내용을 새 파일(FileSms.gs)로 붙여넣기
 *  2) 기존 doPost 안에서 action 을 나누는 곳에 아래 한 줄 추가
 *       if (data.action === 'sendfilesms') return jsonOut_(handleSendFileSms_(data));
 *     (jsonOut_ 대신 기존 코드가 쓰는 JSON 응답 함수 이름을 쓰세요. 이미 sendlabpending 같은 줄이 있는 곳 바로 옆이 좋습니다.)
 *  3) 스크립트 속성에 SOLAPI_API_KEY / SOLAPI_API_SECRET / SOLAPI_SENDER(등록된 발신번호) 가 있어야 합니다.
 *     이미 혈액검사 문자에 쓰는 이름이 다르면 아래 prop_() 호출의 이름을 그 이름으로 바꾸세요.
 *  4) 배포 > 배포 관리 > 새 버전으로 업데이트 (Drive 권한 승인 창이 한 번 뜹니다)
 *
 * 동작: 파일을 Drive 폴더 '자라다_첨부문자'에 저장 → 링크가 있는 사람만 볼 수 있게 설정 →
 *       문구의 {링크} 자리에 열람 주소를 넣어 LMS 로 발송. (PDF 는 문자에 직접 첨부할 수 없어 링크 방식)
 */
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }

function handleSendFileSms_(d) {
  try {
    var phone = String(d.phone || '').replace(/[^0-9]/g, '').replace(/^82/, '0');
    if (!/^01\d{8,9}$/.test(phone)) return { status: 'error', message: '연락처 형식이 올바르지 않아요' };
    if (!d.dataBase64 || !d.fileName) return { status: 'error', message: '파일이 없어요' };
    if (!/\.(pdf|jpe?g|png)$/i.test(d.fileName)) return { status: 'error', message: 'PDF/JPG/PNG만 보낼 수 있어요' };
    if (String(d.text || '').indexOf('{링크}') < 0) return { status: 'error', message: '문구에 {링크}가 없어요' };

    var folders = DriveApp.getFoldersByName('자라다_첨부문자');
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('자라다_첨부문자');
    var blob = Utilities.newBlob(Utilities.base64Decode(d.dataBase64), d.mime || 'application/octet-stream',
      Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd_HHmm') + '_' + String(d.name || '') + '_' + d.fileName);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var link = file.getUrl();

    var text = String(d.text).replace(/\{링크\}/g, link);
    var res = solapiSendLms_(phone, text);
    if (res.ok) return { status: 'ok', link: link };
    return { status: 'error', message: res.message };
  } catch (err) {
    return { status: 'error', message: String(err && err.message || err) };
  }
}

function solapiSendLms_(to, text) {
  var key = prop_('SOLAPI_API_KEY'), secret = prop_('SOLAPI_API_SECRET'), from = prop_('SOLAPI_SENDER');
  if (!key || !secret || !from) return { ok: false, message: '서버에 솔라피 키/발신번호 설정이 없어요' };
  var date = new Date().toISOString();
  var salt = Utilities.getUuid().replace(/-/g, '');
  var sig = Utilities.computeHmacSha256Signature(date + salt, secret)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
  var r = UrlFetchApp.fetch('https://api.solapi.com/messages/v4/send', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'HMAC-SHA256 apiKey=' + key + ', date=' + date + ', salt=' + salt + ', signature=' + sig },
    payload: JSON.stringify({ message: { to: to, from: from, text: text, type: 'LMS', subject: '삼성자라다 소아청소년과' } })
  });
  var code = r.getResponseCode();
  return code >= 200 && code < 300 ? { ok: true } : { ok: false, message: 'Solapi ' + code + ' ' + r.getContentText().slice(0, 120) };
}
