# Google Apps Script 설정 가이드

## 1단계: 스프레드시트에서 Apps Script 열기

**반드시 이 방법으로 여세요.** script.google.com에서 직접 만들면 시트에 연결되지 않습니다.

1. Google Sheets에서 새 스프레드시트 만들기
2. 상단 메뉴 → **확장 프로그램** → **Apps Script**

## 2단계: 코드 붙여넣기

기본 `Code.gs` 내용을 모두 지우고 아래 코드를 붙여넣으세요:

```javascript
var WORDS = ['갈등','결과','말살','불복','갈증','설계','발동','물건','일시','활보',
             '발전','열기','절도','출고','불소','팔경','물질','출발'];

var OPTIONS = [
  ['예사소리로 발음','된소리로 발음','판단하기 어려움'],
  ['앞쪽 혀 접촉이 다음 자음까지 이어짐','혀가 떨어졌다가 앞쪽에 다시 닿음',
   '혀가 뒤쪽으로 이동함','입술을 주로 움직이고 혀 움직임은 적음','판단하기 어려움'],
  ['혀끝·혓날 (윗니·잇몸 부근)','혀몸 뒤쪽 (입천장 뒤쪽)','입술','판단하기 어려움']
];

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('응답');
  if (!sheet) {
    sheet = ss.insertSheet('응답');
    var headers = ['타임스탬프'];
    WORDS.forEach(function(w) {
      headers.push(w + '_발음', w + '_움직임', w + '_조음기관');
    });
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// 설문 페이지는 선택지 번호만 보냅니다: "0,1,3|2,0,1|..."
function saveIndexed_(packed, stamp) {
  var groups = String(packed).split('|');
  if (groups.length !== WORDS.length) {
    throw new Error('단어 개수가 맞지 않습니다: ' + groups.length);
  }
  var row = [stamp || new Date().toISOString()];
  groups.forEach(function(g) {
    var idx = g.split(',');
    for (var q = 0; q < 3; q++) {
      var i = parseInt(idx[q], 10);
      row.push(isNaN(i) ? '' : (OPTIONS[q][i] || ''));
    }
  });
  getSheet_().appendRow(row);
}

function reply_(e, obj) {
  var json = JSON.stringify(obj);
  if (e && e.parameter && e.parameter.cb) {
    return ContentService
      .createTextOutput(e.parameter.cb + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.a) {
      saveIndexed_(e.parameter.a, e.parameter.t);
      return reply_(e, { status: 'ok' });
    }
    return reply_(e, { status: 'ready' });
  } catch (err) {
    return reply_(e, { status: 'error', message: String(err) });
  }
}

function doPost(e) {
  try {
    if (e && e.parameter && e.parameter.a) {
      saveIndexed_(e.parameter.a, e.parameter.t);
      return reply_(e, { status: 'ok' });
    }
    var data = JSON.parse((e && e.postData && e.postData.contents) || '');
    var row = [data.timestamp || new Date().toISOString()];
    WORDS.forEach(function(w) {
      var r = data.responses ? data.responses[w] : null;
      row.push(r ? r['q1_발음'] : '', r ? r['q2_움직임'] : '', r ? r['q3_조음기관'] : '');
    });
    getSheet_().appendRow(row);
    return reply_(e, { status: 'ok' });
  } catch (err) {
    return reply_(e, { status: 'error', message: String(err) });
  }
}
```

## 3단계: 편집기에서 한 번 실행해 권한 승인 ★ 가장 중요

**배포만으로는 권한이 부여되지 않습니다.** 이 단계를 건너뛰면 요청이 전부
권한 승인 화면으로 넘어가고, 스크립트는 실행조차 되지 않습니다.
시트가 계속 비어 있는 원인이 대부분 이것입니다.

아래 함수를 코드 맨 아래에 추가하세요:

```javascript
function 연결테스트() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('스프레드시트에 연결되지 않았습니다. 1단계 방법으로 다시 만드세요.');
  }
  getSheet_();
  Logger.log('연결 성공: ' + ss.getName() + ' / ' + ss.getUrl());
}
```

1. 편집기 상단 함수 선택 드롭다운에서 **`연결테스트`** 선택
2. **▷ 실행** 클릭
3. 권한 요청 팝업 → **권한 검토**
4. 계정 선택
5. "이 앱은 확인되지 않았습니다" → **고급** → **(안전하지 않음) 프로젝트로 이동**
6. **허용**

### 성공 확인

스프레드시트를 열어보세요. **`응답` 탭이 새로 생기고 헤더 행이 채워져 있으면 성공입니다.**

- 아무것도 안 생겼다면 → 권한 승인이 끝나지 않았습니다
- `스프레드시트에 연결되지 않았습니다` 오류 → 스크립트가 시트에 연결돼 있지 않습니다.
  1단계 방법(**시트 → 확장 프로그램 → Apps Script**)으로 처음부터 다시 만드세요

> 데이터는 `시트1`이 아니라 **`응답` 탭**에 쌓입니다. 탭을 확인하세요.

## 4단계: 웹 앱으로 배포

1. 상단 **배포** → **새 배포**
2. 유형: **웹 앱**
3. 설정 — **이 두 개가 핵심입니다**:
   - 실행 권한: **나**
   - 액세스 권한: **모든 사용자**
4. **배포** 클릭
5. 권한 승인 팝업이 나오면 **반드시 허용**
   - "이 앱은 확인되지 않았습니다" 경고가 나오면
     → **고급** → **(안전하지 않음) 프로젝트로 이동**
6. **웹 앱 URL** 복사

> 액세스 권한이 "모든 사용자"가 아니면 요청이 Google 로그인 페이지로 넘어가면서
> 저장이 조용히 실패합니다. 데이터가 안 들어오는 가장 흔한 원인입니다.

## 5단계: URL 확인

브라우저에 웹 앱 URL을 그대로 붙여넣어 보세요.

- `{"status":"ready"}` 가 보이면 → 정상 ✅
- 로그인 화면이 나오면 → 4단계의 액세스 권한을 다시 확인

## 6단계: 설문 페이지에 URL 연결

`index.html` 상단의 이 줄을 복사한 URL로 교체:

```javascript
const SCRIPT_URL = 'https://script.google.com/macros/s/여기에_실제_URL/exec';
```

## 코드를 수정했다면

**배포 → 배포 관리 → 연필(수정) → 버전: "새 버전" → 배포**

이렇게 해야 변경 내용이 반영됩니다. URL은 그대로 유지됩니다.

## 문제가 생기면

설문 페이지에서 브라우저 개발자 도구(F12) → **Console** 탭을 확인하세요.
이제 실패하면 Apps Script가 보낸 실제 오류 메시지가 그대로 찍힙니다.

Apps Script 편집기의 **실행** 메뉴(왼쪽 시계 아이콘)에서도 서버 측 로그를 볼 수 있습니다.
