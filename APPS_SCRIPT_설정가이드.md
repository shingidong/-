# Google Apps Script 설정 가이드

## 1단계: 새 Google Apps Script 프로젝트 만들기

1. [script.google.com](https://script.google.com) 접속
2. **새 프로젝트** 클릭
3. 프로젝트 이름을 "설문조사 응답 수집"으로 변경

## 2단계: 코드 붙여넣기

기본 `Code.gs` 파일의 내용을 모두 지우고, 아래 코드를 붙여넣으세요:

```javascript
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    if (!ss) {
      ss = SpreadsheetApp.create('설문조사 응답');
    }
    
    var sheet = ss.getSheetByName('응답');
    
    if (!sheet) {
      sheet = ss.insertSheet('응답');
      // 헤더 행 만들기
      var headers = ['타임스탬프'];
      var words = ['갈등','결과','말살','불복','갈증','설계','발동','물건','일시','활보','발전','열기','절도','출고','불소','팔경','물질','출발'];
      words.forEach(function(w) {
        headers.push(w + '_발음');
        headers.push(w + '_움직임');
        headers.push(w + '_조음기관');
      });
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }
    
    // 데이터 행 만들기
    var row = [data.timestamp];
    var words = ['갈등','결과','말살','불복','갈증','설계','발동','물건','일시','활보','발전','열기','절도','출고','불소','팔경','물질','출발'];
    words.forEach(function(w) {
      var resp = data.responses[w];
      row.push(resp ? resp.q1_발음 : '');
      row.push(resp ? resp.q2_움직임 : '');
      row.push(resp ? resp.q3_조음기관 : '');
    });
    
    sheet.appendRow(row);
    
    return ContentService
      .createTextOutput(JSON.stringify({status: 'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({status: 'error', message: err.toString()}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService
    .createTextOutput('설문조사 응답 수집 서버가 작동 중입니다.')
    .setMimeType(ContentService.MimeType.TEXT);
}
```

## 3단계: 스프레드시트 연결

1. Apps Script 편집기에서 좌측의 **서비스** 옆 **+** 클릭
2. **Google Sheets API** 추가
3. 또는, 먼저 Google Sheets에서 새 스프레드시트를 만들고:
   - 스프레드시트 상단 메뉴 → **확장 프로그램** → **Apps Script** 로 열면 자동 연결됨 (이 방법 추천!)

## 4단계: 웹 앱으로 배포

1. 상단 **배포** → **새 배포**
2. 유형: **웹 앱** 선택
3. 설정:
   - 설명: "설문조사 응답 수집"
   - 실행 권한: **나** (본인 계정)
   - 액세스 권한: **모든 사용자** (로그인 불필요)
4. **배포** 클릭
5. 표시되는 **웹 앱 URL**을 복사

## 5단계: 설문 웹사이트에 URL 연결

`index.html` 파일 상단의 이 부분을:
```javascript
const SCRIPT_URL = 'YOUR_APPS_SCRIPT_URL_HERE';
```

복사한 URL로 교체:
```javascript
const SCRIPT_URL = 'https://script.google.com/macros/s/여기에_실제_URL/exec';
```

## 완료!

이제 설문을 제출하면 Google Sheets에 자동으로 응답이 쌓입니다.
