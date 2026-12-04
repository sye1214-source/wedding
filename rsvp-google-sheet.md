# 참석 여부를 구글 시트(엑셀)로 받기

청첩장에서 하객이 「전달하기」를 누르면, 구글 시트에 한 줄씩 자동으로 쌓이게 하는 방법이에요.
구글 시트는 언제든 **파일 → 다운로드 → Microsoft Excel(.xlsx)** 로 엑셀 파일로 받을 수 있어요.

설정은 한 번만 하면 되고, 10분 정도 걸려요. 무료예요.

## 1. 구글 시트 만들기

1. https://sheets.new 에 들어가요(구글 계정 로그인).
2. 왼쪽 위 제목을 `청첩장 참석 여부` 같은 이름으로 바꿔요.

## 2. 스크립트 붙여 넣기

1. 위 메뉴에서 **확장 프로그램 → Apps Script** 를 눌러요.
2. 열린 화면의 코드(`function myFunction() {...}`)를 모두 지우고, 아래 코드를 그대로 붙여 넣어요.
3. 위쪽의 💾(저장) 아이콘을 눌러요.

```javascript
// 청첩장 참석 여부를 이 시트에 한 줄씩 저장해요.
function doPost(e) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = book.getSheetByName('참석여부') || book.insertSheet('참석여부');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['제출 시각', '구분', '성함', '참석 여부', '인원', '식사']);
    sheet.setFrozenRows(1);
  }
  const p = e.parameter || {};
  // 글자 수를 제한하고, 수식으로 해석되지 않게 막아요.
  const clean = v => {
    const s = String(v || '').trim().slice(0, 30);
    return /^[=+\-@]/.test(s) ? "'" + s : s;
  };
  const attending = p.att === '참석';
  sheet.appendRow([
    new Date(),
    clean(p.side),
    clean(p.name),
    attending ? '참석' : '불참',
    attending ? Math.min(10, Math.max(1, Number(p.count) || 1)) : '',
    attending ? clean(p.meal) : ''
  ]);
  return ContentService.createTextOutput('ok');
}
```

## 3. 웹 앱으로 배포하기

1. 오른쪽 위 **배포 → 새 배포** 를 눌러요.
2. 「유형 선택」 옆 ⚙️ 를 눌러 **웹 앱** 을 골라요.
3. 이렇게 설정해요.
   - 다음 사용자 인증 정보로 실행: **나**
   - 액세스 권한이 있는 사용자: **모든 사용자**
4. **배포** 를 누르고, 구글 계정 권한 허용 화면이 나오면 허용해요.
   - 「Google에서 확인하지 않은 앱」이 나오면 **고급 → (프로젝트 이름)(으)로 이동** 을 누르면 돼요. 내가 만든 스크립트라서 나오는 안내예요.
5. 마지막에 나오는 **웹 앱 URL**(`https://script.google.com/macros/s/.../exec`)을 복사해요.

## 4. 청첩장에 연결하기

복사한 웹 앱 URL을 Claude에게 보내 주세요. `index.html` 의 `SHEET_URL` 에 넣어 연결해 드려요.

연결하기 전까지는 지금처럼 신랑·신부에게 문자로 전달하는 방식으로 동작해요.

## 알아 두면 좋은 점

- 시트의 `참석여부` 탭에 제출 시각, 신랑측/신부측, 성함, 참석/불참, 인원, 식사가 한 줄씩 쌓여요.
- 같은 분이 두 번 보내면 두 줄이 생겨요. 시트에서 직접 지우면 돼요.
- 웹 앱 URL을 아는 사람은 누구나 시트에 줄을 추가할 수 있어요. 청첩장 밖으로 퍼뜨리지만 않으면 괜찮아요.
- 시트를 신랑·신부 두 분이 같이 보려면, 시트 오른쪽 위 **공유** 에서 서로의 구글 계정을 추가하면 돼요.
