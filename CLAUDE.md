# 청년이봄 야탑 공간관리 프로그램

청년이봄 야탑 공간(AI 커리어존 청취Room1·2, 청년 커넥트룸, 프린터)의 출석·일지·예약을 관리한다.
GitHub 저장소는 `snyouthyatap-glitch/space-management`이고, 공개 저장소다(GitHub Pages 무료 운영 때문).

## 작업 원칙

- 사용자에게는 한국어로, 쉬운 말로 답한다.
- 사용자가 요청하기 전에는 커밋하거나 push하지 않는다.
- 공개 저장소이므로 토큰, 비밀번호, 개인정보(이름·전화번호)를 코드나 문서에 넣지 않는다.
- 동아리실 예약은 별도 저장소 JoyRoomRes(`C:\Users\SNYOUTH\Desktop\Program\club-room-management`)에서 관리한다. 이 저장소에서는 건드리지 않는다.
- 화면을 바꿀 때는 `docs/ui-guidelines.md`를 따른다. 장식보다 빠른 확인과 실수 줄이기가 우선이다.

## 구성

| 부분 | 파일 | 설명 |
|---|---|---|
| 서버 | `APPS_SCRIPT_READY.gs` | 구글 Apps Script 웹앱이다(약 4,400줄). 데이터는 구글 시트에 있고, 요청은 `doGet` 한 곳에서 받는다. |
| 이용자 웹 | `index.html`, `js/main.js`, `js/config.js`, `css/style.css` | GitHub Pages로 운영한다. `callScript`가 서버를 JSONP로 부른다. QR 주소의 `?entry=토큰`으로 공간 밖 접속을 막는다. |
| 직원 앱 | `staff-dashboard/` | C# WinForms 트레이 프로그램(`청년이봄 직원알림.exe`)이다. 중심 화면은 `MainForm.cs`다. |
| 네이버 동기화 | `automation/naver-booking-sync.js`, `naver-booker.js` | Playwright로 스마트플레이스 예약자관리 화면을 읽고, 결과를 `outputs/naver-booking-sync.json`에 저장한다. |
| 데모 | `demo/demo-server.js`, `demo/virtual-apps-script.js` | 구글 시트 없이 서버를 흉내 내서 화면을 확인한다. |
| 문서 | `docs/` | 인수인계 문서와 UI 가이드가 있다. |

## 배포 방법

- **서버**: GitHub에 올려도 자동 배포되지 않는다. 사용자가 Apps Script 편집기에 코드를 붙여넣고 "배포 → 배포 관리 → 새 버전"으로 다시 배포해야 한다. 서버를 바꿨다면 이 단계를 사용자에게 꼭 알린다.
- **이용자 웹**: `main`에 반영되면 GitHub Pages에 올라간다.
- **직원 앱**: `staff-dashboard/publish-release.ps1`이 빌드하고 자체 점검을 돌린 뒤 `staff-dashboard/release`에 새 exe를 넣는다. 설치된 앱은 10분 안에 이 파일을 찾아 스스로 업데이트한다(`AppUpdater.cs`). `release/`는 git에 올리지 않는다.

## 점검 명령

```powershell
npm test                      # automation/*.test.js
npm run demo                  # 가짜 서버로 화면 확인
cd staff-dashboard; dotnet build; dotnet run -- --self-test   # 직원 앱 자체 점검
```

서버나 화면을 바꾸면 `demo/virtual-apps-script.js`도 맞게 고쳐야 하는지 확인한다.
