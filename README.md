# 스마트팜 오이 관리 (1~6동)

군산 스마트팜 1~6동의 하루 기록을 휴대폰에서 버튼으로 입력하는 웹앱입니다.
모든 값은 구글 시트 `스마트팜_1~6동_수확량_관리`(ID `1HeuQr7P22N33fdPrRV3fyNtVnyb467S-mSYIERRJb7o`)에 탭별로 저장됩니다.

- 주소: https://hsv525252-cpu.github.io/smartfarm-harvest/
- 사용법: 휴대폰 브라우저에서 위 주소를 연 뒤 메뉴의 **홈 화면에 추가**를 누르면 앱처럼 실행됩니다.
- 저장 위치: Google Apps Script 웹앱(JSON API, 배포 ID `AKfycbzw5D2Ekc-7Ai6jLlq_dOwsdO8PJqdK729cQwSTda3w663R538nbMQONCTjU1DP2-eYbQ`)을 통해 시트에 바로 기록

## 탭 구성 (8개)

| 탭 | 시트 탭 | 내용 |
| --- | --- | --- |
| 🥒 수확 | `일일수확량` | 1~6동 수확 **개수**, 오늘 총 수확(개), 일일 수확률(%)(전체 10,000주 기준), 비고 |
| 💧 급배액 | `급액배액` | 1·3·6동 표본 급액/배액, 배액률·EC편차·컨설턴트 진단 |
| 🌡️ 환경 | `환경난방` | 주·야간 온습도, VPD 자동계산, CO2·일사·배지함수율·EC, 보일러·등유, DIF 진단 |
| 📏 생육 | `생육조사` | 신장량·엽수·경경·마디길이·개화위치·착과수·초장, 영양/생식 균형 진단 |
| 🛡️ 방제 | `방제이력` | 대상동 다중선택, 병해충·약제·작용기작, 교호살포 경고, PLS 출하가능일 자동계산 |
| 💰 손익 | `출하손익` | 이번 달 총매출·총지출·순수익, 출하(특/상/보통·단가) / 지출 등록 |
| ✅ 작업 | `작업설비` | 오늘 작업(동 선택·태그·인원·시간) / 설비 점검(다음 점검일 D-day) |
| 📊 차트 | 전 탭 조회 | 7/14/30일 기간 선택 — 수확량·수확률, 동별 누적, 배액률·EC, 환경·난방, 생육, 출하·손익·단가 (Chart.js) |

## 배포 메모

- GitHub Pages는 이 저장소의 **`gh-pages` 브랜치**를 배포 대상으로 사용합니다(설정에서 자동 구성됨).
- 파일을 고칠 때는 `main`과 `gh-pages` 두 브랜치에 같은 내용을 올려야 실제 사이트에 반영됩니다.
- Apps Script `Code.gs` 원본은 워크스페이스 `work/smartfarm_apps_script_Code_api_v4.gs`(현재 v5 배포본, `action=chart&days=N` 추가)에 있습니다.

```
git push origin main
git checkout gh-pages && git checkout main -- . && git commit -m "update" && git push origin gh-pages && git checkout main
```
