# 스마트팜 1~6동 수확량 입력

군산 스마트팜 1~6동의 하루 수확량(박스)을 휴대폰에서 버튼으로 입력하는 웹앱입니다.
입력값은 구글 시트 `스마트팜_1~6동_수확량_관리`의 `일일수확량` 탭에 저장됩니다.

- 주소: https://hsv525252-cpu.github.io/smartfarm-harvest/
- 사용법: 휴대폰 브라우저에서 위 주소를 연 뒤 메뉴의 **홈 화면에 추가**를 누르면 앱처럼 실행됩니다.
- 저장 위치: Google Apps Script 웹앱(JSON API)을 통해 시트에 바로 기록

## 배포 메모

- GitHub Pages는 이 저장소의 **`gh-pages` 브랜치**를 배포 대상으로 사용합니다(설정에서 자동 구성됨).
- 파일을 고칠 때는 `main`과 `gh-pages` 두 브랜치에 같은 내용을 올려야 실제 사이트에 반영됩니다.

```
git push origin main
git checkout gh-pages && git checkout main -- . && git commit -m "update" && git push origin gh-pages && git checkout main
```
