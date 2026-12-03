# 업체별 통합 장부 (오프라인 PWA)

태블릿 1대 전용. 데이터는 태블릿 브라우저의 IndexedDB에만 저장되며 서버·클라우드는 없습니다.

## 설치 (최초 1회, 인터넷 필요)
Service Worker는 HTTPS 또는 localhost에서만 등록됩니다. 가장 쉬운 방법:
1. 이 폴더 전체를 무료 정적 호스팅(GitHub Pages, Netlify Drop, Cloudflare Pages 등)에 올립니다. (HTTPS 주소가 생깁니다)
2. 태블릿 Chrome에서 그 주소를 열고, 메뉴 > "홈 화면에 추가/앱 설치"를 선택합니다.
3. 한 번 열어 본 뒤부터는 인터넷을 끊어도 실행됩니다.
호스팅 없이 쓰려면 같은 Wi-Fi의 PC에서 `python3 -m http.server`를 실행하고, 태블릿 Chrome의 `chrome://flags`에서
"Insecure origins treated as secure"에 `http://PC주소:8000`을 등록하는 방법이 있으나 불안정하므로 HTTPS 호스팅을 권장합니다.

## 데이터 보호
- 브라우저 사이트 데이터/캐시를 지우면 장부도 지워집니다. 설정 > 전체 백업을 정기적으로 실행해 외부 저장소에 보관하세요.
- 같은 주소(origin)에서만 같은 데이터가 보입니다. 주소를 바꾸면 백업 파일로 옮기세요.

## Gmail 발송 (선택)
1. Google Cloud Console에서 프로젝트 생성 > Gmail API 사용 설정 > OAuth 클라이언트 ID(웹 애플리케이션) 발급
2. "승인된 JavaScript 원본"에 앱 주소를 등록
3. 앱 설정에 클라이언트 ID와 받을 Gmail 주소 입력
인터넷이 없으면 엑셀만 먼저 저장하고 나중에 발송하세요.

## 파일
index.html, style.css, app.js, db.js(IndexedDB), xlsx.js(외부 라이브러리 없는 XLSX 생성기), sw.js, manifest.webmanifest, icon-*.png
