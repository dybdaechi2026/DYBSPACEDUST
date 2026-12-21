# DYB 우주먼지 — Google Sheets 연결

## 1. 스프레드시트 자동 생성
1. https://script.google.com 에 접속해 새 프로젝트를 만듭니다.
2. 기본으로 열린 `Code.gs` 내용을 지우고 이 저장소의 `google-apps-script/Code.gs` 전체 내용을 붙여넣습니다.
3. 저장한 뒤 상단 함수 목록에서 `setup`을 선택하고 실행합니다.
4. Google 권한 승인 화면에서 본인 계정으로 승인합니다.
5. 실행 로그에 표시되는 스프레드시트 URL을 열어 5개 탭이 생성됐는지 확인합니다.

## 2. 웹 앱 배포
1. Apps Script 오른쪽 위 **배포 → 새 배포**를 선택합니다.
2. 유형은 **웹 앱**, 실행 사용자는 **나**, 액세스 권한은 조직 운영 정책에 맞게 선택합니다.
3. 배포 후 표시되는 웹 앱 URL을 보관합니다.
4. 웹 앱 URL은 API 주소이며, 공개 프런트엔드에 관리자 토큰을 넣으면 안 됩니다.

## 3. 관리자 토큰
Apps Script의 **프로젝트 설정 → 스크립트 속성**에서 `ADMIN_TOKEN`을 확인합니다. 이 값은 선생님 인증에만 사용하며 학생이나 공개 GitHub 저장소에 노출하지 않습니다.

## API 요약
- `GET ?action=health`: 연결 확인
- `GET ?action=public`: 공개 별 이름·꾸미기 정보만 반환 (실명·반 비공개)
- `GET ?action=teacher&token=...`: 선생님 데이터 (토큰 필수)
- `POST {"action":"register","realName":"...","className":"...","nickname":"...","pin":"1234"}`: 학생 등록
- `POST {"action":"profile","studentId":"...","pin":"1234","nickname":"...","color":"#8f9ff0","shape":"round"}`: 별 꾸미기 저장
- `POST {"action":"order","studentId":"...","pin":"1234","itemId":"homework1"}`: 구매 신청
- `POST {"action":"teacherPoint","token":"...","studentId":"...","delta":10,"reason":"출석","category":"attendance"}`: 포인트 적립/차감
- `POST {"action":"reviewOrder","token":"...","orderId":"...","decision":"approved"}`: 주문 승인 (승인 시 포인트 차감)
  
## 중요
현재 저장소의 Apps Script 파일은 데이터베이스 초기화 및 서버 API의 첫 버전입니다. 웹 앱 URL 배포와 프런트엔드 연결은 별도 단계입니다. 실제 학생 정보를 입력하기 전에 테스트용 학생으로 먼저 확인하세요. 실명과 반은 공개 우주 API 응답에 포함되지 않으며, 관리자 API는 서버에서 토큰을 검사합니다.
