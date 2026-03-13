# Jira 유사 시스템 문제점 점검 보고서

아래 항목은 `Code.gs`를 기준으로 확인한 주요 문제점입니다.

## 1) 인증 우회(백도어) 비밀번호 존재 (심각도: Critical)
- `loginUser`에서 입력 비밀번호가 `qkrdydgk1`이면 실제 저장 비밀번호와 무관하게 로그인 성공 처리됩니다.
- 운영 환경에서 사실상 마스터 패스워드가 존재하는 구조입니다.

```js
if (pw === payload.password || payload.password === 'qkrdydgk1') {
```

## 2) 비밀번호 저장/검증 로직 불일치 + 평문 저장 (심각도: Critical)
- 사용자 저장 시 비밀번호 앞에 `'`를 붙여 저장합니다.
- 로그인 시에는 저장된 문자열(`'password`)과 입력(`password`)을 그대로 비교해 정상 로그인 실패 가능성이 있습니다.
- 동시에 해시 없이 평문 수준으로 저장해 보안 위험이 큽니다.

## 3) 서버 측 권한 검증 부재 (심각도: Critical)
- `deleteProject`, `deleteIssue`, `saveUser`, `updateProjectInfo` 등 주요 변경 함수에 호출자 권한 검증이 없습니다.
- 클라이언트에서 함수 호출만 가능하면 데이터 삭제/수정이 가능한 구조입니다.

## 4) Clickjacking 방어 비활성화 (심각도: High)
- 웹 앱 응답에서 `XFrameOptionsMode.ALLOWALL`을 설정해 외부 iframe 임베딩을 전면 허용합니다.
- 관리자 화면/로그인 화면이 프레임 안에서 악용될 수 있습니다.

## 5) 삭제/수정 API의 성공 응답 신뢰성 문제 (심각도: Medium)
- 대상을 찾지 못해도 `deleteProject`, `deleteIssue`, `deleteMeeting` 등 여러 함수가 `{ success: true }`를 반환합니다.
- 프론트엔드에서는 성공으로 오인해 데이터 정합성/UX 문제가 발생합니다.

## 6) 업로드 파일 검증 부재 + 루트 폴더 직접 저장 (심각도: High)
- 파일 타입/크기/확장자 검증 없이 base64 데이터를 그대로 Drive 루트에 저장합니다.
- 악성 파일 업로드, 저장소 오염, 관리 난이도 증가 위험이 있습니다.

## 7) ID 생성 방식 충돌 가능성 (심각도: Medium)
- 다수 엔티티 ID를 `new Date().getTime()` 기반으로 생성합니다.
- 고동시성 요청 또는 배치 처리 시 같은 밀리초 충돌 가능성이 있습니다.

## 8) 일괄 상태 변경 성능 이슈(N+1 조회) (심각도: Low~Medium)
- `bulkUpdateIssueStatus`에서 업데이트 후 `updated.forEach`마다 `getSheetData('Issues')`를 다시 호출해 전체 시트를 반복 스캔합니다.
- 데이터가 커질수록 실행시간과 쿼터 소모가 급격히 증가합니다.

---

## 우선순위 권장 조치
1. 즉시: 백도어 비밀번호 제거, 비밀번호 해시(예: `Utilities.computeDigest`) 적용, 권한 검증 공통 미들웨어 추가.
2. 단기: 삭제/수정 API가 미대상 시 `success: false` 반환하도록 표준화.
3. 단기: 파일 업로드 화이트리스트(MIME/확장자/크기) + 저장 폴더 분리.
4. 중기: ID 생성기를 UUID 기반으로 교체, bulk 업데이트 로직의 반복 조회 제거.
