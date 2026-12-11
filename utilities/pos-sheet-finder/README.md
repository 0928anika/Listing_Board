# POS 시트 일괄 조회

폴더 URL 또는 ID로 시작해 하위 폴더의 Google 스프레드시트와 XLS·XLSX·XLSM 파일을 조회합니다. 탭 이름에 `POS`가 대소문자 구분 없이 포함되면 파일명·탭명·URL을 한 행씩 출력합니다. 예를 들어 `POS`, `월별_pos`, `Position`이 일치합니다. Excel은 변환·업로드·사본 생성 없이 원본 바이트에서 시트명만 추출합니다.

## 설치와 실행

이 폴더는 운영·분석 프로젝트와 분리된 유틸리티입니다. **새 Apps Script 프로젝트**에 `PosSheetFinder.gs`와 이 폴더의 `appsscript.json`을 적용하는 방식을 권장합니다. 기존 운영/분석 manifest를 이 파일로 덮어쓰지 마세요. 기존 프로젝트에 넣는 경우에는 manifest의 서비스와 OAuth 범위만 병합하고 기존 설정을 유지해야 합니다.

1. `POS_SCAN_OPTIONS.folderInput`에 조회할 폴더 URL 또는 ID를 입력합니다.
2. `startPosSheetScan`을 실행하고 처음 한 번 Google 권한을 승인합니다.
3. 실행 로그에 표시되는 **새 결과 스프레드시트 URL**을 엽니다.

기존 스프레드시트에 바인딩한 프로젝트라면 `folderInput`을 비워 실행할 때 입력창을 사용할 수 있습니다. `openPosSheetFinderMenu`를 실행하면 현재 열린 스프레드시트 UI에 전용 메뉴를 추가합니다. 기존 `onOpen`은 정의하거나 교체하지 않습니다. 메뉴 추가는 데이터 변경이 아닙니다.

외부 계정/API 키/서비스 계정은 사용하지 않습니다. 기존 코드의 REST 접근 방식처럼 `ScriptApp.getOAuthToken()`으로 실행자의 Google 인증을 사용합니다. 원본은 실행자에게 접근 권한이 있는 범위에서만 조회됩니다. 기본 Cloud 프로젝트에서는 manifest의 Drive v3·Sheets v4 고급 서비스를 활성화하고, 별도 표준 Cloud 프로젝트를 쓰면 해당 프로젝트에서도 Google Drive API·Google Sheets API를 사용 설정해야 합니다.

## 결과

조회마다 새 결과 파일을 생성하며, 이전 결과나 기존 업무 스프레드시트를 덮어쓰지 않습니다.

| 탭 | 내용 |
|---|---|
| 조회 현황 | 전체 탐색 파일 수, 발견한 스프레드시트 수, 조건 충족 파일/탭 수, 실패 파일/폴더 수, 실행 상태 |
| POS 조회 결과 | 파일명 / 시트명 / URL. Google 시트는 탭 URL, Excel은 원본 파일 URL |
| 조회 실패 | 파일·폴더 종류, 이름, ID, URL, 오류, 확인 시각 |
| 탐색 상태 | 이어서 실행하기 위한 내부 대기열. 숨김 상태이며 직접 편집하지 않음 |
| 폴더별 탐색 | 루트·하위 폴더 URL, 상태, 발견 항목·시트·하위 폴더·제외 항목 수 |
| 탐색 내역 | 폴더에서 발견한 모든 항목의 이름·실제 MIME 형식·처리/제외 이유 |

`전체 탐색 파일 수`는 Google 스프레드시트와 지원 Excel 파일 중 조회를 시도한 고유 파일 수입니다. 실패 파일도 포함하며 폴더·PDF 등 비대상 파일은 포함하지 않습니다. 진행 중에는 아직 발견하지 못한 파일이 있을 수 있습니다. 조건 충족 파일은 고유 파일 ID, 조건 충족 시트는 URL과 정확한 시트명 조합 기준입니다. Excel의 여러 POS 시트는 같은 원본 URL을 사용하지만 각각 별도로 계산합니다. D열은 숨겨진 내부 중복 키이며 화면에는 요청한 세 열만 나옵니다.

공유 드라이브·Drive 페이지 분할을 지원합니다. 폴더/스프레드시트 바로가기도 대상 원본을 조회하며 중복과 순환 참조를 ID로 차단합니다. 바로가기가 폴더 밖의 대상을 가리키면 그 대상도 포함됩니다. 이 실행에서 새로 만든 결과 파일 자체는 탐색에서 제외합니다.

## 완료인데 파일 수가 예상보다 적을 때

`완료`는 API가 반환한 항목을 모두 처리했다는 뜻이며, 권한상 보이지 않는 파일까지 존재하지 않는다고 검증한 뜻은 아닙니다. 조회 현황의 대상 폴더 URL을 먼저 확인하고, `폴더별 탐색`에서 기대한 하위 폴더가 있는지 확인하세요. `탐색 내역`에는 Google·Excel 처리 대상과 PDF·XLSB 등 제외된 파일이 나옵니다. 폴더 목록 조회에서는 형식 필터를 걸지 않고 모든 항목을 읽은 뒤 처리 대상을 구분합니다.

기존 결과가 13개에서 완료된 경우에는 업데이트한 `PosSheetFinder.gs`로 교체하고 **`recheckPosSheetFolders`**를 실행하세요. 기존 POS 결과를 지우지 않고 모든 발견 폴더의 첫 페이지부터 재확인해 추가 파일을 찾습니다. 기존 결과 파일에 진단 탭을 자동으로 추가하므로 manifest 변경은 필요하지 않습니다. 같은 폴더라도 다시 확인하는 동안 파일이 바뀌었으면 탐색 내역은 누적 발견 기록입니다. 여전히 누락되면 입력한 폴더 URL, 빠진 파일 URL과 폴더별 탐색 내역으로 권한·범위·형식을 대조해야 합니다.

하위 폴더를 처리하기 전에 실제 `driveId`를 다시 조회하고, 일반 하위 폴더는 상위 공유 드라이브 정보를 이어받습니다. 깨진 JSON/파일 목록 응답은 빈 폴더로 간주하지 않고 실패로 기록합니다. 미처리 작업이 남아 있으면 완료 처리하지 않습니다. 이는 누락 진단과 방어를 보완한 것이며, 실제 사용자의 13건 원인이 특정 문제였다고 확정한 것은 아닙니다.

## 변환 없는 Excel 조회

기존 사용자는 **PosSheetFinder.gs 하나만 전체 교체**하면 됩니다. manifest·권한 범위·별도 라이브러리를 추가하지 않습니다. 기존 완료 결과에 Excel을 추가하려면 `recheckPosSheetFolders`, 새 결과를 만들려면 `startPosSheetScan`을 실행합니다.

- XLSX·XLSM: ZIP 중앙 디렉터리에서 통합문서 XML만 골라 압축 해제합니다. 워크시트 셀 XML과 이미지를 전체 압축 해제하지 않습니다. XML의 시트명을 읽으며 숨김/매우 숨김 시트도 포함합니다.
- XLS: CFB v3/v4의 FAT·MiniFAT·DIFAT를 읽고 Workbook/Book 스트림의 BIFF5/BIFF8 시트명 레코드를 해석합니다. BIFF8 유니코드와 BIFF5 문자 코드를 처리합니다. Excel 2003 XML 형식이 XLS 확장자로 저장된 경우도 지원합니다.
- 이름의 대소문자·한글·공백 등을 보존하고 POS 부분일치로 검색합니다.
- Excel URL은 `https://drive.google.com/file/d/원본ID/view`입니다. 특정 Excel 탭으로 직접 이동하는 링크가 아닙니다.
- 기본 원본 크기 제한은 `maxExcelMB:20`, 통합문서 XML 제한은 `maxWorkbookXmlMB:2`입니다. 초과 파일도 실패에 기록합니다.
- 암호화/암호 보호 파일, 손상 파일, XLSB, ZIP64·분할 ZIP, HTML을 XLS로 이름만 바꾼 파일 등 지원하지 않는 형식은 오류로 기록하고 다음 파일을 계속 조회합니다. 모든 Excel 버전·파일 변형을 지원하는 전체 Excel 엔진은 아닙니다.

## 대량 조회와 재개

- 기본 약 **210초** 작업 후 중간 상태를 남기고 반환합니다.
- 기본 `autoResume: true`이면 전용 1분 간격 트리거가 이어서 처리합니다. 실행이 겹치면 사용자 잠금으로 중복 처리를 막습니다. 완료·취소 시 이 작업이 만든 트리거만 삭제합니다.
- 강제 시간초과가 발생해도 이미 저장된 파일 상태·페이지·결과 URL을 이용해 다음 실행에서 재개합니다. 결과 기록 후 상태 저장 전에 중단됐더라도 탭 URL로 중복을 제거합니다.
- 자동 트리거 설치 권한/할당량 문제가 있으면 수동 모드로 전환합니다. `resumePosSheetScan`을 반복 실행하면 됩니다. 처음부터 수동으로 하려면 `autoResume: false`를 지정합니다.
- 중단하려면 `cancelPosSheetScan`을 실행합니다. 진행 중인 API 호출 하나는 끝날 수 있으며, 다음 작업 경계에서 취소됩니다. 이미 생성한 결과는 보존됩니다.
- 권한을 보완한 후 `retryFailedPosSheetScan`을 실행하면 실패 항목만 재시도합니다. 성공한 파일의 결과는 유지하고 중복을 제거합니다. 오류 기록은 과거 시도 이력으로 남으므로 현재 실패 건수와 오류 이력 행 수는 다를 수 있습니다.

파일·폴더의 권한 오류는 별도 기록하고 다른 항목을 계속 처리합니다. 실패한 폴더의 하위 파일은 발견하지 못할 수 있으므로 `완료 · 일부 실패`를 전체 누락 없는 성공으로 해석하지 마세요. 루트 폴더 자체를 읽을 수 없으면 시작 전에 오류를 냅니다. 일시적인 429/5xx와 일부 속도 제한 403은 지수 간격으로 최대 4회 시도합니다. Drive 페이지 토큰이 거부되면 해당 폴더를 처음부터 재조회하며 이미 발견한 ID를 중복 등록하지 않습니다.

사용자별로 한 작업만 유지합니다. 다른 폴더의 새 작업을 시작하려면 기존 작업을 완료하거나 취소해야 합니다. 인증·결과 파일 권한·서비스 일일 할당량 등의 이유로 작업이 일시정지되면 문제를 해결한 뒤 수동으로 재개합니다. Google의 실행시간/일일 트리거/API 할당량 자체를 우회하는 기능은 아닙니다.

## 원본 보호

원본 Drive/Sheets에는 **HTTP GET 요청만** 전송합니다. Google 시트는 메타데이터만 읽고, Excel은 원본 바이트를 다운로드해 통합문서 메타데이터에서 시트명만 추출합니다. 셀 값·수식·매크로를 해석하거나 실행하지 않으며, 원본 이름 변경·셀 쓰기·시트 추가·공유 변경·삭제도 하지 않습니다. Excel 변환본·임시 파일·사본도 Drive에 생성하지 않습니다. 쓰기는 이 유틸리티가 생성해 ID를 등록한 결과 파일에만 수행합니다.

출력 파일 생성과 쓰기를 위해 Sheets 쓰기 OAuth 범위가 필요하지만, 코드의 원본 API 경로는 조회 전용입니다. Drive는 읽기 범위를 사용합니다. 결과 파일에는 이름·ID·탭 URL·오류가 남으므로 결과 파일의 공유 범위는 실행자가 관리합니다. 결과는 탐색 시점의 정보이며, 장시간 탐색 중 원본 이름·구조·권한이 변경될 수 있습니다.

## 검증

루트에서 `npm run test:pos-finder`를 실행합니다. 합성 Drive/Sheets와 Apps Script 모형으로 하위·공유 폴더, 페이지, 바로가기/순환, 대소문자/부분일치, 여러 탭, 0건, 권한 실패 후 계속, 정확한 집계, 중단/재개/중복 방지, 트리거 소유권, 재시도, 출력 격자 확장을 확인합니다. 독립 바이너리 fixture 작성기로 XLSX ZIP/압축/UTF16/Strict XML, XLS CFB v3/v4·FAT/MiniFAT/DIFAT·BIFF5/8, 한글/숨김 탭, 암호화/손상 거부도 검증합니다. 실제 회사 계정에서의 서비스 활성화·권한 승인은 별도입니다.

공식 문서: [Drive files.list](https://developers.google.com/workspace/drive/api/reference/rest/v3/files/list), [Sheets spreadsheets.get](https://developers.google.com/workspace/sheets/api/reference/rest/v4/spreadsheets/get), [Apps Script 할당량](https://developers.google.com/apps-script/guides/services/quotas).

Excel 형식 근거: [Microsoft BoundSheet8](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/b9ec509a-235d-424e-871d-f8e721106501), [Microsoft CFB](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/05060311-bfce-4b12-874d-71fd4ce63aea), [Apps Script Utilities](https://developers.google.com/apps-script/reference/utilities/utilities).
