# PCF Parser

Plan Comments Form의 Excel·Word 파일을 읽어 문서 → 코멘트 스레드 → 교신 회차 구조로 SQLite에 저장하는 로컬 CLI입니다. [상세 PRD](docs/PCF-PARSER-PRD.md)를 참고하세요.

## 설치와 실행

### Windows에서 더블클릭 실행

Windows용 ZIP은 압축을 푼 폴더에서 `run-pcf.cmd`를 더블클릭하면 실행됩니다. GitHub 소스에서 실행하는 경우에는 Python 3.10 이상을 설치하고 프로젝트 폴더에서 `py -3 -m pip install .`을 한 번 실행하세요.

GitHub 소스 ZIP과 Windows 실행 ZIP은 같은 Windows 계정의 `%LOCALAPPDATA%\PCF Parser\pcf-source.txt`를 공유합니다. 공유 설정이 비어 있으면 실행 파일 옆의 `pcf-source.txt`를 가져옵니다. 두 곳 모두 비어 있을 때만 입력 폴더를 한 번 묻습니다. 로컬 경로와 UNC 경로를 지원하며, 기본 경로는 `run-pcf.cmd --menu`의 3번에서 바꿀 수 있습니다.

이후 `run-pcf.cmd`를 더블클릭하면 저장된 폴더에서 JSON 추출과 LLM 검토를 시작합니다. 결과는 원본 폴더의 `parsed/`와 `feedback/`에 저장됩니다. 원본 폴더 쓰기 권한이 필요합니다. 완료되면 저장 위치와 PASS·WARN·FAIL·오류 건수를 보여주고, 키를 누르면 창이 닫힙니다.

Windows에서는 `C:\env` 또는 `C:\.env`를 UTF-8로 저장하고 `PCF_LLM_URL`, `PCF_LLM_API_KEY`, `PCF_LLM_MODEL`을 채우면 `run-pcf.cmd`가 자동으로 읽습니다. C 드라이브에 설정 파일이 없으면 `pcf-llm.env.example`을 `run-pcf.cmd` 옆에 `pcf-llm.env`로 복사해 설정할 수 있습니다.

검색이나 수동 작업은 `run-pcf.cmd --menu`에서 실행합니다. 검색 DB는 `%LOCALAPPDATA%\PCF Parser\pcf.sqlite3`에 저장됩니다. PowerShell에서 `.\run-pcf.cmd --self-test`로 런타임을 점검할 수 있습니다.

### 명령줄에서 실행

Python 3.10 이상과 FTS5가 활성화된 SQLite가 필요합니다. 구형 `.xls`·`.doc` 변환에는 LibreOffice를 설치하고 `libreoffice` 또는 `soffice`를 PATH에서 실행할 수 있어야 합니다.
구형 파일은 변환 과정에서 표 구조가 손실될 수 있습니다. 이 경우 파싱 리포트에 실패 파일로 표시됩니다.

```sh
python -m pip install .
pcf-parser ingest ./sample-pcf --db ./pcf.sqlite3
pcf-parser search '"pump capacity"' --db ./pcf.sqlite3
python -m unittest discover -s tests -v
```

`ingest`는 재귀 탐색 후 SHA-256이 새롭거나 바뀐 파일을 적재합니다. 건너뛴 파일의 사유는 `skipped_files`에 남으며, 파일별 실패와 확인이 필요한 항목은 JSON 리포트에 나옵니다. 같은 경로의 파일을 다시 적재할 때 문서와 검색 인덱스를 한 트랜잭션에서 갱신합니다. 수정본 파싱에 실패하면 마지막으로 적재에 성공한 내용이 유지됩니다.

`search`는 SQLite FTS5 쿼리를 지원합니다. 키워드가 하나의 교신 회차에만 들어 있어도 검색 결과에는 해당 스레드 전체가 표시됩니다. 병합 셀에 붙은 이미지·첨부파일은 태그로 표시합니다. 첨부 개체에 원래 파일명이 없으면 Office 패키지의 내부 이름이 표시될 수 있습니다.

기존 SQLite의 `initial`은 다음 적재 때 `initial_comment`로 자동 변환됩니다. 예전에 적재한 문서에도 새 파싱 규칙과 `reviewer_initial`을 적용하려면 `ingest --force`로 다시 적재하세요.

## JSON 추출과 LLM 구조 검토

```powershell
.\run-pcf.cmd parse "C:\PCF" --out "$env:LOCALAPPDATA\PCF Parser\review\parsed"
.\run-pcf.cmd review "$env:LOCALAPPDATA\PCF Parser\review\parsed" --out "$env:LOCALAPPDATA\PCF Parser\review\feedback"
.\run-pcf.cmd pipeline "C:\PCF" --out "$env:LOCALAPPDATA\PCF Parser\review"
```

`pcf-parser` 명령으로도 같은 하위 명령을 실행할 수 있습니다. 작업 폴더를 지정하거나 강제로 다시 파싱하려면 `pipeline` 하위 명령 또는 `run-pcf.cmd --menu`의 **4번**을 사용하세요.

- `parse`는 `.xlsx`와 `.docx`를 하위 폴더까지 읽어 `이름.xlsx.json`처럼 파일별로 저장합니다. SHA-256이 같은 파일은 재사용하고, `--force`는 강제로 다시 파싱합니다. `_parse_report.json`에 이번 실행에 포함된 파일과 오류를 기록합니다.
- `review`는 추출한 메타데이터, 스레드, 경고, 길이가 제한된 원본 표 미리보기를 설정된 LLM 게이트웨이에 전송합니다. `feedback_report.json`에는 파일별 판정과 오류, `feedback_summary.md`에는 FAIL/WARN 파일, 공통 패턴, 수정 제안을 저장합니다.
- `pipeline`은 두 단계를 연결해 작업 폴더의 `parsed`와 `feedback` 아래에 저장합니다. 같은 자료에 파서 수정 효과를 확인할 때 `pipeline --force`로 다시 실행하세요.

| PCF 환경변수 | onlyou 폴백 |
| --- | --- |
| `PCF_LLM_URL` | `MAILSEARCH_GATEWAY_URL` |
| `PCF_LLM_API_KEY` | `MAILSEARCH_GATEWAY_API_KEY` |
| `PCF_LLM_MODEL` | `MAILSEARCH_GATEWAY_REWRITE_MODEL`, 없으면 `MAILSEARCH_GATEWAY_ANSWER_MODELS`의 첫 모델 |
| `PCF_LLM_TLS_VERIFY` | `MAILSEARCH_GATEWAY_TLS_VERIFY`, 기본값 `1` |
| `PCF_LLM_CA_FILE` | `MAILSEARCH_GATEWAY_CA_FILE` |

Windows에서는 `C:\.env`, `C:\env`, `C:\.env.txt`, `C:\env.txt` 순으로 검색하고, 첫 번째로 찾은 파일에서 게이트웨이 설정 전체를 읽습니다. URL, API 키, 모델 중 비어 있는 항목이 있으면 파일 이름과 필요한 항목이 오류에 표시됩니다.

C 드라이브에 해당 설정 파일이 없으면 기존 환경변수(onlyou 호환 변수 포함), 프로젝트 루트의 `pcf-llm.env`, 현재 작업 폴더의 `pcf-llm.env` 순으로 값을 찾습니다. 설정 파일은 `KEY=VALUE` 형식이며 `#` 주석, 빈 줄, 값 양쪽의 작은따옴표와 큰따옴표를 처리합니다. 실제 설정 파일은 Git에서 제외됩니다.

`PASS`·`WARN`·`FAIL`은 검토 판정이며, 명령은 파싱 실패나 검토 실행 오류가 있을 때 종료 코드 1을 반환합니다.

### 게이트웨이 TLS 인증서

GitHub 소스 ZIP과 Windows 실행 ZIP에 동일한 `truststore` 모듈이 들어 있습니다. 별도 PEM을 지정하지 않은 Windows 실행에서는 이 모듈로 Windows 인증서 체인을 검증합니다. 사내 CA가 별도로 필요하면 게이트웨이 설정 파일에 IT에서 제공한 PEM 인증서 번들의 경로를 지정하세요.

```dotenv
PCF_LLM_TLS_VERIFY=1
PCF_LLM_CA_FILE="C:\Certificates\company-ca.pem"
```

검증 실패 시 리포트에 인증서 오류 원인이 표시됩니다. 사내 CA가 누락된 경우 Windows의 신뢰 저장소에 등록하거나 PEM을 지정하세요. 호스트 이름 불일치나 만료는 게이트웨이 인증서 또는 URL을 확인해야 합니다.

Windows에서 C 드라이브의 설정 파일로 `https://api.model.hd-aic.com`을 사용하고 별도 PEM을 지정하지 않은 경우, `CERT_E_UNTRUSTEDROOT` 오류가 나면 실제 LLM 요청을 인증서 검증 없이 한 번 재시도합니다. 정상 JSON 응답을 받으면 같은 검토 실행에서 이 TLS 설정을 재사용합니다. 인증서 검증을 생략한 요청은 서버 신원을 확인하지 않은 연결로 API 키와 문서 내용을 전송합니다. IT에서 제공한 PEM을 지정하면 검증이 계속 적용됩니다.

LLM 요청은 onlyou의 PCF 검토와 같은 응답 토큰 상한을 사용합니다. 일반 모델은 4,096토큰, DeepSeek 계열은 8,192토큰입니다. 응답에 `<think>` 블록이 포함된 경우 최종 JSON을 추출합니다. 응답이 토큰 상한에 잘리거나 연결이 시간 초과되면 피드백 리포트에 이유를 표시합니다.
