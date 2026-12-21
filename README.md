# 생산계획 자동화

업무별 프로그램을 독립 폴더에서 관리합니다.

| 프로그램 | 기준 버전 | 실행 |
| --- | --- | --- |
| [사내생산계획 자동작성](in-house/) | v4.1 복사오류개선 | app.pyw |
| [S7 일일생산계획서 자동작성](s7-daily-plan/) | 2026-12-21 풀오토 | S7_실행.pyw |
| [S7 입고수량 차감](s7-receipt-deduct/) | 2026-12-08 제공본 | Run_S7_Auto.pyw |
| [세탁기 물동 자동작성](washer-volume/) | v1.10 (2026-12-21) | 실행.pyw |
| [주간운영계획 자동작성](weekly-operation-plan/) | v2.1.2 (2026-12-21 제공본) | 실행.bat |

제품별 생산계획 프로그램은 추후 별도 폴더로 추가할 수 있습니다. 이 저장소는 공개로 관리합니다.

## 프로젝트별 복구용 ZIP

| 프로젝트 | 다운로드 |
|---|---|
| 사내생산계획 자동작성 v4.1 | [복구 ZIP 다운로드](in-house/releases/in-house_recovery.zip?raw=true) |
| S7 일일생산계획서 자동작성 풀오토 | [복구 ZIP 다운로드](s7-daily-plan/releases/s7-daily-plan_recovery.zip?raw=true) |
| S7 입고수량 차감 프로그램 | [복구 ZIP 다운로드](s7-receipt-deduct/releases/s7-receipt-deduct_recovery.zip?raw=true) |
| 세탁기 물동 자동작성 v1.10 | [복구 ZIP 다운로드](washer-volume/releases/%EC%84%B8%ED%83%81%EA%B8%B0%EB%AC%BC%EB%8F%99_%EC%9E%90%EB%8F%99%EC%9E%91%EC%84%B1_v1.10_%EB%B3%B5%EA%B5%AC%EC%9A%A9.zip?raw=true) |
| 주간운영계획 자동작성 v2.1.2 | [복구 ZIP 다운로드](weekly-operation-plan/releases/weekly-operation-plan_recovery.zip?raw=true) |

2026-12-21 기준. 해당 ZIP만 내려받아 압축을 푼 뒤 프로젝트의 README 및 실행 안내를 따라 복구합니다. 인증정보는 제외하며 ZIP은 기준 소스의 스냅샷입니다. 소스나 설정 변경 시 복구 ZIP도 함께 갱신합니다.

프로그램에 필요한 원본 파일과 경로 설정 중 저장소에 있는 자료를 함께 보관합니다. 당일 운영 자료와 외부 실행 환경은 별도 준비합니다.
