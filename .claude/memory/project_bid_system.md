---
name: 나라장터 입찰 분석 시스템
description: 나라장터 공공입찰 분석 앱 - 공고 모니터링/낙찰가 조회/예정가격 추정/최적 입찰가 계산
type: project
originSessionId: af03c456-1b6c-4d71-b5b5-9e4d8ae83c9e
---
## 프로젝트 위치
- 앱: `C:/bid_system/app.py`
- 실행: `cd /c/bid_system && streamlit run app.py --server.port 8503 --server.headless true`
- 접속: http://localhost:8503
- **백업**: `C:/bid_system_backup_20260430/` (2026-04-30 스냅샷)

## 파일 구조
```
C:/bid_system/
├── app.py           # Streamlit 메인 앱 (4개 메뉴)
├── api_client.py    # 나라장터 OpenAPI 클라이언트 + 샘플 데이터 생성기
├── analyzer.py      # 시뮬레이션·분석·최적 입찰가·참여업체수 분석
├── doc_reader.py    # 첨부파일 다운로드·추출·Claude 요약
├── db.py            # SQLite (즐겨찾기, 키워드 모니터링)
├── verify.py        # 자동 검증 에이전트 (6개 항목 검사)
├── ERROR_LOG.md     # 반복 오류 방지 노트 (수정 전 반드시 참조)
└── .claude/settings.json  # PostToolUse 훅 → verify.py 자동 실행
```

## 구현된 기능
1. 📋 입찰 공고 모니터링 - 키워드 알림, 즐겨찾기, 지역 필터(기본: 제주)
2. 🏆 낙찰가 조회 - 낙찰률 분포, 기관별 통계
3. 🎯 예정가격 추정 - 복수예비가격 몬테카를로 시뮬레이션 (30,000회)
4. 💡 최적 입찰가 계산 - 안전형/균형형/공격형 전략
5. 🔬 낙찰 분석 패널 (공고 클릭 시):
   - 5년치 유사 낙찰 이력 + 참여업체수↔낙찰률 분석 차트
   - 낙찰 가능 확률 복합 모델 (유효성 × 경쟁확률, 종 모양)
   - 낙찰자 클릭 → 5년 이력 조회 (연도별 추이)
   - 공고 첨부파일 요약 (Claude API 연동)

## 핵심 설계 상수
- 낙찰하한률: 87.745% | 복수예비가격: ±3% 15개 → 4개 평균
- 시뮬레이션: 30,000회 | 이력 기간: 5년
- 낙찰확률 = 유효성확률 × 경쟁확률 (종 모양, 최대 ~50%)

## API 설정
- data.go.kr → 나라장터 입찰공고정보 서비스 신청 후 앱 사이드바에 입력
- console.anthropic.com → Claude API 키 (문서 요약 선택사항)
- API 키 없으면 샘플 데이터로 동작

## 검증 에이전트
- `python verify.py` 실행으로 6개 항목 자동 검사
- 파일 수정 후 훅이 자동 실행 (Edit/Write 후 PostToolUse)
- 오류 발생 시 ERROR_LOG.md에 자동 기록

## Why
제주 조경회사 운영자가 공공 입찰 시 경쟁력 있는 입찰가를 산출하고 새 공고를 놓치지 않도록 지원.
