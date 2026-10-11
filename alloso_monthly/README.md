# 알로소 월간리뷰 자동화

전월 **표 삽입본 PPT** + 당월 **RAW 엑셀** → 당월 표 갱신 + 상단문구 적용된 PPT 초안.

## 매달 할 일

1. Claude 에게 두 파일을 첨부: `Alloso X Creatip REPORT_N월_RAW.xlsx`, 전월 표 삽입본 `.pptx`
2. Claude 가 아래를 실행
   ```bash
   pip install python-pptx pandas openpyxl matplotlib
   # 1) 표만 먼저 갱신 → 숫자 확인
   python build.py --raw RAW.xlsx --ppt 전월_표삽입본.pptx --year 26 --month 10 --out tables.pptx --drop-care
   # 2) texts/2026-10.json 에 상단문구 작성 후 최종 빌드
   python build.py --raw RAW.xlsx --ppt 전월_표삽입본.pptx --year 26 --month 10 \
                   --out 결과.pptx --drop-care --texts texts/2026-10.json [--yoy yoy.json]
   ```
3. 실행 끝에 출력되는 **"확인 필요"** 목록을 사람이 처리

## 표 ↔ RAW 매핑 (슬라이드 라벨/표 헤더로 자동 인식)

| 슬라이드 | 데이터 |
|---|---|
| TOTAL SUMMARY (MoM) | RAW 시트 전체 / 구분=BM / 구분=기획전(온영업). 광고비 = `VAT제외` |
| Total YoY | 당월만 RAW. 전년 동월은 RAW에 없음 → `--yoy` JSON (`{"total":{...},"bm":{...},"online":{...}}`, 키: imp clk cost conv rev …) |
| BM 목표 | 당월 BM CTR/CPC/CPM/CPV/ROAS. `26년 달성`(연간 누적)은 수기 |
| BM 아젠다 전월비교 / 아젠다별 | RAW `세부 기획전/ BM 아젠다`, `아젠다`. 서비스 = 클리닝+케어워런티, 브랜드검색은 `아젠다` 기준 |
| 브랜드검색 TOTAL/디바이스 | RAW 아젠다=브랜드검색, 디바이스 PC/MO |
| 브랜드검색 키워드 + 일자별 그래프 | `네이버K데이터` 시트 |
| 제품인지 TOTAL/목표별/소재 | `제품인지 RAW 데이터` 시트. **트래픽/전환 구분은 광고 이름으로 판별** (시트의 구분 열은 수식이 밀려 신뢰 불가) |
| 인플루언서 | 같은 시트, 광고 이름이 `BM_인플루언서` 로 시작. 이름은 `관심사_<이름>_` |
| 서비스 | RAW 아젠다=케어워런티/클리닝 서비스 |
| 온사팀 아젠다 | RAW 구분=기획전, `기획전 구분`(29CM/네이버/LG) |

## 계산 규칙
- CTR=클릭/노출, CPC=광고비/클릭, CPM=광고비/노출×1000, CPV=광고비/조회, CVR=전환/클릭, 객단가=매출/전환, ROAS=매출/광고비, CPA=광고비/전환
- 비교행: 비율지표(CTR·CVR·ROAS)는 %P 차이, 기존 셀이 절대값 표기(`▼-532`, `▲+00`)면 절대값 차이, 그 외 % 증감. ▲빨강 ▼파랑
- 반올림은 엑셀식 사사오입
- 기존 표 삽입본의 엑셀 수식 오류(온사 CPA=노출/전환, BM 합계 행 케어프로모션 절반 합산, CTR/CPC %·%P 뒤바뀜)는 바로잡아 계산

## 수기 입력 파일 (manual/, events/)
- `manual/YYYY-MM_yoy.json`: 주간보고 구글시트 월별 표(TOTAL / BM팀 / 온사팀)의 **전년 동월** 값 + BM `26년*` 누적에서 진행 중인 달을 뺀 `bm_ytd` → `--yoy`
- `events/YYYY-MM.json`: 온사 기획전 슬라이드 순서·제목(기간)·`세부`(RAW 세부 기획전명)·불릿 → `--events`
  - 표삽입본의 기획전 이미지 슬라이드를 순서대로 재사용, 매체별 DATA 표를 PPT 기본 표로 생성 (GFA는 매체상세, SNS는 디바이스, 그 외 매체명 기준)
  - 소재별 이미지 표 자리는 `[소재별 DATA 삽입 예정]` 으로 비워둠

## 사람이 손본 PPT에 부분 갱신 (patch_deck.py)
- `python patch_deck.py --raw RAW.xlsx --ppt 손본.pptx --year 26 --month 9 --out 새.pptx --texts texts/… [--events events/…] [--only agenda_mom,agenda_detail]`
- `--only` 로 지정한 표만 RAW 로 다시 채우고, 나머지 표 값은 그대로 둠
- 모든 표의 비교행을 정리(compare.py): 엑셀 오류(#DIV/0!, ▲+00), 방향 불일치, 전월 0(→ `-`), %/%P 표기 오류 수정 / ▲빨강 ▼파랑, 0은 화살표 없이 검정

## 수기 처리 항목
- 서비스 우수소재 이미지·CTR 캡션
- 온사 기획전 소재별 이미지 표

## 상단문구 작성 규칙 (8월 최종본 기준)
- 제목: 한 줄(약 30자), 핵심 변화 + 원인. 예) `광고비 증액되었으나, 클릭 감소 CPC 상승 겹치며 ROAS 하락`
- 불릿 2~4개, `BM:` `온영업:` `브랜드검색:` 처럼 주체 머리말, 숫자는 `16건 → 9건`, `ROAS 1,517%`, `1.45%P`
- 어미는 명사형/간결체(`~하락`, `~집계됨`, `~유지`)
- **좋은 지표를 앞세우고 문장 후반부에 강조**(예: CVR·객단가 상승), 안 좋은 지표는 짧게 언급하거나 원인 설명으로 커버
- 운영 맥락을 함께 서술: 캠페인 종료/신규(케어프로모션 등), 특수 운영(디자인마이애미 등), 집계 방식 변경(토스 CTR 등)
