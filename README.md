# dart-disclosure-kr

DART (한국 전자공시시스템) 대량보유 변동 및 주요 공시를 자동으로 조회하여 엑셀로 출력하는 스크립트.

## Features

- **대량보유 변동**: 5% 이상 대량보유 변동 공시 파싱 (보고자 국적/외국인 여부 포함)
- **주요 공시**: 투자판단, 기업가치, 단일판매 관련 공시 요약
- XML + 웹 뷰어 이중 파싱으로 안정적인 데이터 추출
- 보고자 영문명 자동 매칭

## Setup

```bash
pip install -r requirements.txt
export DART_API_KEY="your-dart-api-key"
```

DART API 키는 [OpenDART](https://opendart.fss.or.kr)에서 무료 발급.

## Usage

```bash
# 전 영업일 공시를 엑셀로 출력
python dart_disclosures.py

# Python에서 직접 사용
from dart_disclosures import get_shareholding_df, get_major_disclosures_df

df = get_shareholding_df()           # 전 영업일
df = get_shareholding_df("20260530") # 특정일

# 외국인 투자자만 필터링
foreign = df[df["외국인"] == True]
```

## Output Columns

### 대량보유 변동

| Column | Description |
|--------|-------------|
| 회사명 | 대상 법인명 (영문) |
| 보고자 | 보고자 (한글) |
| 보고자(영문) | 보고자 영문명 |
| 국적 | 보고자 국적 (e.g. 대한민국, 미국) |
| 외국인 | 외국인 여부 (bool) |
| 변동전/후(%) | 보유 비중 변동 |
| 변동폭(%p) | 변동 폭 |
| 변동전/후(주) | 보유 주식수 변동 |

### 주요 공시

| Column | Description |
|--------|-------------|
| 회사명 | 대상 법인명 |
| 공시유형 | 공시 종류 |
| 요약 | 공시 본문 요약 |
