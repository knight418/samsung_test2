# 삼성닷컴 냉장고 모니터링 대시보드

삼성닷컴 냉장고 카테고리의 상품 현황, 신규·단종 변화, 외부 쇼핑몰 판매 현황을 보여주는 Streamlit 대시보드입니다.

## 실행

```bash
pip install -r requirements.txt
streamlit run app.py
```

## 파일

| 파일 | 내용 |
|---|---|
| `app.py` | 대시보드 |
| `requirements.txt` | 필요 패키지 |
| `대시보드_UIUX_기획서.md` | UI/UX 기획서 (KPI 4개 + 차트 5개) |
| `삼성닷컴_ProductDB.xlsx` | 현재 상품 DB (최신 `삼성닷컴Product_DB_{연_월_일}.xlsx` 가 있으면 그 파일을 우선 사용) |
| `변경사항/변경사항.xlsx` | 신규·단종 이력 |
| `{쇼핑몰}/수집/{쇼핑몰}_data_*.xlsx` | 외부 쇼핑몰 검색 수집 결과 |
