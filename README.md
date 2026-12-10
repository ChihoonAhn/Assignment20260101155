# NAVER뉴스 키워드 검색 및 스크랩

원하는 키워드와 기간을 넣으면 네이버 뉴스를 검색해 기사 날짜, 제목, 본문, 링크, 언론사명을 엑셀 파일 하나로 정리합니다.

## 실행 방법

1. `main.py` 맨 위 "사용자 입력" 세 줄(`keyword`, `start_date`, `end_date`)을 원하는 값으로 고칩니다.
2. 패키지를 설치합니다: `pip install -r requirements.txt`
3. 실행합니다: `python main.py`
4. `01_raw/` 폴더에 생긴 `naver_news_<키워드>_<시작일>_<종료일>_<실행날짜>.xlsx` 파일을 엽니다.

기사가 0건이면 로그의 상태코드·차단 의심 값과 `debug/` 폴더에 저장된 응답을 확인합니다.

Colab에서는 저장소 파일을 올린 뒤 셀에서 `!pip install -r requirements.txt`, `!python main.py` 순서로 실행합니다.

## 필요한 것

- 패키지: `requirements.txt` 참고 (requests, beautifulsoup4, openpyxl)
- API 키: 필요 없음. Colab처럼 네이버가 검색을 막는 환경에서만, 선택으로 [네이버 개발자센터](https://developers.naver.com/apps/)에서 검색 API 키를 받아 환경변수 `NAVER_CLIENT_ID`, `NAVER_CLIENT_SECRET`에 넣으면 API로 대신 찾습니다. 키는 코드에 쓰지 않습니다.

## 시험해 보기

| 입력 (`examples/`) | 기대 결과 |
|---|---|
| `sample_input.txt` (키워드 `암모니아`, 2026.11.01 ~ 2026.11.30) | `01_raw/naver_news_암모니아_2026.11.01_2026.11.30_<실행날짜>.xlsx`: 기사 하나가 한 줄인 표 (날짜, 키워드, 제목, 본문, 링크, 언론사명) |

## 수업 키워드

- Dispersion: 여러 언론사와 여러 날짜에 흩어진 기사를 엑셀 표 하나로 모읍니다.
- Democratization: 코딩을 몰라도 키워드와 날짜 세 줄만 바꾸면 누구나 뉴스 자료를 모을 수 있습니다.
- Automation: 검색, 페이지 넘기기, 본문 수집, 엑셀 저장을 실행 한 번으로 처리합니다.

---

작성자: 2026010155 안치훈
