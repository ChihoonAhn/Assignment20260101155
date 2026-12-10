import re
import os
import random
from time import sleep
from urllib.parse import quote
from datetime import datetime, timedelta, date

from requests import get
from bs4 import BeautifulSoup as bs
from openpyxl import Workbook

# =========================================
# 사용자 입력 (이 세 줄만 수정하세요)
# =========================================
keyword = 'CHPS'
start_date = '2026.11.01'
end_date = '2026.12.10'

MAX_PAGES = 10   # 기간별 최대 검색결과 페이지 수 (페이지당 약 10건)

# =========================================
# 엑셀 파일 준비
# =========================================
wb = Workbook()
ws = wb.active
ws.title = keyword[:30]  # 엑셀 시트 이름은 31자 제한

ws.column_dimensions['A'].width = 20
ws.column_dimensions['B'].width = 20
ws.column_dimensions['C'].width = 60
ws.column_dimensions['D'].width = 120
ws.column_dimensions['E'].width = 50
ws.column_dimensions['F'].width = 20

ws.append(['날짜', '키워드', '네이버 뉴스제목', '네이버뉴스 내용', '네이버뉴스 링크', '언론사명'])

# 웹사이트에 접속할 때 사용할 브라우저 정보
headers = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                  '(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
    'Accept-Language': 'ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7',
    'Referer': 'https://www.naver.com/',
}

# =========================================
# 보조 함수
# =========================================
def get_date_ranges(start_date, end_date, delta=timedelta(days=90)):
    """긴 기간을 90일 단위로 나눈다."""
    start_dt = datetime.strptime(start_date, '%Y.%m.%d')
    end_dt = datetime.strptime(end_date, '%Y.%m.%d')
    ranges = []
    while start_dt <= end_dt:
        temp_end_dt = min(start_dt + delta, end_dt)
        ranges.append((start_dt.strftime('%Y.%m.%d'), temp_end_dt.strftime('%Y.%m.%d')))
        start_dt = temp_end_dt + timedelta(days=1)
    return ranges


def clean_string(value):
    """엑셀에 저장할 수 없는 제어문자를 제거한다."""
    illegal = re.compile(r'[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\uD800-\uDFFF]')
    if isinstance(value, str):
        return illegal.sub('', value)
    return value


# =========================================
# 1단계: 기사 링크 수집
# =========================================
def get_links(keyword, start_date, end_date, max_pages=MAX_PAGES):
    links = []
    q = quote(keyword)
    nso_from = start_date.replace('.', '')
    nso_to = end_date.replace('.', '')

    for i in range(max_pages):
        start = i * 10 + 1
        print(f"[{start_date}~{end_date}] 검색결과 {i + 1}페이지 확인 중...")
        url = (f"https://search.naver.com/search.naver?where=news&query={q}"
               f"&sm=tab_opt&sort=0&pd=3&ds={start_date}&de={end_date}"
               f"&nso=so%3Ar%2Cp%3Afrom{nso_from}to{nso_to}&start={start}")
        try:
            response = get(url, headers=headers, timeout=10)
        except Exception as e:
            print(f"  요청 실패: {e}")
            break

        if response.status_code != 200:
            print(f"  상태코드 {response.status_code} → 중단")
            break

        # 클래스 이름 대신 기사 주소 패턴으로 찾기 (화면 개편에 덜 깨짐)
        found = re.findall(r'https://n\.news\.naver\.com/mnews/article/\d+/\d+', response.text)
        if not found:
            print("  더 이상 기사 링크가 없습니다.")
            break

        before = len(set(links))
        links.extend(found)
        if len(set(links)) == before:   # 새 링크가 없으면 마지막 페이지
            print("  새 기사가 없어 중단합니다.")
            break

        sleep(random.uniform(3, 5))

    links = list(dict.fromkeys(links))  # 중복 제거, 순서 유지
    print(f"  → 수집된 기사 링크: {len(links)}개")
    return links


# =========================================
# 2단계: 기사 본문 수집
# =========================================
def get_article(link):
    response = get(link, headers=headers, timeout=10)
    if response.status_code != 200:
        raise Exception(f"상태코드 {response.status_code}")

    soup = bs(response.text, 'html.parser')
    title = soup.select_one('div.media_end_head_title').get_text(strip=True)
    content = soup.select_one('article#dic_area').get_text(' ', strip=True)
    article_date = soup.select_one('span.media_end_head_info_datestamp_time').get_text(strip=True)

    # 언론사명: 로고 이미지의 alt 값 우선, 없으면 링크 텍스트
    press = ''
    press_img = soup.select_one('div.media_end_head_top a img')
    if press_img and press_img.has_attr('alt'):
        press = press_img['alt'].strip()
    else:
        press_a = soup.select_one('div.media_end_head_top a')
        if press_a:
            press = re.sub(r'\b(\w+)\b\s*\1', r'\1', press_a.get_text(strip=True))

    return article_date, title, content, press


def fetch_news_by_date_range(keyword, start_date, end_date):
    links = get_links(keyword, start_date, end_date)
    if not links:
        return 0

    print("뉴스 본문 크롤링을 시작합니다!")
    saved = 0
    for idx, link in enumerate(links):
        try:
            article_date, title, content, press = get_article(link)
            ws.append([
                clean_string(article_date),
                clean_string(keyword),
                clean_string(title),
                clean_string(content),
                clean_string(link),
                clean_string(press),
            ])
            saved += 1
            print(f"  ({idx + 1}/{len(links)}) {title}")
        except Exception as e:
            print(f"  ({idx + 1}/{len(links)}) 건너뜀: {link} / {e}")
        sleep(random.uniform(2, 4))
    return saved


# =========================================
# 실행
# =========================================
total = 0
for s, e in get_date_ranges(start_date, end_date):
    total += fetch_news_by_date_range(keyword, s, e)

# 원자료 폴더에 저장 (원자료는 덮어쓰지 않는다)
os.makedirs('01_raw', exist_ok=True)
today_str = date.today().strftime("%Y%m%d")
file_name = f"01_raw/naver_news_{keyword}_{start_date}_{end_date}_{today_str}.xlsx"
wb.save(file_name)

print("=" * 50)
print(f"저장 완료: {file_name}")
print(f"저장된 기사 수: {total}건")
if total == 0:
    print("※ 기사가 0건입니다. 위 로그에서 '수집된 기사 링크' 개수와 '건너뜀' 메시지를 확인하세요.")
