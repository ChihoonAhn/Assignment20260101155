import re
import os
import random
from time import sleep
from urllib.parse import quote, urlparse, parse_qs
from datetime import datetime, timedelta, date

import requests
from bs4 import BeautifulSoup as bs
from openpyxl import Workbook

# =========================================
# 사용자 입력 (이 세 줄만 수정하세요)
# =========================================
keyword = '암모니아'
start_date = '2026.11.01'
end_date = '2026.11.30'

MAX_PAGES = 10   # 기간별 최대 검색결과 페이지 수 (페이지당 약 10건)

# (선택) 네이버 검색 API 키. 없으면 그대로 두세요.
# 검색 페이지가 막힐 때(Colab 같은 해외 서버)만 대신 쓰입니다.
# 키는 코드에 쓰지 말고 환경변수 NAVER_CLIENT_ID / NAVER_CLIENT_SECRET에 넣습니다.
NAVER_CLIENT_ID = os.environ.get('NAVER_CLIENT_ID', '')
NAVER_CLIENT_SECRET = os.environ.get('NAVER_CLIENT_SECRET', '')

# =========================================
# 엑셀 파일 준비
# =========================================
wb = Workbook()
ws = wb.active
ws.title = re.sub(r'[\\/*?:\[\]]', '_', keyword)[:30]  # 시트 이름 금지문자 제거, 31자 제한

for col, width in zip('ABCDEF', [20, 20, 60, 120, 50, 20]):
    ws.column_dimensions[col].width = width

ws.append(['날짜', '키워드', '네이버 뉴스제목', '네이버뉴스 내용', '네이버뉴스 링크', '언론사명'])

# 웹사이트에 접속할 때 사용할 브라우저 정보
headers = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                  '(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
    'Accept-Language': 'ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7',
    'Referer': 'https://www.naver.com/',
}

# 쿠키를 유지하는 세션 (네이버 첫 화면을 먼저 열어 쿠키를 받아 둔다)
session = requests.Session()
session.headers.update(headers)
try:
    session.get('https://www.naver.com/', timeout=10)
except Exception:
    pass

os.makedirs('debug', exist_ok=True)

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


BLOCK_WORDS = ['비정상적인', '자동입력 방지', 'captcha', '일시적으로 제한', 'unusual traffic']


def looks_blocked(text):
    """네이버가 접속을 막았을 때 나오는 화면인지 확인한다."""
    low = text.lower()
    return any(w.lower() in low for w in BLOCK_WORDS)


def extract_article_links(text):
    """검색 결과 HTML/JSON에서 네이버뉴스 기사 주소를 모두 찾아 한 가지 형식으로 맞춘다."""
    # 새 검색 화면은 기사 주소를 JSON 안에 넣는데, 이때 '/'가 '\/'로 바뀌어 있다
    text = (text.replace('\\/', '/')
                .replace('\\u002F', '/').replace('\\u002f', '/')
                .replace('\\u0026', '&').replace('&amp;', '&'))
    links = []

    # 1) n.news.naver.com/mnews/article/언론사번호/기사번호  (또는 /article/...)
    for oid, aid in re.findall(r'n\.news\.naver\.com/(?:mnews/)?article/(\d{3})/(\d{6,})', text):
        links.append((oid, aid))

    # 2) 옛 형식: news.naver.com/main/read.naver?...oid=..&aid=..
    for m in re.findall(r'news\.naver\.com/main/read\.n(?:aver|hn)\?[^"\'<>\s]+', text):
        qs = parse_qs(urlparse('https://' + m).query)
        if 'oid' in qs and 'aid' in qs:
            links.append((qs['oid'][0], qs['aid'][0]))

    # 3) 스포츠·연예 기사
    for _, oid, aid in re.findall(
            r'm\.(sports|entertain)\.naver\.com/(?:[a-z]+/)?article/(\d{3})/(\d{6,})', text):
        links.append((oid, aid))

    return [f'https://n.news.naver.com/mnews/article/{o}/{a}' for o, a in links]


def search_urls(q, start_date, end_date, start):
    """같은 검색을 세 가지 주소로 준비한다. 앞의 것이 막히면 다음 것을 쓴다."""
    nso_from = start_date.replace('.', '')
    nso_to = end_date.replace('.', '')
    common = (f"query={q}&sort=0&pd=3&ds={start_date}&de={end_date}"
              f"&nso=so%3Ar%2Cp%3Afrom{nso_from}to{nso_to}&start={start}")
    return [
        ('PC검색', f"https://search.naver.com/search.naver?where=news&sm=tab_opt&{common}"),
        ('모바일검색', f"https://m.search.naver.com/search.naver?where=m_news&sm=mtb_opt&{common}"),
        ('더보기API', f"https://s.search.naver.com/p/newssearch/search.naver?where=news&{common}"),
    ]


# =========================================
# 1단계: 기사 링크 수집
# =========================================
def get_links_from_search(keyword, start_date, end_date, max_pages=MAX_PAGES):
    links = []
    q = quote(keyword)

    for i in range(max_pages):
        start = i * 10 + 1
        print(f"[{start_date}~{end_date}] 검색결과 {i + 1}페이지 확인 중...")

        found = []
        for name, url in search_urls(q, start_date, end_date, start):
            try:
                response = session.get(url, timeout=10)
            except Exception as e:
                print(f"  {name}: 요청 실패 {e}")
                continue

            text = response.text
            blocked = looks_blocked(text)
            found = extract_article_links(text)
            print(f"  {name}: 상태코드 {response.status_code}, 크기 {len(text):,}자, "
                  f"차단 의심 {'예' if blocked else '아니오'}, 기사 링크 {len(set(found))}개")

            if i == 0 and not found:
                # 원인 확인용으로 첫 페이지 응답을 저장
                path = f"debug/{name}_{start_date}.html"
                with open(path, 'w', encoding='utf-8') as f:
                    f.write(text)
                print(f"    → 응답을 {path}에 저장했습니다.")

            if response.status_code == 200 and found:
                break   # 이 주소로 찾았으면 다른 주소는 시도하지 않음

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


def get_links_from_api(keyword, start_date, end_date):
    """(선택) 네이버 검색 API로 기사 링크를 찾는다. 키가 있을 때만 쓴다.
    API는 기간을 정할 수 없어서 최신순으로 받은 뒤 날짜로 거른다 (최대 1,000건)."""
    if not (NAVER_CLIENT_ID and NAVER_CLIENT_SECRET):
        return []
    print("  검색 페이지에서 찾지 못해 네이버 검색 API로 다시 찾습니다.")
    s_dt = datetime.strptime(start_date, '%Y.%m.%d').date()
    e_dt = datetime.strptime(end_date, '%Y.%m.%d').date()
    api_headers = {'X-Naver-Client-Id': NAVER_CLIENT_ID,
                   'X-Naver-Client-Secret': NAVER_CLIENT_SECRET}
    links = []
    for start in range(1, 1001, 100):
        r = requests.get('https://openapi.naver.com/v1/search/news.json',
                         params={'query': keyword, 'display': 100, 'start': start, 'sort': 'date'},
                         headers=api_headers, timeout=10)
        if r.status_code != 200:
            print(f"  API 상태코드 {r.status_code}: {r.text[:200]}")
            break
        items = r.json().get('items', [])
        if not items:
            break
        oldest = None
        for it in items:
            pub = datetime.strptime(it['pubDate'], '%a, %d %b %Y %H:%M:%S %z').date()
            oldest = pub
            if s_dt <= pub <= e_dt:
                links.extend(extract_article_links(it.get('link', '')))
        if oldest and oldest < s_dt:
            break
        sleep(0.5)
    links = list(dict.fromkeys(links))
    print(f"  → API로 수집된 기사 링크: {len(links)}개")
    return links


# =========================================
# 2단계: 기사 본문 수집
# =========================================
def first_text(soup, selectors, sep=''):
    """여러 후보 위치 중 처음으로 글자가 있는 곳의 텍스트를 돌려준다."""
    for sel in selectors:
        tag = soup.select_one(sel)
        if tag and tag.get_text(strip=True):
            return tag.get_text(sep, strip=True)
    return ''


def meta(soup, prop):
    tag = soup.select_one(f'meta[property="{prop}"]') or soup.select_one(f'meta[name="{prop}"]')
    return tag['content'].strip() if tag and tag.has_attr('content') else ''


def get_article(link):
    response = session.get(link, timeout=10)   # 스포츠·연예 기사는 자동으로 다른 주소로 넘어간다
    if response.status_code != 200:
        raise Exception(f"상태코드 {response.status_code}")

    soup = bs(response.text, 'html.parser')

    title = first_text(soup, ['div.media_end_head_title', 'h2#title_area',
                              'h2.ArticleHead_article_title', 'h4.title']) or meta(soup, 'og:title')
    content = first_text(soup, ['article#dic_area', 'div#newsct_article', 'div._article_content',
                                'div#newsEndContents', 'div#articeBody'], ' ')
    if not content:
        content = meta(soup, 'og:description')

    date_tag = soup.select_one('span.media_end_head_info_datestamp_time')
    if date_tag and date_tag.has_attr('data-date-time'):
        article_date = date_tag['data-date-time']
    elif date_tag:
        article_date = date_tag.get_text(strip=True)
    else:
        article_date = meta(soup, 'article:published_time') or first_text(soup, ['span.date', 'em.date'])

    # 언론사명: 로고 이미지의 alt 값 우선, 없으면 링크 텍스트, 그다음 메타 정보
    press = ''
    press_img = soup.select_one('div.media_end_head_top a img')
    if press_img and press_img.has_attr('alt'):
        press = press_img['alt'].strip()
    else:
        press_a = soup.select_one('div.media_end_head_top a')
        if press_a:
            press = re.sub(r'\b(\w+)\b\s*\1', r'\1', press_a.get_text(strip=True))
    if not press:
        press = (meta(soup, 'twitter:creator') or meta(soup, 'og:article:author')).split('|')[0].strip()

    if not title or not content:
        raise Exception("제목 또는 본문을 찾지 못함")
    return article_date, title, content, press


def fetch_news_by_date_range(keyword, start_date, end_date):
    links = get_links_from_search(keyword, start_date, end_date)
    if not links:
        links = get_links_from_api(keyword, start_date, end_date)
    if not links:
        return 0

    print("뉴스 본문 크롤링을 시작합니다!")
    saved = 0
    for idx, link in enumerate(links):
        try:
            article_date, title, content, press = get_article(link)
            ws.append([clean_string(v) for v in (article_date, keyword, title, content, link, press)])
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
    print("※ 기사가 0건입니다. 위 로그의 '상태코드', '차단 의심', '기사 링크' 값을 확인하세요.")
    print("  - 차단 의심이 '예'이거나 상태코드가 403이면 네이버가 이 서버(예: Colab)를 막은 것입니다.")
    print("    내 컴퓨터에서 실행하거나, NAVER_CLIENT_ID / NAVER_CLIENT_SECRET을 설정해 API로 찾으세요.")
    print("  - debug/ 폴더에 저장된 HTML을 열면 네이버가 실제로 보낸 화면을 볼 수 있습니다.")
