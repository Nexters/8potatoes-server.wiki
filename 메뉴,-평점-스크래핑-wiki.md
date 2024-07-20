# `venv`를 이용한 가상 환경 설정

> Python 3.3 이상부터는 기본 라이브러리로 `venv`가 포함되어 있음

```sh
# 가상환경 생성(최초 1회 필요)
python -m venv myenv
# 가상환경 활성화
source venv/bin/activate
# 가상환경 비활성화
deactivate
```

# 메뉴, 평점 스크래핑 코드

```python
from selenium.webdriver.common.by import By
from urllib3.util.retry import Retry
from requests.adapters import HTTPAdapter
from openpyxl import Workbook
from bs4 import BeautifulSoup
from selenium import webdriver
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.keys import Keys
import time
import datetime
import requests

# url
url = 'https://m.place.naver.com/restaurant/1085956231/review/visitor?entry=ple&reviewSort=recent'

# Webdriver headless mode setting
options = webdriver.ChromeOptions()
#options.add_argument('headless')
options.add_argument('window-size=1920x1080')
options.add_argument("disable-gpu")

# BS4 setting for secondary access
session = requests.Session()
headers = {
    "User-Agent": "user value"}

retries = Retry(total=5,
                backoff_factor=0.1,
                status_forcelist=[500, 502, 503, 504])

session.mount('http://', HTTPAdapter(max_retries=retries))

# New xlsx file
now = datetime.datetime.now()
xlsx = Workbook()
list_sheet = xlsx.create_sheet('output')
list_sheet.append(['nickname', 'content', 'date', 'revisit'])

# Start crawling/scraping!
try:
    # Get the path to the ChromeDriver executable
    chrome_driver_path = ChromeDriverManager().install()

    # Initialize the WebDriver
    driver = webdriver.Chrome(executable_path=chrome_driver_path, options=options)
    res = driver.get(url)
    driver.implicitly_wait(30)

    # Pagedown
    driver.find_element(By.TAG_NAME, 'body').send_keys(Keys.PAGE_DOWN)

    try:
        while True:
            driver.find_element(By.XPATH, '//*[@id="app-root"]/div/div/div/div[6]/div[2]/div[3]/div[2]/div/a').click()
            time.sleep(0.4)
    except Exception as e:
        print('finish')

    time.sleep(25)
    html = driver.page_source
    bs = BeautifulSoup(html, 'lxml')
    reviews = bs.select('li.YeINN')

    for r in reviews:
        nickname = r.select_one('div.VYGLG')
        content = r.select_one('div.ZZ4OK.IwhtZ')
        date = r.select('div._7kR3e>span.tzZTd>time')[0]
        revisit = r.select('div._7kR3e>span.tzZTd')[1]

        # exception handling
        nickname = nickname.text if nickname else ''
        content = content.text if content else ''
        date = date.text if date else ''
        revisit = revisit.text if revisit else ''
        time.sleep(0.06)

        print(nickname, '/', content, '/', date, '/', revisit)
        list_sheet.append([nickname, content, date, revisit])
        time.sleep(0.06)
    # Save the file
    file_name = 'naver_review_' + now.strftime('%Y-%m-%d_%H-%M-%S') + '.xlsx'
    xlsx.save(file_name)

except Exception as e:
    print(e)
    # Save the file(temp)
    file_name = 'naver_review_' + now.strftime('%Y-%m-%d_%H-%M-%S') + '.xlsx'
    xlsx.save(file_name)
```


# 리뷰 스크래핑 코드

```python
from selenium.webdriver.common.by import By
from urllib3.util.retry import Retry
from requests.adapters import HTTPAdapter
from openpyxl import Workbook
from bs4 import BeautifulSoup
from selenium import webdriver
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.keys import Keys
import time
import datetime
import requests

# 크롤링할 URL 설정
# url = 'https://m.place.naver.com/place/1799529141/review/visitor?entry=ple&reviewSort=recent' # 통일로휴>게소
url = 'https://m.place.naver.com/place/21714501/review/visitor?entry=ple&reviewSort=recent' # 덕평자연휴게>소(강릉방향)

# 새로운 엑셀 파일 생성
now = datetime.datetime.now()
xlsx = Workbook()
list_sheet = xlsx.create_sheet('output')
list_sheet.append(['nickname', 'content', 'date', 'revisit'])  # 컬럼명 추가

# WebDriver 설정 (헤드리스 모드 주석 처리됨)
options = webdriver.ChromeOptions()
# options.add_argument('headless')  # 헤드리스 모드 (화면 표시 없이 실행)
options.add_argument('window-size=1920x1080')
options.add_argument("disable-gpu")

# requests 설정
session = requests.Session()
headers = {
    "User-Agent": "user value"
}

retries = Retry(total=5, backoff_factor=0.1, status_forcelist=[500, 502, 503, 504])
session.mount('http://', HTTPAdapter(max_retries=retries))

# 크롤링 및 스크래핑 시작
try:
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=options)
    driver.get(url)
    driver.implicitly_wait(30)

    # 페이지 아래로 스크롤
    driver.find_element(By.TAG_NAME, 'body').send_keys(Keys.PAGE_DOWN)
    time.sleep(2)  # 페이지 로딩 대기

    # "더보기" 버튼 클릭하여 모든 리뷰 로드
    while True:
        try:
            driver.find_element(By.XPATH, '//*[@id="app-root"]/div/div/div/div[6]/div[2]/div[3]/div[2]/div/a').click()
            time.sleep(0.4)  # 클릭 후 대기 시간
        except Exception:
            print('모든 리뷰를 로드했습니다.')
            break

    time.sleep(25)  # 페이지 완전 로딩 대기
    html = driver.page_source
    bs = BeautifulSoup(html, 'html.parser')  # 'lxml' 대신 'html.parser' 사용
    reviews = bs.select('li.owAeM')
    
    # 리뷰 데이터 추출 및 엑셀에 저장
    for r in reviews:
        nickname = r.select_one('div.qgLL3 > span.P9EZi')
        content = r.select_one('div.vg7Fp > a > span.zPfVt')
        date = r.select_one('div.D40bm > span.CKUdu > time')
        revisit = r.select_one('div.D40bm > span:nth-child(2)')

        # 예외 처리
        nickname = nickname.text if nickname else ''
        content = content.text if content else ''
        date = date.text if date else ''
        revisit = revisit.text if revisit else ''

        print(nickname, '/', content, '/', date, '/', revisit)
        list_sheet.append([nickname, content, date, revisit])
        time.sleep(0.06)  # 각 리뷰당 대기 시간

    # 파일 저장
    file_name = 'naver_review_' + now.strftime('%Y-%m-%d_%H-%M-%S') + '.xlsx'
    xlsx.save(file_name)

except Exception as e:
    print(e)
    # 예외 발생 시 파일 저장
    file_name = 'error_naver_review_' + now.strftime('%Y-%m-%d_%H-%M-%S') + '.xlsx'
    xlsx.save(file_name)
```