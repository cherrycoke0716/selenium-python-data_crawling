import urllib.request
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.common.exceptions import NoSuchElementException, TimeoutException 
from selenium.webdriver.chrome.options import Options 
from bs4 import BeautifulSoup
import time
import re
import pandas as pd
from dotenv import load_dotenv
import os
from pathlib import Path
import json
import uuid  

# --- .env 파일 경로 설정 ---
current_file_path = Path(__file__)
core_dir_path = current_file_path.parent
dotenv_path = os.path.join(core_dir_path, ".env")
print(f".env 파일을 찾는 경로: {dotenv_path}")
load_dotenv(dotenv_path=dotenv_path)

# --- 셀레니움 드라이버 설정 ---
options = webdriver.ChromeOptions()
options.add_experimental_option("excludeSwitches", ["enable-logging"])
options.add_experimental_option("useAutomationExtension", False) 
# options.add_argument('--headless') # 백그라운드 실행
driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)

# --- 네이버 API 설정 ---
client_id = os.getenv("MY_NAVER_api_ID")
client_secret = os.getenv("MY_NAVER_api_Secret")

# --- 1. (수정됨) API 반복 호출로 1,000개 링크 수집 ---
quote = input("검색어를 입력하세요: ")
encText = urllib.parse.quote(quote)

blog_data = [] # 1,000개의 링크와 제목을 저장할 최종 리스트
print(f"\n---  API 호출 시작 (최대 1,000개 수집) ---")

for start_index in range(1, 251, 100): 
    # display=100 (고정), start=start_index (변경)
    url = (f"https://openapi.naver.com/v1/search/blog?query={encText}"
           f"&display=100&start={start_index}")

    print(f"API 호출 중 (start={start_index})...")

    try:
        request = urllib.request.Request(url)
        request.add_header("X-Naver-Client-Id", client_id)
        request.add_header("X-Naver-Client-Secret", client_secret)

        response = urllib.request.urlopen(request)
        rescode = response.getcode()

        if rescode == 200: 
            response_body = response.read()
            body = response_body.decode('utf-8')
            data = json.loads(body)
            items_list = data.get('items', [])
            
            if not items_list: # API가 아이템을 더 이상 반환하지 않으면 중지
                print("  (더 이상 검색 결과가 없어 중단합니다.)")
                break

            # --- 2. JSON 파싱 및 blog_data 리스트에 추가 ---
            for item in items_list:
                link = item.get('link', '')
                title = BeautifulSoup(item.get('title', ''), 'html.parser').get_text()
                if not link or not title:
                    continue
                
                b = link.replace('?Redirect=Log&logNo=','/')
                if 'blog.naver.com' in b: # 'naver.blog.com' -> 'blog.naver.com'
                    blog_data.append({"url": b, "title": title})
        
        else:
            print(f"Error Code: {rescode}")
            break # 오류 발생 시 반복 중단

    except Exception as e:
        print(f"  [오류] API 호출 중 예외 발생: {e}")
        break # 예외 발생 시 반복 중단
    
    # API에 과도한 요청을 피하기 위한 0.2초 대기
    time.sleep(0.2) 

print(f"\n--- API 호출 완료 ---")
print(f"--- 총 {len(blog_data)}개의 유효한 네이버 블로그를 찾았습니다 ---")


# --- 3.  스크래핑과 키워드 추출 동시 진행 ---
keywords = ["효능", "허브티 효능", "이완", "휴식", "진정"] 

exclude_keywords = [
    "고양이", "강아지", "반려동물", "펫", "댕댕이", "냥이", "라오스", "TV", "카페", "여행", "맛집", "세트", "할인", "수수료", "광고", "과일", "뷰티", "피부"
]

# 3-3.  걸러낼 잡음(Junk) 패턴 (이 패턴이 포함된 줄은 제외)
junk_patterns = [
    "http", "www.", ".com", ".net", "co.kr", # URL 패턴
    "이웃추가", "서로이웃", "서이추",         # 네이버 블로그 버튼
    "Copyright", "ⓒ", "무단 전재", "재배포 금지" # 저작권 문구
]

vector_data_to_store = [] 
output_filename = "crawled_data.jsonl"
excel_filename = "crawled_data.xlsx"

print("\n--- 📜 블로그 본문 스크래핑 시작 ---")

for blog in blog_data:
    try:
        print(f"스크래핑 중: {blog['url']}")
        driver.get(blog['url'])
        
        # WebDriverWait으로 mainFrame이 나타날 때까지 최대 5초 대기
        WebDriverWait(driver, 5).until(
            lambda d: d.find_element(By.ID, "mainFrame")
        )
        driver.switch_to.frame("mainFrame")
        
        text_content = "" 
        try:
            # 신버전 (se-main-container)이 로드될 때까지 3초 대기
            text_content = WebDriverWait(driver, 3).until(
                lambda d: d.find_element(By.CSS_SELECTOR, 'div.se-main-container')
            ).text
        except TimeoutException: # 3초 안에 신버전이 로드되지 않으면 구버전 시도
            try:
                text_content = driver.find_element(By.CSS_SELECTOR,'div#content-area').text
            except NoSuchElementException:
                print(f"  [경고] 본문 컨테이너(신/구)를 찾지 못함: {blog['url']}")
                driver.switch_to.default_content() 
                continue 

# --- 4.  문장 분리 및 3중 필터링 ---
        if not text_content: 
            driver.switch_to.default_content()
            continue
        
        # 1.  마침표(.) 대신 줄바꿈(\n)으로 텍스트를 나눔
        lines = text_content.split('\n')
        
        for line in lines:
            cleaned_line = line.strip() # 문장(줄) 앞뒤 공백 제거

            # 2.  3중 필터링 로직 적용
            if cleaned_line and len(cleaned_line) > 15: # (필터 1: 너무 짧은 줄 제외)
                
                # (필터 2: 포함 키워드가 1개 이상 있는지 검사)
                found_keywords = [k for k in keywords if k in cleaned_line]
                
                if found_keywords: # 포함 키워드가 있다면,
                    
                    # (필터 3: 제외 키워드나 잡음 패턴이 *없는지* 검사)
                    has_exclude = any(ex_k in cleaned_line for ex_k in exclude_keywords)
                    has_junk = any(junk in cleaned_line for junk in junk_patterns)
                    
                    if not has_exclude and not has_junk: # <- 둘 다 없을 때만 통과
                        
                        # 3. (맵핑) 데이터 객체 생성
                        data_object = {
                            "id": str(uuid.uuid4()), 
                            "text_to_embed": cleaned_line, # 마침표가 없으므로 .을 붙이지 않음
                            "metadata": {
                                "source_query": quote, 
                                "blog_url": blog['url'], 
                                "blog_title": blog['title'], 
                                "matched_keywords": found_keywords 
                            }
                        }
                        vector_data_to_store.append(data_object)

        driver.switch_to.default_content() # iframe 탈출

    except Exception as e:
        print(f"  [오류] {blog['url']} 전체 스크래핑 실패: {e}")
        try:
            driver.switch_to.default_content() 
        except: pass # 드라이버가 이미 닫혔을 경우 대비
        continue 

print("--- 🏁 스크래핑 및 추출 완료 ---")
driver.quit() # 브라우저 종료

# --- 5.jsonl 파일로 저장 ---
print(f"\n--- 💾 {output_filename} 파일로 저장 시작 ---")
try:
    with open(output_filename, 'w', encoding='utf-8') as f:
        for data_object in vector_data_to_store:
            json_string = json.dumps(data_object, ensure_ascii=False)
            f.write(json_string + '\n')
    print(f"--- 💾 저장 완료 (총 {len(vector_data_to_store)}개 라인) ---")
    print(f"파일 위치: {os.path.abspath(output_filename)}")
except Exception as e:
    print(f"  [오류] jsonl 파일 저장 실패: {e}")

# --- 6. 엑셀 파일로 저장 (불법/제어 문자 제거 기능 추가) ---
print(f"\n--- 📊 {excel_filename} 파일로 저장 시작 ---")

# 6-1. 엑셀에 저장하기 위해 '평평한' 데이터 리스트를 새로 만듭니다.
data_for_excel = []

# 6-1-1. 엑셀(XML)이 거부하는 불법 제어 문자를 제거하기 위한 정규식

# \x00-\x08, \x0B, \x0C, \x0E-\x1F 범위의 문자들을 찾습니다.
illegal_xml_chars_re = re.compile(r'[\x00-\x08\x0B\x0C\x0E-\x1F]')

for item in vector_data_to_store:
    
    # 6-2. (수정) 저장할 텍스트 데이터를 정규식으로 '살균(sanitize)'합니다.
    try:
        # '추출된 문장'에서 불법 문자 제거
        cleaned_text = illegal_xml_chars_re.sub('', item['text_to_embed'])
        # '블로그 제목'에서도 불법 문자 제거
        cleaned_title = illegal_xml_chars_re.sub('', item['metadata'].get('blog_title', ''))
    except TypeError: 
        # 혹시 텍스트가 아닌 값이 들어올 경우를 대비한 예외 처리
        cleaned_text = str(item['text_to_embed'])
        cleaned_title = str(item['metadata'].get('blog_title', ''))

    # 6-3. '평평한' 데이터 행(row) 생성
    flat_row = {
        "id": item['id'],
        "추출된 문장": cleaned_text, # <- 살균된 텍스트로 저장
        "검색어": item['metadata'].get('source_query'),
        "블로그 URL": item['metadata'].get('blog_url'),
        "블로그 제목": cleaned_title, # <- 살균된 제목으로 저장
        "발견된 키워드": ", ".join(item['metadata'].get('matched_keywords', []))
    }
    data_for_excel.append(flat_row)

# 6-4. DataFrame 생성
if data_for_excel:
    try:
        df = pd.DataFrame(data_for_excel)
        
        # 6-5. 엑셀 파일로 저장
        df.to_excel(excel_filename, index=False, engine='openpyxl')

        print(f"--- 💾 엑셀 저장 완료 ---")
        print(f"파일 위치: {os.path.abspath(excel_filename)}")

    except Exception as e:
        # 이제 이 오류가 아닌 다른 오류가 나거나, 성공할 것입니다.
        print(f"  [오류] 엑셀 파일 저장 실패: {e}") 
else:
    print("--- 📊 엑셀로 저장할 데이터가 없습니다. ---")

# --- 7. (기존과 동일) 저장된 데이터 샘플 3개 출력 ---
# ... (이후 코드는 동일)