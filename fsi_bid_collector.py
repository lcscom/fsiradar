#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import argparse
import io
import json
import re
import socket
import traceback
import time
import csv
import logging
import smtplib
import concurrent.futures
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from dataclasses import dataclass, replace
from datetime import datetime, timedelta, timezone
from typing import List, Dict

import requests
from bs4 import BeautifulSoup

try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.support.ui import WebDriverWait
    from webdriver_manager.chrome import ChromeDriverManager
    HAS_SELENIUM = True
except ImportError:
    HAS_SELENIUM = False

# ==========================================
# 0. 로깅 및 기본 설정
# ==========================================
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
)

@dataclass
class UnifiedNotice:
    bank: str
    date_str: str
    title: str
    url: str
    is_new: bool = False
    deadline: str = ""              # 마감일 YYYY-MM-DD (알아낸 경우만)

def retry(retries=3, delay=2):
    def decorator(func):
        def wrapper(*args, **kwargs):
            for attempt in range(1, retries + 1):
                try:
                    return func(*args, **kwargs)
                except Exception as e:
                    logging.warning(f"[{func.__name__}] {attempt}/{retries} 시도 실패: {e}")
                    if attempt == retries:
                        logging.error(f"[{func.__name__}] 최종 실패.")
                        raise                       # 빈 목록을 돌려주면 '공고 0건'으로 오인되므로 실패로 알린다
                    time.sleep(delay)
        return wrapper
    return decorator

def write_text_safe(path: str, text: str, encoding: str = "utf-8", newline=None) -> str:
    """임시 파일에 쓴 뒤 바꿔치기. 대상이 Excel 등에서 열려 있으면 다른 이름으로 저장하고 실제 경로를 돌려준다(못 쓰면 '')"""
    tmp = f"{path}.tmp{os.getpid()}"
    try:
        with open(tmp, "w", encoding=encoding, newline=newline) as f:
            f.write(text)
        for i in range(3):
            try:
                os.replace(tmp, path)
                return path
            except PermissionError:
                time.sleep(0.5)
        root, ext = os.path.splitext(path)
        alt = f"{root}_{datetime.now():%H%M%S}{ext}"
        os.replace(tmp, alt)
        logging.warning(f"{os.path.basename(path)} 이(가) 다른 프로그램에서 열려 있어 {os.path.basename(alt)} 로 저장했습니다.")
        return alt
    except Exception as e:
        logging.error(f"{os.path.basename(path)} 저장 실패({type(e).__name__}) - 나머지 작업은 계속합니다.")
        try: os.remove(tmp)
        except OSError: pass
        return ""


def write_csv_safe(path: str, rows) -> str:
    buf = io.StringIO()
    csv.writer(buf).writerows(rows)
    return write_text_safe(path, buf.getvalue(), encoding="utf-8-sig", newline="")


def read_json(path: str) -> dict:
    if not path or not os.path.exists(path):
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except Exception as e:
        logging.warning(f"{os.path.basename(path)} 읽기 실패({type(e).__name__}) → 새로 만듭니다.")
        return {}


def redact(text: str) -> str:
    """로그·상태 파일에 인증키가 남지 않게 가린다"""
    return re.sub(r"(serviceKey=)[^&\s'\")]+", r"\1***", str(text), flags=re.I)


def single_instance(path: str):
    """같은 폴더에서 두 번 동시에 도는 것을 막는 잠금. 프로세스가 죽으면 운영체제가 자동으로 푼다. 이미 실행 중이면 None"""
    f = open(path, "a+")
    try:
        if os.name == "nt":
            import msvcrt
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
        return f
    except OSError:
        f.close()
        return None


def wait_network(max_wait: int = 300) -> bool:
    """PC가 막 켜져 인터넷이 아직 안 붙은 경우 최대 max_wait초 기다린다"""
    end = time.time() + max_wait
    while True:
        for host in ("smtp.gmail.com", "www.kbstar.com"):
            try:
                socket.create_connection((host, 443 if host.startswith("www") else 465), timeout=5).close()
                return True
            except OSError:
                pass
        if time.time() >= end:
            logging.warning("인터넷 연결을 확인하지 못했지만 수집을 시도합니다.")
            return False
        logging.info("인터넷 연결을 기다리는 중...")
        time.sleep(15)


def _cutoff(days: int) -> datetime:
    return (datetime.now() - timedelta(days=days)).replace(hour=0, minute=0, second=0, microsecond=0)

def check_is_new(dt_obj: datetime) -> bool:
    if not dt_obj:
        return False
    today = datetime.now().date()
    yesterday = today - timedelta(days=1)
    target_date = dt_obj.date()
    return target_date in (today, yesterday)

# ==========================================
# 1. 기관별 파싱 로직
# ==========================================

@retry(retries=3, delay=3)
def scrape_kb(days: int) -> List[UnifiedNotice]:
    logging.info("[KB국민은행] 수집 시작")
    cutoff_date = _cutoff(days)
    session = requests.Session()
    list_url = "https://omoney.kbstar.com/quics?page=C018592"
    headers = {"User-Agent": "Mozilla/5.0"}
    
    results = []
    page, stop, first_html = 1, False, ""
    while not stop:
        if page == 1:
            r = session.get(list_url, headers=headers, timeout=10)
            first_html = html = r.text
        else:
            form = BeautifulSoup(first_html, "html.parser").find("form", id=lambda x: x and x.startswith("pageinput"))
            if not form: break
            form_data = {inp.get("name"): inp.get("value", "") for inp in form.find_all("input") if inp.get("name")}
            form_data.update({"viewPage": str(page), "NEXT_TAG_PAGE": str(page)})
            action = form.get("action", "")
            if not action.startswith("http"): action = f"https://omoney.kbstar.com/{action.lstrip('/')}"
            html = session.post(action, data=form_data, headers=headers, timeout=10).text
            
        table = BeautifulSoup(html, "html.parser").select_one("table.tbl_list")
        if not table: break
        
        valid = 0
        for tr in table.find_all("tr"):
            t_td, d_td = tr.select_one("td.left"), tr.select_one("td.date")
            if not (t_td and d_td): continue
            
            date_str = d_td.get_text(strip=True)
            dt_obj = None
            try:
                dt_obj = datetime.strptime(date_str, "%Y.%m.%d")
                if dt_obj < cutoff_date: stop = True; break
            except: pass
            
            a_tag = t_td.select_one("a")
            detail_url = list_url
            if a_tag and "fs_gotoView" in a_tag.get("onclick", ""):
                bid, aid = [p.strip() for p in a_tag["onclick"].split("fs_gotoView(")[1].split(")")[0].split(",")]
                detail_url = f"{list_url}&boardId={bid}&compId=b031439&articleId={aid}&bbsMode=view&viewPage=1"

            results.append(UnifiedNotice(
                bank="KB국민은행", date_str=date_str, title=t_td.get_text(strip=True), url=detail_url,
                is_new=check_is_new(dt_obj)
            ))
            valid += 1
        if stop or valid == 0: break
        page += 1
        
    logging.info(f"[KB국민은행] 완료 ({len(results)}건)")
    return results

@retry(retries=3, delay=3)
def scrape_hana(days: int) -> List[UnifiedNotice]:
    logging.info("[하나금융TI] 수집 시작")
    cutoff_date = _cutoff(days)
    LOGIN_URL = "https://tipartner.hanati.co.kr/spLogin.do"
    LIST_API = "https://tipartner.hanati.co.kr/sp/mn/bidding/bidNoticeLink.do"
    
    session = requests.Session()
    headers = {"User-Agent": "Mozilla/5.0", "Referer": LOGIN_URL, "X-Requested-With": "XMLHttpRequest"}
    
    results = []
    page, stop = 1, False
    while not stop:
        resp = session.get(LOGIN_URL, headers=headers, timeout=10)
        csrf = BeautifulSoup(resp.text, "html.parser").find("meta", {"name": "_csrf"}).get("content")
        headers["X-CSRF-TOKEN"] = csrf
        
        r = session.post(LIST_API, headers=headers, data={"post_no": "", "page": str(page), "_csrf": csrf}, timeout=10)
        table = BeautifulSoup(r.text, "html.parser").select_one("table.notice")
        if not table or len(table.find_all("tr")) <= 1: break
        
        for tr in table.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) < 5: continue
            
            date_str = tds[4].get_text(strip=True)
            dt_obj = None
            try:
                dt_obj = datetime.strptime(date_str, "%Y-%m-%d")
                if dt_obj < cutoff_date: stop = True; break
            except: pass
                
            results.append(UnifiedNotice(
                bank="하나금융TI", date_str=date_str, title=tds[1].get_text(strip=True), url=LOGIN_URL,
                is_new=check_is_new(dt_obj)
            ))
        if stop: break
        page += 1
        
    logging.info(f"[하나금융TI] 완료 ({len(results)}건)")
    return results

@retry(retries=2, delay=5)
def scrape_ibk(days: int) -> List[UnifiedNotice]:
    logging.info("[IBK기업은행] 수집 시작")
    if not HAS_SELENIUM:
        logging.warning("[IBK기업은행] Selenium 미설치로 수집 생략")
        return []
        
    cutoff_date = _cutoff(days)
    options = Options()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
    results = []
    
    try:
        url = "https://epro.ibksystem.co.kr/sp/login/bidding/biddingNoticeLink.do"
        driver.get(url)
        WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.XPATH, "//table")))
        
        page, stop = 1, False
        while not stop:
            table = BeautifulSoup(driver.page_source, "html.parser").find("table")
            if not table: break
            
            valid_in_page = 0
            for tr in table.find_all("tr"):
                tds = tr.find_all("td")
                if len(tds) < 6: continue
                
                notice_no = tds[1].get_text(strip=True)
                title_td = tds[3]
                title = title_td.get_text(strip=True)
                date_str = tds[4].get_text(strip=True)
                
                a_tag = title_td.find("a")
                data_id = a_tag.get("data-id") if a_tag else ""
                # 상세는 원래 POST 폼(rfx_id, bid_cls_tmp)이지만 같은 값을 GET으로 넘겨도 상세가 열린다
                bid_cls = "spbidnoti"
                m_cls = re.search(r"biddingNoticeLink\(\s*'[^']*'\s*,\s*'([^']+)'", (a_tag.get("onclick") or "")) if a_tag else None
                if m_cls: bid_cls = m_cls.group(1)
                detail_url = f"{url}?rfx_id={data_id}&bid_cls_tmp={bid_cls}&page=1" if data_id else url
                
                dt_obj = None
                for fmt in ("%Y/%m/%d", "%Y.%m.%d", "%Y-%m-%d"):
                    try: dt_obj = datetime.strptime(date_str, fmt); break
                    except: pass
                
                if dt_obj and dt_obj < cutoff_date:
                    stop = True; break
                    
                results.append(UnifiedNotice(
                    bank="IBK기업은행", date_str=date_str, title=title, url=detail_url,
                    is_new=check_is_new(dt_obj)
                ))
                valid_in_page += 1
                
            if stop or valid_in_page == 0: break
            page += 1
            try:
                driver.find_element(By.XPATH, f"//a[normalize-space(text())='{page}']").click()
                time.sleep(1.5)
            except: break
    finally:
        driver.quit()
        
    logging.info(f"[IBK기업은행] 완료 ({len(results)}건)")
    return results

@retry(retries=3, delay=3)
def scrape_nh(days: int) -> List[UnifiedNotice]:
    logging.info("[농협] 수집 시작")
    cutoff_date = _cutoff(days)
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0",
        "Referer": "https://www.nonghyup.com/ecenter/bid/bidList.do",
    })
    
    list_url = "https://www.nonghyup.com/ecenter/bid/bidList.do"
    page, results, stop = 1, [], False

    while not stop:
        resp = session.get(list_url, params={"intgBsnBlbdGrpC": "BBSMSTR_000000000019", "pageIndex": str(page)}, timeout=10)
        soup = BeautifulSoup(resp.text, "html.parser")
        rows = soup.find_all(['tr', 'li'])
        
        valid = 0
        for row in rows:
            link = row.find(lambda t: t.has_attr('onclick') and bool(re.search(r"['\"](\d{4,6})['\"]", t['onclick'])))
            if not link: continue
            
            sqno = re.search(r"['\"](\d{4,6})['\"]", link['onclick']).group(1)
            date_match = re.search(r"(20\d{2})[-./](\d{2})[-./](\d{2})", row.get_text())
            
            dt_obj = None
            if date_match:
                date_str = f"{date_match.group(1)}.{date_match.group(2)}.{date_match.group(3)}"
                try:
                    dt_obj = datetime.strptime(date_str, "%Y.%m.%d")
                    if dt_obj < cutoff_date: stop = True; break
                except: pass
            else:
                date_str = "알수없음"
                
            detail_url = f"https://www.nonghyup.com/ecenter/bid/bidView.do?intgBsnBlbdGrpC=BBSMSTR_000000000019&blbdSqno={sqno}&pageIndex=1"
            d_resp = session.get("https://www.nonghyup.com/ecenter/bid/bidView.do", params={"intgBsnBlbdGrpC": "BBSMSTR_000000000019", "blbdSqno": sqno, "pageIndex": "1"}, timeout=10)
            d_soup = BeautifulSoup(d_resp.text, "html.parser")
            
            meta = {el.get_text(strip=True): el.find_next_sibling(['td', 'dd', 'span']).get_text(strip=True) 
                    for el in d_soup.find_all(['th', 'dt', 'span']) 
                    if el.get_text(strip=True) in ['등록일', '담당부서'] and el.find_next_sibling(['td', 'dd', 'span'])}
            
            title_tag = d_soup.find(['h3', 'h4', 'div', 'p'], class_=re.compile(r"title|tit", re.I))
            title = title_tag.get_text(" ", strip=True) if title_tag else (d_soup.find("title").get_text(strip=True) if d_soup.find("title") else "제목 없음")
            for k, v in meta.items(): title = title.replace(k, "").replace(v, "")
            
            results.append(UnifiedNotice(
                bank="농협", date_str=date_str, title=title.strip()[:100], url=detail_url,
                is_new=check_is_new(dt_obj)
            ))
            valid += 1
            
        if stop or valid == 0: break
        page += 1
        
    logging.info(f"[농협] 완료 ({len(results)}건)")
    return results

@retry(retries=3, delay=3)
def scrape_woori(days: int) -> List[UnifiedNotice]:
    logging.info("[우리에프아이에스] 수집 시작")
    cutoff_date = _cutoff(days)
    url = "https://www.woorifis.com/kor/company/announceList"
    
    results = []
    resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=10)
    table = BeautifulSoup(resp.text, "html.parser").find("table")
    
    if table:
        for tr in table.find_all("tr")[1:]:
            tds = tr.find_all("td")
            if len(tds) < 4: continue
            
            date_str = tds[3].get_text(strip=True)
            dt_obj = None
            try:
                dt_obj = datetime.strptime(date_str, "%Y.%m.%d")
                if dt_obj < cutoff_date: break
            except: pass
                
            board_id = re.search(r"boardId=(\d+)", tds[2].find("a")["href"]).group(1) if tds[2].find("a") and "boardId=" in tds[2].find("a").get("href", "") else ""
            
            results.append(UnifiedNotice(
                bank="우리에프아이에스", date_str=date_str, title=tds[2].get_text(strip=True), 
                url=f"https://www.woorifis.com/kor/company/announceDetail?boardId={board_id}" if board_id else url,
                is_new=check_is_new(dt_obj)
            ))
            
    logging.info(f"[우리에프아이에스] 완료 ({len(results)}건)")
    return results

@retry(retries=2, delay=5)
def scrape_shinhan(days: int) -> List[UnifiedNotice]:
    logging.info("[신한금융그룹] 수집 시작 (Selenium)")
    if not HAS_SELENIUM:
        logging.warning("[신한금융그룹] Selenium 미설치로 수집 생략")
        return []
        
    cutoff_date = _cutoff(days)
    base_domain = "https://shinhangroup.com"
    list_url = f"{base_domain}/kr/pr/notice"
    
    options = Options()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36")
    
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
    results = []
    
    try:
        driver.get(list_url)
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CLASS_NAME, "txts"))
        )
        time.sleep(1)
        
        soup = BeautifulSoup(driver.page_source, "html.parser")
        a_tags = soup.find_all("a", class_="txts")
        
        for a_tag in a_tags:
            title = a_tag.get_text(strip=True)
            if not title: continue
            
            parent = a_tag.parent
            date_match = None
            for _ in range(3):
                if parent and parent.name not in ['body', 'html']:
                    row_text = parent.get_text()
                    date_match = re.search(r"(20\d{2})[-./](\d{2})[-./](\d{2})", row_text)
                    if date_match: break
                    parent = parent.parent
                else:
                    break
            
            dt_obj = None
            if date_match:
                date_str = f"{date_match.group(1)}.{date_match.group(2)}.{date_match.group(3)}"
                try:
                    dt_obj = datetime.strptime(date_str, "%Y.%m.%d")
                    if dt_obj < cutoff_date: continue
                except: pass
            else:
                date_str = "알수없음"
                
            results.append(UnifiedNotice(
                bank="신한금융그룹", date_str=date_str, title=title, url=list_url,
                is_new=check_is_new(dt_obj)
            ))
            
    except Exception as e:
        logging.error(f"[신한금융그룹] 파싱 중 오류 발생: {e}")
    finally:
        driver.quit()
        
    logging.info(f"[신한금융그룹] 완료 ({len(results)}건)")
    return results

# ==========================================
# 1-2. 확장: 그룹·계열사 레지스트리 + 범용 파서
# ==========================================
import html as _html
import os
import sys
import queue
import threading
from dataclasses import field
from typing import Optional, Tuple
from urllib.parse import urljoin, urlparse

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36")

# 일반 공지 게시판에서 입찰성 공고만 남기는 필터
BID_RE = re.compile(
    r"입찰|제안\s*요청|제안\s*공고|제안서|RFP|RFI|정보\s*요청서|사전\s*규격|재공고|"
    r"(사업자|업체|대행사|운영사|공급사|수행사|협력사|파트너)\s*(선정|모집)|견적|단가\s*계약|"
    r"구매\s*공고|사업\s*공고|용역\s*공고|도입\s*공고", re.I)
BID_EXCLUDE_RE = re.compile(r"채용|공매|경매|약관|평가\s*결과|결과\s*(공개|안내|발표)|낙찰자|개찰\s*결과")

DATE4_RE = re.compile(r"(20\d{2})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})")
DATE2_RE = re.compile(r"(?<![\d./-])(\d{2})[./-](\d{2})[./-](\d{2})(?![\d./-])")
NOISE_RE = re.compile(r"\[\s*마감\s*\]|등록일시?|작성일|게시일|공고일|조회수?\s*[ㆍ:·]?\s*[\d,]*|첨부파일(\(\d+\))?|새\s*글|\bNEW\b|\bN\b", re.I)
ROW_TAGS = ("tr", "li", "dl", "article")


@dataclass
class Source:
    group: str                      # 금융그룹
    name: str                       # 출력 '기관' 컬럼에 표시되는 이름
    url: str                        # 목록 페이지
    mode: str = "auto"              # static | selenium | auto(정적 실패 시 Selenium 재시도)
    bid_only: bool = False          # True: 입찰 전용 게시판(필터 없음) / False: 일반 공지 → 키워드 필터
    page_tmpl: str = ""             # 2페이지 이후 URL 템플릿 ({page})
    max_pages: int = 5
    title_css: str = ""             # 등록일 없이 제목만 보여 주는 목록의 제목 요소(CSS). 날짜는 처음 확인한 날을 쓴다
    fallback_for: str = ""          # 지정 시, 해당 기관 결과가 0건일 때만 대체 수집


G_KB, G_SH, G_HN, G_WR, G_NH, G_IBK, G_JB, G_BNK, G_IM, G_KDB = (
    "KB금융", "신한금융", "하나금융", "우리금융", "NH농협금융", "IBK금융", "JB금융", "BNK금융", "iM금융", "KDB")
G_INFRA, G_NICE, G_SEC, G_LIFE, G_FIRE, G_CARD, G_COOP = (
    "금융 유관기관", "NICE그룹", "증권", "생명보험", "손해보험", "카드·인터넷은행", "상호금융·정책금융")

SOURCES: List[Source] = [
    # ---- KB금융그룹 ----
    Source(G_KB, "KB금융지주", "https://www.kbfg.com/kor/pr/notice/list.htm", mode="selenium"),
    Source(G_KB, "KB국민은행 e구매(공개입찰)", "https://okbfex.kbstar.com/quics?page=C055227", bid_only=True),
    Source(G_KB, "KB국민카드", "https://card.kbcard.com/SVC/DVIEW/HSEMCXCRSCTC0001"),
    Source(G_KB, "KB증권", "https://www.kbsec.com/go.able?linkcd=m50020022", bid_only=True),
    Source(G_KB, "KB손해보험 구매포탈", "https://sp.kbinsure.co.kr/index.jsp", bid_only=True),
    Source(G_KB, "KB손해사정", "https://kbsonsa.com/nt400200/"),
    Source(G_KB, "KB자산운용", "https://kbam.co.kr/support/notice"),
    Source(G_KB, "KB라이프생명", "https://www.kblife.co.kr/customer-common/purchaseBiddingPublicNoticeOffice.do", bid_only=True),
    Source(G_KB, "KB라이프파트너스", "https://kblifepartners.co.kr/main/page03_04.go"),
    Source(G_KB, "KB캐피탈", "https://www.kbcapital.co.kr/custCenr/cmknMtrEvnt/cmknMtrList.kbc"),
    Source(G_KB, "KB신용정보", "https://www.kbci.co.kr/user/introduce/04_2.do", bid_only=True),
    Source(G_KB, "KB부동산신탁", "https://kbret.co.kr/"),
    Source(G_KB, "KB데이타시스템", "https://www.kbds.co.kr/"),
    # ---- 신한금융그룹 ----
    Source(G_SH, "신한DS", "https://www.shinhands.co.kr/insight/business-notice", mode="selenium", bid_only=True),
    Source(G_SH, "신한투자증권 전자구매", "https://ebid.shinhansec.com/spLogin.do", bid_only=True),
    Source(G_SH, "신한펀드파트너스", "https://www.shinhanfundpartners.com/tender/", bid_only=True),
    Source(G_SH, "신한카드", "https://www.shinhancard.com/pconts/html/helpdesk/dataRoom/MOBFM164/MOBFM164R01.html"),
    Source(G_SH, "신한라이프", "https://www.shinhanlife.co.kr/hp/cdhi0510.do"),
    Source(G_SH, "신한저축은행", "https://www.shinhansavings.com/SC_0009"),
    Source(G_SH, "신한라이프케어", "https://shinhanlifecare.com/notice/"),
    Source(G_SH, "신한캐피탈", "http://www.shcap.co.kr/"),
    # ---- 하나금융그룹 ----
    Source(G_HN, "하나금융지주", "https://www.hanafn.com/mediaRoom/hanaNews/noticeList.do", mode="selenium"),
    Source(G_HN, "하나은행", "https://www.kebhana.com/cont/news/news01/index.jsp", mode="static",
           page_tmpl="https://www.kebhana.com/cont/news/news01/index,1,list,{page}.jsp"),
    Source(G_HN, "하나카드", "https://www.hanacard.co.kr/OPP37000000D.web?schID=pcd&mID=OPP37000000D", mode="static", bid_only=True),
    Source(G_HN, "하나생명", "https://www.hanalife.co.kr/cmn/hanaCommunityTenderNoticeList.do", bid_only=True),
    Source(G_HN, "하나손해보험", "https://www.hanainsure.co.kr/w/company/bid/bidList", bid_only=True),
    Source(G_HN, "하나은행 전자구매", "https://partner.hanabank.com/main.do"),
    Source(G_HN, "하나캐피탈", "https://www.hanacapital.co.kr/"),
    # ---- 우리금융그룹 ----
    Source(G_WR, "우리금융지주", "https://www.woorifg.com/kor/pr/announcement/list.do"),
    Source(G_WR, "우리은행", "https://spot.wooribank.com/pot/Dream?withyou=BPPBC0038"),
    Source(G_WR, "우리카드", "https://m.wooricard.com/dcmw/yh1/cct/cct02/anc/M1CCT202S04.do", mode="selenium"),
    Source(G_WR, "우리금융캐피탈", "https://www.woorifcapital.com/intro/tndr/list.do", mode="selenium", bid_only=True),
    Source(G_WR, "우리투자증권", "https://www.wooriib.com/ir/ir/announceList.do", mode="selenium"),
    Source(G_WR, "우리금융저축은행", "https://www.woorisavingsbank.com/"),
    Source(G_WR, "우리자산신탁", "https://wooriat.com/"),
    Source(G_WR, "동양생명", "https://www.myangel.co.kr/"),
    # ---- NH농협금융 ----
    Source(G_NH, "농협정보시스템", "https://www.nonghyupit.com/nonghyupit/4485/subview.do", bid_only=True),
    Source(G_NH, "NH농협생명", "https://www.nhlife.co.kr/ho/ci/HOCI0008M00.nhl"),
    Source(G_NH, "NH농협캐피탈",
           "https://www.nhcapital.co.kr/customer/customer/customerManageposts/selectManagepostsNoticeList.nh"),
    Source(G_NH, "NH농협금융지주",
           "https://www.nhfngroup.com/user/indexSub.do?codyMenuSeq=1102093359&siteId=nhfngroup", bid_only=True),
    Source(G_NH, "NH투자증권",
           "https://ir.nhsec.com/ir/wooriwmBoard/boardList.action?sBoard_Id=132&sType_Cd=3000000000&wooriwm=ir"),
    Source(G_NH, "NH농협손해보험", "https://www.nhfire.co.kr/"),
    Source(G_NH, "NH저축은행", "https://www.nhsavingsbank.co.kr/"),
    # ---- IBK ----
    Source(G_IBK, "IBK시스템(전자구매 메인)", "https://epro.ibksystem.co.kr/spLogin.do", mode="static", bid_only=True,
           fallback_for="IBK기업은행"),
    Source(G_IBK, "IBK시스템(홈페이지)", "https://www.ibksystem.co.kr/board?brdId=BRD002", mode="static", bid_only=True,
           page_tmpl="https://www.ibksystem.co.kr/board?brdId=BRD002&page={page}", fallback_for="IBK기업은행"),
    Source(G_IBK, "IBK서비스", "https://www.ibkservice.co.kr/m/community/bid", mode="static", bid_only=True,
           page_tmpl="https://www.ibkservice.co.kr/m/community/bid?page={page}"),
    # ---- JB금융그룹 ----
    Source(G_JB, "JB금융그룹", "https://www.jbfg.com/ko/prcenter/notice/bidding.do", bid_only=True),
    Source(G_JB, "광주은행", "https://www.kjbank.com/ib20/mnu/BHPBKIF030800"),
    Source(G_JB, "전북은행", "https://www.jbbank.co.kr/commonnews.act"),
    # ---- BNK금융그룹 ----
    Source(G_BNK, "BNK시스템", "https://www.bnksys.co.kr/web/ancm/bidInfoList.do", bid_only=True),
    Source(G_BNK, "BNK부산은행", "https://www.busanbank.co.kr/ib20/mnu/BHPBKI392002003"),
    Source(G_BNK, "BNK경남은행", "https://www.knbank.co.kr/ib20/mnu/BHPBKI020100000"),
    Source(G_BNK, "BNK투자증권", "https://www.bnkfn.co.kr/aboutus/disclosure.jspx"),
    Source(G_BNK, "BNK금융지주", "https://www.bnkfg.com/02/02.jsp"),
    Source(G_BNK, "BNK통합구매시스템", "https://eps.bnksys.co.kr/opro/main/intro.do", bid_only=True),
    # ---- iM금융그룹 ----
    Source(G_IM, "iM증권", "https://www.imfnsec.com/research/bussiness_indust/re0203.jsp?bid=C_A010", bid_only=True),
    Source(G_IM, "iM라이프", "https://www.imlifeins.co.kr/BD/BD_B010.do", bid_only=True),
    Source(G_IM, "iM뱅크 협력업체포털", "https://ebid.imbank.co.kr/", bid_only=True),
    Source(G_IM, "iM캐피탈", "https://www.imcap.co.kr/customer/notice.do"),
    Source(G_IM, "iM데이터시스템", "https://www.imds.co.kr/ns03.ds"),
    # ---- KDB ----
    Source(G_KDB, "KDB산업은행", "https://www.kdb.co.kr/CHHMMA00N00.act?_mnuId=IHIHIH0001", mode="selenium"),
    # ---- 금융 유관기관 (나라장터 병행: G2B_ORGS) ----
    Source(G_INFRA, "코스콤", "https://www.koscom.co.kr/portal/bbs/B0000002/list.do?menuNo=200453", bid_only=True),
    Source(G_INFRA, "금융결제원", "https://www.kftc.or.kr/notice/bidAll", bid_only=True),
    Source(G_INFRA, "금융결제원(종료 공고)", "https://www.kftc.or.kr/notice/bidExited", bid_only=True),
    Source(G_INFRA, "금융보안원", "https://www.fsec.or.kr/bbs/68", bid_only=True),
    Source(G_INFRA, "한국거래소", "https://info.krx.co.kr/main/main.jsp"),
    Source(G_INFRA, "한국예탁결제원", "https://ksd.or.kr/ko/"),
    Source(G_INFRA, "금융감독원", "https://fss.or.kr/fss/bbs/B0000191/list.do?menuNo=200222", bid_only=True),
    Source(G_INFRA, "한국투자공사", "https://www.kic.kr/ko/news/announcements/bidding", bid_only=True),
    Source(G_INFRA, "여신금융협회", "https://www.crefia.or.kr/portal/main/main.xx"),
    Source(G_INFRA, "금융투자협회", "https://www.kofia.or.kr/brd/m_17/list.do"),
    # ---- NICE그룹 ----
    Source(G_NICE, "NICE평가정보", "https://www.niceinfo.co.kr/ir/notification.nice"),
    Source(G_NICE, "NICE홀딩스", "https://www.nice.co.kr/ko/ir/irlist"),
    Source(G_NICE, "NICE신용정보", "https://niceamc.co.kr/"),
    Source(G_NICE, "NICE신용평가", "https://www.nicerating.com/"),
    Source(G_NICE, "NICE디앤비", "https://www.nicednb.com/"),
    # ---- 증권 ----
    Source(G_SEC, "한국투자증권", "https://securities.koreainvestment.com/main/Main.jsp"),
    Source(G_SEC, "미래에셋증권", "https://securities.miraeasset.com/bbs/board/message/list.do?categoryId=1959"),
    Source(G_SEC, "교보증권", "https://www.iprovest.com/weblogic/CINRServlet?mode=list&scr_id=1399&gubun=14&sltGubun=0&pageNum=1", bid_only=True,
           page_tmpl="https://www.iprovest.com/weblogic/CINRServlet?mode=list&scr_id=1399&gubun=14&sltGubun=0&pageNum={page}"),
    Source(G_SEC, "한화투자증권", "https://www.hanwhawm.com/main/main/index.cmd"),
    Source(G_SEC, "유안타증권", "https://www.myasset.com/myasset/main/index.cmd"),
    Source(G_SEC, "현대차증권", "https://www.hmsec.com/"),
    # ---- 생명보험 ----
    Source(G_LIFE, "교보생명", "https://www.kyobo.com/dgt/web/customer/notice/list"),
    Source(G_LIFE, "교보생명 전자구매", "https://keps.kyobo.co.kr:447/epro/spLogin.do", bid_only=True),
    Source(G_LIFE, "한화생명 구매시스템", "https://gaps.hanwhalife.com/", bid_only=True, title_css="#tend a[data-name=tendNm]"),
    Source(G_LIFE, "삼성생명서비스", "https://www.samsunglifeservice.com/customer/notice/list.do?top=4&sub=1&sub1=0"),
    Source(G_LIFE, "KDB생명", "https://www.kdblife.com/"),
    Source(G_LIFE, "푸본현대생명", "https://www.fubonhyundai.com/"),
    Source(G_LIFE, "메트라이프생명", "https://www.metlife.co.kr/customer-service/contact-us/announcement-event/"),
    # ---- 손해보험 ----
    Source(G_FIRE, "삼성화재 협력사 입찰", "https://nbuy.samsungfire.com/gs/page/NPGEGSB00001.do", bid_only=True),
    Source(G_FIRE, "현대해상", "https://www.hi.co.kr/serviceAction.do?menuId=100931"),
    Source(G_FIRE, "DB손해보험(사업안내)", "https://www.idbins.com/FWMAIV5827.do?PCRe=Y", bid_only=True),
    Source(G_FIRE, "DB손해보험(IT입찰공고)", "https://www.idbins.com/FWMAIV5829.do", bid_only=True),
    Source(G_FIRE, "한화손해보험", "https://www.hwgeneralins.com/notice/ir/bidding-notice-list.do", bid_only=True),
    Source(G_FIRE, "흥국화재", "https://www.heungkukfire.co.kr/FRW/companyIntro/tender.do", bid_only=True),
    Source(G_FIRE, "메리츠화재", "https://www.meritzfire.com/"),
    # ---- 카드·인터넷은행 ----
    Source(G_CARD, "BC카드 구매시스템", "https://bcbid.bccard.com/bcbuyer/spLogin.do", bid_only=True),
    Source(G_CARD, "케이뱅크", "https://www.kbanknow.com/web/about/notice/list?tab=biz-noti", bid_only=True),
    Source(G_CARD, "토스뱅크", "https://www.tossbank.com/about/investment/business-announcement", bid_only=True),
    # ---- 상호금융 ----
    Source(G_COOP, "신협중앙회", "https://www.cu.co.kr/cu/na/ntt/selectNttList.do?mi=100008&bbsId=1021", bid_only=True),
    Source(G_COOP, "새마을금고중앙회", "https://www.kfcc.co.kr/noticeofTender/noticeofTenderList.do", bid_only=True),
    Source(G_COOP, "수협중앙회", "https://www.suhyup.co.kr/suhyup/223/subview.do", bid_only=True),
]

# 기존 6개 전용 수집기 (출력 순서 유지용: 그룹 → 기관명 → 함수)
LEGACY = [
    (G_KB, "KB국민은행", scrape_kb),
    (G_SH, "신한금융그룹", scrape_shinhan),
    (G_HN, "하나금융TI", scrape_hana),
    (G_WR, "우리에프아이에스", scrape_woori),
    (G_NH, "농협", scrape_nh),
    (G_IBK, "IBK기업은행", scrape_ibk),
]
GROUP_ORDER = [G_KB, G_SH, G_HN, G_WR, G_NH, G_IBK, G_JB, G_BNK, G_IM, G_KDB,
               G_INFRA, G_NICE, G_SEC, G_LIFE, G_FIRE, G_CARD, G_COOP]
GROUP_COLORS = {G_KB: "#ffbc00", G_SH: "#0046ff", G_HN: "#008485", G_WR: "#0072bc", G_NH: "#009341",
                G_IBK: "#0056a6", G_JB: "#14397f", G_BNK: "#d0211c", G_IM: "#00c4a8", G_KDB: "#1b4fa0",
                G_INFRA: "#374151", G_NICE: "#6d28d9", G_SEC: "#b45309", G_LIFE: "#0f766e", G_FIRE: "#be123c",
                G_CARD: "#1d4ed8", G_COOP: "#4d7c0f"}


def _dates_in(text: str) -> List[datetime]:
    out = []
    for y, m, d in DATE4_RE.findall(text):
        try: out.append(datetime(int(y), int(m), int(d)))
        except ValueError: pass
    if not out:
        for y, m, d in DATE2_RE.findall(text):
            try: out.append(datetime(2000 + int(y), int(m), int(d)))
            except ValueError: pass
    return out


def _parse_date(text: str) -> Tuple[Optional[datetime], str]:
    cands = _dates_in(text)
    if not cands:
        return None, ""
    dt = min(cands)
    return dt, dt.strftime("%Y.%m.%d")


DATE_HINT_RE = re.compile(r"date|ymd|regdt|reg_dt|등록|작성|게시", re.I)


def _row_date(row) -> Tuple[Optional[datetime], str]:
    """행의 등록일 추정.
    1) class/라벨이 날짜를 가리키는 칸 → 2) 날짜만 들어 있는 짧은 칸 → 3) 행 전체 순으로 찾고,
    본문 미리보기 속 날짜나 미래 날짜(접수 마감일 등)는 등록일로 쓰지 않는다. 기간 표기는 시작일을 쓴다."""
    limit = datetime.now() + timedelta(days=1)
    hinted, short, anyd = [], [], []
    has4 = bool(DATE4_RE.search(row.get_text(" ", strip=True)))
    for node in row.find_all(string=True):
        txt = str(node).strip()
        if not txt or (has4 and not DATE4_RE.search(txt)):
            continue
        ds = [d for d in _dates_in(txt) if d <= limit]
        if not ds:
            continue
        anyd += ds
        par = node.parent
        attrs = " ".join([" ".join(par.get("class") or []), par.get("id") or ""]) if par is not None else ""
        prev = par.find_previous_sibling() if par is not None else None
        label = prev.get_text(" ", strip=True)[:12] if prev is not None else ""
        if DATE_HINT_RE.search(attrs) or DATE_HINT_RE.search(txt[:8]) or re.search(r"등록|작성|게시|공고일", label):
            hinted += ds
        elif len(txt) <= 30:
            short += ds
    for group in (hinted, short, anyd):
        if group:
            dt = min(group)
            return dt, dt.strftime("%Y.%m.%d")
    return None, ""


def _clean_title(text: str) -> str:
    text = DATE4_RE.sub(" ", text)
    text = DATE2_RE.sub(" ", text)
    text = NOISE_RE.sub(" ", text)
    text = re.sub(r"\s+", " ", text).strip(" -|·ㆍ:\t")
    return re.sub(r"^\d{1,6}[.\s]+(?=\S)", "", text).strip()[:200]


GENERIC_LINK_RE = re.compile(r"^(자세히\s*보기|상세\s*보기|더\s*보기|바로\s*가기|내용\s*보기|보기|다운로드|첨부.*|view|more|download)$", re.I)


# 상세 링크가 javascript 함수인 게시판: (목록 URL에 들어 있는 문자열, 함수 인자 패턴, 상세 주소)
JS_DETAIL = [
    ("securities.miraeasset.com", re.compile(r"view\(\s*'(\d+)'\s*,\s*'\d+'"),
     "https://securities.miraeasset.com/bbs/board/message/view.do?messageId={0}&categoryId=1959"),
]


def _js_detail(row, base_url: str) -> str:
    for host, rx, tmpl in JS_DETAIL:
        if host in base_url:
            m = rx.search(str(row))
            if m:
                return tmpl.format(*m.groups())
    return ""


def _row_title_url(row, base_url: str, prefer_re=None) -> Tuple[str, str]:
    best_t, best_h, cands = "", "", []
    for a in row.find_all("a"):
        sub = a.find(class_=re.compile(r"tit|subject|sbj", re.I))
        t = _clean_title((sub or a).get_text(" ", strip=True))
        href = (a.get("href") or "").strip()
        if t and not GENERIC_LINK_RE.match(t):
            cands.append(t)
            if len(t) > len(best_t):
                best_t, best_h = t, href
        elif href and not best_h:
            best_h = href
    for el in row.find_all(["td", "th", "dd", "dt", "strong", "b", "em", "p", "span", "div", "h3", "h4", "h5"]):
        if el.find(["td", "div", "p", "dd"]):
            continue
        t = _clean_title(el.get_text(" ", strip=True))
        if len(t) >= 6 and not GENERIC_LINK_RE.match(t):
            cands.append(t)
            if len(best_t) < 6 and len(t) > len(best_t):
                best_t = t
    if prefer_re is not None and not prefer_re.search(best_t):
        hits = [t for t in cands if 8 <= len(t) <= 200 and prefer_re.search(t)]
        if hits:
            best_t = min(hits, key=len)      # 본문 미리보기보다 짧은 제목 칸을 선택
    url = base_url
    if best_h and not best_h.lower().startswith(("javascript", "#")):
        url = urljoin(base_url, best_h)
    else:
        url = _js_detail(row, base_url) or base_url
    return best_t, url


def parse_generic(html_text: str, base_url: str, prefer_re=None) -> List[Tuple[Optional[datetime], str, str, str]]:
    """게시판 구조(table/ul/div)에 무관하게 '날짜 + 제목' 행을 추출 → (dt, date_str, title, url)"""
    soup = BeautifulSoup(html_text, "html.parser")
    for t in soup(["script", "style", "noscript", "select", "option"]):
        t.decompose()
    rows, seen_ids, seen_keys = [], set(), set()
    for node in soup.find_all(string=lambda s: bool(s) and bool(DATE4_RE.search(s) or DATE2_RE.search(s))):
        el, row = node.parent, None
        for _ in range(6):
            if el is None or el.name in ("body", "html", "[document]"):
                break
            if el.name in ROW_TAGS:
                row = el; break
            el = el.parent
        if row is None:   # div 기반 목록: 날짜 외 텍스트가 충분히 붙는 가장 가까운 조상
            el = node.parent
            for _ in range(4):
                if el is None or el.name in ("body", "html", "[document]"):
                    break
                if len(_clean_title(el.get_text(" ", strip=True))) >= 6:
                    row = el; break
                el = el.parent
        if row is None or id(row) in seen_ids:
            continue
        seen_ids.add(id(row))
        text = row.get_text(" ", strip=True)
        if len(text) > 1500:      # 목록 행이 아니라 본문/컨테이너
            continue
        dt, date_str = _row_date(row)
        title, url = _row_title_url(row, base_url, prefer_re)
        if dt is None or len(title) < 5 or dt > datetime.now() + timedelta(days=370):
            continue
        key = (date_str, title)
        if key in seen_keys:
            continue
        seen_keys.add(key)
        rows.append((dt, date_str, title, url))
    return rows


def _http_get(session: requests.Session, url: str, insecure: bool) -> str:
    last = None
    for attempt in range(2):
        try:
            r = session.get(url, timeout=(5, 10), verify=not insecure)
            r.raise_for_status()
            if not r.encoding or r.encoding.lower() in ("iso-8859-1", "ascii"):
                r.encoding = r.apparent_encoding or "utf-8"
            return r.text
        except requests.exceptions.SSLError as e:
            last = e
            if not insecure:
                insecure = True                     # 인증서 체인 오류 → 검증 없이 재시도(공개 목록 조회 한정)
                try:
                    requests.packages.urllib3.disable_warnings()
                except Exception:
                    pass
                continue
        except Exception as e:
            last = e
            time.sleep(1.5 * (attempt + 1))
    raise last


def _title_key(title: str) -> str:
    return re.sub(r"[\s\W_]+", "", title)


def _title_core(title: str) -> str:
    """포함 관계 비교용: 앞머리 [입찰] 같은 대괄호 말머리만 뗀 제목"""
    return _title_key(re.sub(r"^(\s*\[[^\]]{0,12}\]\s*)+", "", title))


def _dedupe_rows(rows):
    """한 화면에서 같은 공고가 두 번 잡힌 경우만 합친다.
    - 제목이 완전히 같고 날짜 차이가 10일 이내(마감일 줄이 따로 잡힌 경우) → 이른 날짜를 등록일로
    - 한쪽 제목이 다른 쪽에 포함되고 날짜가 같음(펼쳐진 상세·첨부파일명) → 먼저 나온 목록 행 유지
    재공고처럼 말머리가 다르거나 날짜가 멀리 떨어진 글은 별개 공고로 둔다."""
    kept = []          # [key, dt, date_str, title, url]
    for dt, date_str, title, url in rows:
        key = _title_key(title)
        hit = None
        for k in kept:
            same = len(key) >= 6 and key == k[0] and abs((dt - k[1]).days) <= 10
            c1, c2 = _title_core(title), _title_core(k[3])
            a, b = (c1, c2) if len(c1) <= len(c2) else (c2, c1)
            inside = len(a) >= 10 and a in b and dt == k[1]
            if same or inside:
                hit = k; break
        if hit is None:
            kept.append([key, dt, date_str, title, url])
        elif dt < hit[1]:
            hit[1], hit[2] = dt, date_str
    return [(k[1], k[2], k[3], k[4]) for k in kept]


TAIL_NOISE_RE = re.compile(r"(\s+연락처\s*[\d\-]+)?(\s+조회수?\s*[\d,]+)?(\s+신규)?\s*$")


LATEST: Dict[str, List[UnifiedNotice]] = {}   # 기관별 '기간 이전의 가장 최근 공고' (최대 2건, 90일 이내)
LATEST_DAYS, LATEST_MAX = 90, 2
REUSED: set = set()                          # 지난번에 찾은 주소로 바로 여는 기관
FOUND_URL: Dict[str, str] = {}                # 첫 화면에서 메뉴를 눌러 찾아낸 실제 입찰 게시판 주소


def _to_notices(src: Source, rows, cutoff: datetime, bid_page: bool = False) -> List[UnifiedNotice]:
    """bid_page=True: 입찰 메뉴로 들어간 화면이라 제목에 '입찰'이 없어도 공고로 본다"""
    out, older = [], []
    oldest = datetime.now() - timedelta(days=LATEST_DAYS)
    for dt, date_str, title, url in _dedupe_rows(rows):
        title = TAIL_NOISE_RE.sub("", title).strip()
        if not (src.bid_only or bid_page) and not BID_RE.search(title):
            continue
        if not src.bid_only and BID_EXCLUDE_RE.search(title):
            continue
        if dt < cutoff:
            if dt >= oldest:
                older.append((dt, UnifiedNotice(bank=src.name, date_str=date_str, title=title, url=url, is_new=False)))
            continue
        out.append(UnifiedNotice(bank=src.name, date_str=date_str, title=title, url=url, is_new=check_is_new(dt)))
    out.sort(key=lambda n: n.date_str, reverse=True)
    older.sort(key=lambda x: x[0], reverse=True)
    if older or src.name not in LATEST:
        LATEST[src.name] = [n for _, n in older[:LATEST_MAX]]
    return out


def collect_static(src: Source, days: int, insecure: bool) -> Tuple[List[UnifiedNotice], int]:
    """requests 기반 수집 → (공고목록, 파싱된 원시 행 수)"""
    cutoff = (datetime.now() - timedelta(days=days)).replace(hour=0, minute=0, second=0, microsecond=0)
    session = requests.Session()
    session.headers.update({"User-Agent": UA, "Accept-Language": "ko-KR,ko;q=0.9", "Referer": src.url})
    all_rows, seen, page = [], set(), 1
    while page <= src.max_pages:
        url = src.url if page == 1 else src.page_tmpl.format(page=page)
        rows = parse_generic(_http_get(session, url, insecure), url, None if src.bid_only else BID_RE)
        fresh = [r for r in rows if (r[1], r[2]) not in seen]
        if not fresh:
            break
        seen.update((r[1], r[2]) for r in fresh)
        all_rows.extend(fresh)
        if not src.page_tmpl or min(r[0] for r in fresh) < cutoff:
            break
        page += 1
    return _to_notices(src, all_rows, cutoff), len(all_rows)


_DRIVER_LOCK = threading.Lock()
_DRIVER_PATH = {"path": None, "tried": False}


def _new_driver():
    options = Options()
    if not os.environ.get("FSI_HEADED"):
        options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-popup-blocking")
    options.add_argument("--window-size=1400,2400")
    options.add_argument("--lang=ko-KR")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--ignore-certificate-errors")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.page_load_strategy = "eager"
    if os.environ.get("CHROME_BINARY"):           # Chrome 실행 파일 직접 지정 (선택)
        options.binary_location = os.environ["CHROME_BINARY"]
    with _DRIVER_LOCK:                       # 드라이버 탐색은 1회만 (스레드 경합 방지)
        if not _DRIVER_PATH["tried"]:
            _DRIVER_PATH["tried"] = True
            env_path = os.environ.get("CHROMEDRIVER")      # 1) 직접 지정 (폐쇄망/버전 고정용)
            if env_path and os.path.exists(env_path):
                _DRIVER_PATH["path"] = env_path
            else:
                try:                                       # 2) webdriver-manager 자동 다운로드
                    _DRIVER_PATH["path"] = ChromeDriverManager().install()
                except Exception as e:
                    import shutil
                    _DRIVER_PATH["path"] = shutil.which("chromedriver")   # 3) PATH의 chromedriver
                    logging.warning(f"webdriver-manager 실패({type(e).__name__}) → "
                                    f"{_DRIVER_PATH['path'] or 'Selenium Manager'} 사용")
    if _DRIVER_PATH["path"]:
        driver = webdriver.Chrome(service=Service(_DRIVER_PATH["path"]), options=options)
    else:
        driver = webdriver.Chrome(options=options)             # 4) Selenium Manager
    LIVE_DRIVERS.append(driver)
    driver.set_page_load_timeout(25)
    try: driver.set_script_timeout(15)
    except Exception: pass
    try:
        real_ua = driver.execute_script("return navigator.userAgent") or UA
        driver.execute_cdp_cmd("Network.setUserAgentOverride",
                               {"userAgent": real_ua.replace("HeadlessChrome", "Chrome"), "acceptLanguage": "ko-KR,ko;q=0.9"})
    except Exception:
        pass
    try:
        driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {"source":
            "Object.defineProperty(navigator,'webdriver',{get:()=>undefined});"
            "Object.defineProperty(navigator,'languages',{get:()=>['ko-KR','ko','en-US']});"
            "window.alert=function(){};window.confirm=function(){return true};"})
    except Exception:
        pass
    return driver


BID_MENUS = ["입찰공고", "입찰정보", "입찰안내", "입찰/제안", "구매공고", "사업공고", "제안공고", "입찰"]
MENU_HINTS = ["입찰공고", "입찰정보", "입찰안내", "입찰/제안", "구매공고", "사업공고", "제안공고", "입찰", "공고", "공지사항"]
DEBUG = {"dir": ""}
logging.getLogger("urllib3.connectionpool").setLevel(logging.ERROR)   # Chrome을 끊을 때 나오는 재시도 경고 숨김
RUN = {"deadline": 0.0}            # 전체 실행 마감 시각(0이면 제한 없음)
SOURCE_BUDGET = 45                # 기관 하나에 쓰는 최대 시간(초). 넘으면 읽은 데까지만 쓴다
LIVE_DRIVERS: list = []


def _time_left() -> float:
    return RUN["deadline"] - time.time() if RUN["deadline"] else 1e9


SOURCE_HARD_LIMIT = 60             # 이 시간이 지나도 안 끝나면 기다리지 않고 버린 뒤 다음 기관으로 넘어간다
HUNG: set = set()                  # 응답이 없어 끊은 기관


def _bounded(fn, seconds: float):
    """fn을 최대 seconds초만 기다린다. 넘으면 TimeoutError를 내고, 돌던 작업은 버린다(뒤에서 끝나도 결과를 쓰지 않음)"""
    box: dict = {}

    def go():
        try:
            box["ok"] = fn()
        except BaseException as e:
            box["err"] = e
    t = threading.Thread(target=go, daemon=True)
    t.start()
    t.join(seconds)
    if "ok" in box:
        return box["ok"]
    if "err" in box:
        raise box["err"]
    raise TimeoutError(f"{seconds:.0f}초 안에 끝나지 않음")


def _kill_driver(d):
    """이 실행이 띄운 chromedriver와 그 자식 Chrome만 끝낸다"""
    import subprocess
    try:
        pid = str(d.service.process.pid)
        if os.name == "nt":
            subprocess.run(["taskkill", "/PID", pid, "/T", "/F"], capture_output=True, timeout=15)
        else:
            subprocess.run(["pkill", "-9", "-P", pid], capture_output=True, timeout=15)
            d.service.process.kill()
    except Exception:
        pass


def _kill_drivers():
    for d in list(LIVE_DRIVERS):
        _kill_driver(d)
    LIVE_DRIVERS.clear()


RECENT: Dict[str, int] = {}      # 기관별 '기간 내 행 수' (필터 전)


def _parse_all_frames(driver, base_url: str, depth: int = 0, prefer_re=None):
    """현재 문서 + (i)frame 내부(2단계까지)에서 행을 모아 가장 많이 잡힌 쪽을 사용"""
    best = []
    try:                                      # 메뉴 이동·iframe 안에서도 상대 링크가 맞게 풀리도록 실제 문서 주소를 기준으로 쓴다
        here = driver.execute_script("return location.href")
        if isinstance(here, str) and here.startswith("http"):
            base_url = here
    except Exception:
        pass
    try:
        best = parse_generic(driver.page_source, base_url, prefer_re)
    except Exception:
        pass
    if depth >= 2:
        return best
    try:
        n = len(driver.find_elements(By.CSS_SELECTOR, "iframe, frame"))
    except Exception:
        n = 0
    for i in range(min(n, 8)):
        try:
            frames = driver.find_elements(By.CSS_SELECTOR, "iframe, frame")
            driver.switch_to.frame(frames[i])
            rows = _parse_all_frames(driver, base_url, depth + 1, prefer_re)
            if len(rows) > len(best):
                best = rows
        except Exception:
            pass
        finally:
            try: driver.switch_to.parent_frame()
            except Exception: pass
    return best


def _rendered_rows(driver, base_url: str, tries: int = 8, prefer_re=None):
    """목록이 그려질 때까지 최대 ~12초 대기(스크롤로 지연 로딩 유도)"""
    rows = []
    for i in range(tries):
        time.sleep(1.5)
        try:
            driver.execute_script("window.scrollTo(0, document.body ? document.body.scrollHeight : 0);")
        except Exception:
            pass
        rows = _parse_all_frames(driver, base_url, 0, prefer_re)
        if rows:
            return rows
    return rows


MENU_SKIP_RE = re.compile(r"채용|결산|공매|경매|분양|전자공고|낙찰")


def _open_menu_href(driver, words):
    """입찰 메뉴에 실제 주소가 적혀 있으면 누르지 않고 그 주소를 연다(숨은 메뉴·모바일 메뉴는 눌러도 안 움직인다)"""
    try:
        here = driver.current_url
        site = ".".join(urlparse(here).netloc.split(":")[0].split(".")[-3:])
    except Exception:
        return None
    for word in words:
        try:
            links = driver.find_elements(By.XPATH, f"//a[contains(normalize-space(.),'{word}') and string-length(normalize-space(.))<=14]")
        except Exception:
            continue
        for a in links[:12]:
            try:
                href, text = a.get_attribute("href") or "", a.get_attribute("textContent") or ""
            except Exception:
                continue
            u = urlparse(href)
            if (u.scheme not in ("http", "https") or not u.netloc.split(":")[0].endswith(site) or MENU_SKIP_RE.search(text)
                    or href.split("#")[0] == here.split("#")[0]):
                continue
            try:
                driver.get(href)
            except Exception as e:
                if "timeout" not in str(e).lower() and "timeout" not in type(e).__name__.lower():
                    raise
            return word
    return None


def _click_menu_hint(driver, words=None):
    word = _open_menu_href(driver, [w for w in (words or MENU_HINTS) if w in BID_MENUS])
    if word:
        return word
    """목록이 바로 안 보이는 포털(로그인 메인 등): '입찰공고' 계열 메뉴/탭/더보기를 눌러 목록 화면으로 이동"""
    for word in (words or MENU_HINTS):
        # 실제 클릭 핸들러가 걸린 요소(a/button) 우선, 그다음 탭 역할의 span/li
        xpaths = [f"//a[normalize-space(.)='{word}']", f"//button[normalize-space(.)='{word}']",
                  f"//a[contains(normalize-space(.),'{word}') and string-length(normalize-space(.))<=12]",
                  f"//span[normalize-space(.)='{word}']", f"//li[normalize-space(.)='{word}']",
                  f"//*[@role='tab' or @role='button' or @onclick][normalize-space(.)='{word}']"]
        for xp in xpaths:
            try:
                els = driver.find_elements(By.XPATH, xp)
            except Exception:
                continue
            for el in els[:3]:
                try:
                    if MENU_SKIP_RE.search(el.get_attribute("textContent") or ""):
                        continue
                except Exception:
                    pass
                try:
                    before = set(driver.window_handles)
                    try:
                        el.click()                       # 실제 사용자 클릭(이벤트 버블링 포함)
                    except Exception:
                        driver.execute_script("arguments[0].click();", el)
                    time.sleep(2)
                    new = [h for h in driver.window_handles if h not in before]
                    if new:
                        driver.switch_to.window(new[-1])
                    return word
                except Exception:
                    continue
    return False


REASON: Dict[str, str] = {}      # 목록을 못 읽은 이유(화면 문구로 판단)
EMPTY: set = set()               # 게시판은 열렸는데 등록된 공고가 0건인 곳
UNDATED: Dict[str, Dict[str, str]] = {}   # 등록일을 안 보여 주는 목록: {기관: {제목: 처음 확인한 날}}
EMPTY_RE = re.compile(r"총\s*(?:게시물|공고)?\s*0\s*건|(?:게시물|게시글|공고|자료|데이터)(?:이|가)?\s*(?:없습니다|존재하지\s*않습니다)")
REASON_RULES = [
    (re.compile(r"(?:시스템|서비스|홈페이지|서버)\s*(?:정기\s*)?점검\s*(?:중|시간)|점검\s*중\s*입니다"), "사이트 점검 중"),
    (re.compile(r"Application is not available|503 Service|502 Bad Gateway"), "사이트 서버가 꺼져 있음"),
    (re.compile(r"보안\s*프로그램\s*설치[\s\S]{0,400}(?:설치후|설치\s*후)"), "보안 프로그램 설치를 요구해 열 수 없음"),
    (re.compile(r"Request Blocked|Access Denied|403 Forbidden|비정상적인\s*접근"), "사이트가 접속을 막음"),
]


def _diagnose(driver, src: Source):
    """목록이 비었을 때 화면 문구로 이유를 가린다"""
    try:
        soup = BeautifulSoup(driver.page_source, "html.parser")
        for t in soup(["script", "style", "noscript"]):
            t.decompose()
        text = re.sub(r"\s+", " ", soup.get_text(" ", strip=True))
    except Exception:
        return
    if len(text) < 3000:                       # 안내문만 있는 화면. 본문이 긴 화면의 팝업 문구는 근거로 쓰지 않는다
        for rx, why in REASON_RULES:
            if rx.search(text):
                REASON[src.name] = why
                return
    if src.bid_only and EMPTY_RE.search(text):
        EMPTY.add(src.name)


def _collect_undated(driver, src: Source) -> Tuple[List[UnifiedNotice], int]:
    """제목만 있는 공개 목록(로그인 화면의 '입찰공고' 상자 등). 지금 걸려 있는 공고는 기간과 관계없이 모두 싣는다"""
    titles = []
    for _ in range(8):
        time.sleep(1.5)
        titles = [_clean_title(e.get_attribute("textContent") or "") for e in driver.find_elements(By.CSS_SELECTOR, src.title_css)]
        titles = list(dict.fromkeys(t for t in titles if len(t) >= 5))
        if titles:
            break
    if not titles:
        _diagnose(driver, src); _dump_debug(driver, src)
        return [], 0
    today, old = datetime.now().strftime("%Y.%m.%d"), UNDATED.get(src.name, {})
    UNDATED[src.name] = {t: old.get(t, today) for t in titles}
    RECENT[src.name] = len(titles)
    return [UnifiedNotice(src.name, d, t, src.url, d == today) for t, d in UNDATED[src.name].items()], len(titles)


def _has_bid(rows) -> bool:
    return any(BID_RE.search(r[2]) and not BID_EXCLUDE_RE.search(r[2]) for r in rows)


def _find_bid_board(driver, src: Source, rows, href_only: bool = False):
    """날짜 있는 글은 보이지만 입찰 글이 하나도 없을 때(첫 화면의 뉴스·공지 등) 입찰 메뉴/탭을 눌러 본다.
    메뉴를 누르기 전에는 없던 행만 입찰 공고로 인정하므로 뉴스가 섞이지 않는다."""
    before = {(r[1], r[2]) for r in rows}
    try:
        old_url = driver.current_url
    except Exception:
        old_url = src.url
    for _ in range(2):                         # 상위 메뉴 → 하위 메뉴까지
        if not (_open_menu_href if href_only else _click_menu_hint)(driver, BID_MENUS):
            return []
        for _i in range(5):
            time.sleep(1.2)
            try:
                here = driver.current_url
            except Exception:
                here = src.url
            fresh = [r for r in _parse_all_frames(driver, here, 0, None) if (r[1], r[2]) not in before]
            if fresh:
                if here != old_url:
                    FOUND_URL[src.name] = here
                return fresh
    return []


def _dump_debug(driver, src: Source):
    """수집 0행 소스의 실제 화면/HTML 저장 → 사이트별 원인 진단용"""
    if not DEBUG["dir"]:
        return
    try:
        os.makedirs(DEBUG["dir"], exist_ok=True)
        safe = re.sub(r"[^0-9A-Za-z가-힣]+", "_", src.name)
        with open(os.path.join(DEBUG["dir"], f"{safe}.html"), "w", encoding="utf-8") as f:
            f.write(f"<!-- {driver.current_url} | {driver.title} -->\n" + driver.page_source)
        driver.save_screenshot(os.path.join(DEBUG["dir"], f"{safe}.png"))
    except Exception:
        pass


def _goto_next_page(driver, src: Source, page: int) -> bool:
    """다음 페이지 이동: URL 템플릿 → 페이지 번호 링크 → '더보기' 버튼 순"""
    if src.page_tmpl:
        driver.get(src.page_tmpl.format(page=page))
        return True
    xpaths = [f"//a[normalize-space(.)='{page}']", f"//button[normalize-space(.)='{page}']",
              "//button[contains(normalize-space(.),'더보기')]", "//a[contains(normalize-space(.),'더보기')]"]
    for xp in xpaths:
        for el in driver.find_elements(By.XPATH, xp)[-2:][::-1]:
            try:
                if not el.is_displayed():
                    continue
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
                driver.execute_script("arguments[0].click();", el)
                return True
            except Exception:
                continue
    return False


def collect_selenium(driver, src: Source, days: int) -> Tuple[List[UnifiedNotice], int]:
    """Chrome으로 실제 페이지를 열어 렌더링 완료 후 수집 (기본 엔진)"""
    cutoff = (datetime.now() - timedelta(days=days)).replace(hour=0, minute=0, second=0, microsecond=0)
    started = time.time()
    try:
        driver.get(src.url)
    except Exception as e:                    # 로드 지연 사이트: 타임아웃이어도 그려진 만큼은 파싱
        if "timeout" not in type(e).__name__.lower() and "timeout" not in str(e).lower():
            raise
    try:
        alert = driver.switch_to.alert; alert.accept()
    except Exception:
        pass
    try:
        WebDriverWait(driver, 20).until(lambda d: d.execute_script("return document.readyState") in ("interactive", "complete"))
    except Exception:
        pass
    if src.title_css:
        return _collect_undated(driver, src)
    if src.name in REUSED:                    # 기억한 주소가 첫 화면 등으로 넘어가면 뉴스를 공고로 오인하므로 쓰지 않는다
        try:
            if urlparse(driver.current_url).path.rstrip("/") != urlparse(src.url).path.rstrip("/"):
                return [], 0
        except Exception:
            return [], 0
    all_rows, seen, page, bid_page = [], set(), 1, False
    while page <= src.max_pages:
        pref = None if (src.bid_only or bid_page) else BID_RE
        rows = _rendered_rows(driver, src.url, 8, pref)
        if not rows and page == 1 and src.bid_only:
            _diagnose(driver, src)            # 등록된 공고가 0건이라고 적힌 게시판이면 더 찾지 않는다
            if src.name in EMPTY:
                break
        if not rows and page == 1:            # 목록이 안 보이면 메뉴를 눌러 들어가 본다(최대 2회)
            for _ in range(2):
                word = _click_menu_hint(driver)
                if not word:
                    break
                if word in BID_MENUS:         # 입찰 메뉴로 들어왔으면 제목 필터를 끈다
                    bid_page, pref = True, None
                rows = _rendered_rows(driver, src.url, 4, pref)
                if rows:
                    try:
                        if bid_page and driver.current_url.split("#")[0] != src.url.split("#")[0]:
                            FOUND_URL[src.name] = driver.current_url
                    except Exception:
                        pass
                    break
            if not rows:
                _diagnose(driver, src)
                _dump_debug(driver, src)
        if page == 1 and rows and not src.bid_only and not _has_bid([x for x in rows if x[0] >= cutoff]) and time.time() - started < SOURCE_BUDGET:
            # 기간 내 입찰 글이 없으면 입찰 전용 게시판이 따로 있는지 본다. 옛 입찰 글이 보이는 게시판이면 주소가 적힌 메뉴만 연다
            found = _find_bid_board(driver, src, rows, href_only=_has_bid(rows))
            if found:
                rows, bid_page = found, True
            else:                                 # 못 찾았으면 원래 게시판으로 돌아가 다음 페이지를 읽는다
                try:
                    if driver.current_url.split("#")[0] != src.url.split("#")[0]:
                        driver.get(src.url)
                        time.sleep(2)
                except Exception:
                    pass
        fresh = [r for r in rows if (r[1], r[2]) not in seen]
        if not fresh:
            break
        seen.update((r[1], r[2]) for r in fresh)
        all_rows.extend(fresh)
        if min(r[0] for r in fresh) < cutoff:     # 기간 밖 공고가 보이면 이후 페이지 불필요
            break
        if bid_page and src.name not in FOUND_URL:   # 첫 화면 탭 안의 목록은 다음 페이지가 없다
            break
        page += 1
        if time.time() - started > SOURCE_BUDGET or _time_left() < 0:
            break
        if not _goto_next_page(driver, src, page):
            break
    notices = _to_notices(src, all_rows, cutoff, bid_page)
    RECENT[src.name] = sum(1 for r in all_rows if r[0] >= cutoff)
    if RECENT[src.name] and not notices:
        _dump_debug(driver, src)              # 기간 내 글은 있는데 공고 0건 → 원인 확인용 화면 저장
    try:
        handles = driver.window_handles
        for h in handles[1:]:
            driver.switch_to.window(h); driver.close()
        driver.switch_to.window(handles[0])
    except Exception:
        pass
    return notices, len(all_rows)


def run_selenium_queue(jobs: List[Source], days: int, workers: int, results: dict, status: dict,
                       static_fallback: bool = True, insecure: bool = False):
    """Selenium 대상은 워커당 Chrome 1개를 재사용하며 순차 처리"""
    if not jobs:
        return
    if not HAS_SELENIUM:
        logging.warning("Selenium 미설치 → requests 방식으로 대체 수집 (pip install selenium webdriver-manager 권장)")
        for s in jobs:
            try:
                items, raw = collect_static(s, days, insecure)
                results[s.name] = items
                status[s.name] = f"static(Selenium 미설치): 행 {raw} → 공고 {len(items)}"
            except Exception as e:
                results[s.name] = []
                status[s.name] = f"실패(static, Selenium 미설치): {type(e).__name__}"
        return
    done: List[str] = []
    q: "queue.Queue[Source]" = queue.Queue()
    for s in jobs:
        q.put(s)

    def worker():
        driver = None
        try:
            try:
                driver = _bounded(_new_driver, 90)
            except Exception as e1:               # 1회 재시도 (동시 기동 경합/일시 오류)
                logging.warning(f"Chrome 기동 재시도: {type(e1).__name__}: {str(e1)[:150]}")
                time.sleep(3)
                driver = _bounded(_new_driver, 90)
            while _time_left() > 0:
                try:
                    s = q.get_nowait()
                except queue.Empty:
                    return
                items, raw, note = [], 0, ""
                try:
                    items, raw = _bounded(lambda d=driver, x=s: collect_selenium(d, x, days), min(SOURCE_HARD_LIMIT, max(1, _time_left())))
                    note = "selenium"
                except TimeoutError:
                    HUNG.add(s.name)
                    logging.warning(f"[{s.name}] {SOURCE_HARD_LIMIT}초 안에 끝나지 않아 건너뜁니다.")
                    note = "selenium 실패(시간 초과로 건너뜀)"
                    if driver in LIVE_DRIVERS:
                        LIVE_DRIVERS.remove(driver)
                    threading.Thread(target=_kill_driver, args=(driver,), daemon=True).start()   # 정리는 뒤에서, 기다리지 않는다
                    driver = None
                    driver = _bounded(_new_driver, 60)
                except Exception as e:
                    note = f"selenium 실패({type(e).__name__})"
                    try:                          # 세션이 죽었으면 Chrome 재기동
                        _bounded(lambda d=driver: d.title, 5)
                    except Exception:
                        if driver in LIVE_DRIVERS:
                            LIVE_DRIVERS.remove(driver)
                        threading.Thread(target=_kill_driver, args=(driver,), daemon=True).start()
                        driver = None
                        driver = _bounded(_new_driver, 60)
                if raw == 0 and static_fallback and s.name not in HUNG and s.name not in REUSED and s.name not in EMPTY and not s.title_css:  # 렌더링에서 못 읽으면 requests로 한 번 더
                    try:
                        items, raw = _bounded(lambda x=s: collect_static(x, days, insecure), 25)
                        note += " → static 재시도"
                    except Exception as e:
                        note += f" → static 실패({type(e).__name__})"
                results[s.name] = items
                if raw:
                    if s.name in FOUND_URL:
                        note += " · 입찰 메뉴에서 찾음"
                    status[s.name] = f"{note}: 행 {raw}(기간 내 {RECENT.get(s.name, 0)}) → 공고 {len(items)}"
                elif "실패" in note:
                    status[s.name] = f"실패: {note}" + (f" (사유: {REASON[s.name]})" if s.name in REASON else "")
                else:
                    status[s.name] = (f"{note}: 빈 게시판 (등록된 공고 0건)" if s.name in EMPTY else
                                      f"{note}: 목록 행을 찾지 못함" + (f" (사유: {REASON[s.name]})" if s.name in REASON else ""))
                done.append(s.name)
                logging.info(f"({len(done)}/{len(jobs)}) [{s.name}] 완료 (읽은 행 {raw}, 기간 내 {RECENT.get(s.name, 0)} → 공고 {len(items)}건) - {note}")
        except Exception as e:
            logging.error(f"Selenium 드라이버 기동 실패(→ requests로 대체 수집): {str(e)[:300]}")
        finally:
            if driver:
                try: _bounded(driver.quit, 10)
                except Exception: _kill_driver(driver)
                if driver in LIVE_DRIVERS:
                    LIVE_DRIVERS.remove(driver)
            while _time_left() > 0:   # 드라이버 기동 실패 시 남은 작업 상태 기록
                try:
                    s = q.get_nowait()
                except queue.Empty:
                    break
                try:
                    items, raw = _bounded(lambda x=s: collect_static(x, days, insecure), 25)
                    results[s.name] = items
                    status[s.name] = (f"static(Chrome 기동 실패): 행 {raw} → 공고 {len(items)}" if raw
                                      else "실패: Chrome 기동 실패 + static 목록 없음")
                except Exception as e2:
                    results[s.name] = []
                    status[s.name] = f"실패: Chrome 기동 실패 + static {type(e2).__name__}"

    threads = [threading.Thread(target=worker, daemon=True) for _ in range(max(1, min(workers, len(jobs))))]
    for t in threads: t.start()
    for t in threads: t.join(None if not RUN["deadline"] else max(0.1, _time_left()))
    if any(t.is_alive() for t in threads):
        logging.error("수집 시간 상한을 넘겨 응답 없는 Chrome을 정리하고, 모은 데까지로 리포트를 만듭니다.")
        _kill_drivers()
        for t in threads: t.join(5)
    for s in jobs:
        if s.name not in status:
            results[s.name], status[s.name] = [], "실패: 시간 초과로 수집하지 못함"


# ==========================================
# 1-3. 나라장터(조달청 입찰공고정보서비스) API — 공공기관 계열(IBK·KDB 등)
# ==========================================
# 조달청 OpenAPI 참고자료 '나라장터 입찰공고정보서비스' v1.3(2026.11.10) 기준
#  - End Point: https://apis.data.go.kr/1230000/ad/BidPublicInfoService02 (JSON+XML)
#  - 오퍼레이션: 나라장터검색조건에 의한 입찰공고 용역/물품/공사/외자/기타 조회 (…PPSSrch02)
#  - inqryDiv=1(공고게시일시), inqryBgnDt/inqryEndDt "YYYYMMDDHHMM", 조회기간 최대 7일 → 7일 단위로 나눠 호출
#  - 응답: bidNtceNo, bidNtceOrd, bidNtceNm, bidNtceDt("YYYY-MM-DD HH:MM:SS"), ntceInsttNm, dminsttNm, bidNtceDtlUrl
G2B_BASE = "https://apis.data.go.kr/1230000/ad/BidPublicInfoService02"
G2B_OPS = [("용역", "getBidPblancListInfoServcPPSSrch02"), ("물품", "getBidPblancListInfoThngPPSSrch02"),
           ("공사", "getBidPblancListInfoCnstwkPPSSrch02"), ("외자", "getBidPblancListInfoFrgcptPPSSrch02"),
           ("기타", "getBidPblancListInfoEtcPPSSrch02")]
# (리포트 기관명, 그룹, 검색 파라미터) — dminsttNm: 수요기관명, ntceInsttNm: 공고기관명
G2B_ORGS = [
    ("IBK기업은행(나라장터)", G_IBK, {"dminsttNm": "중소기업은행"}),
    ("KDB산업은행(나라장터)", G_KDB, {"dminsttNm": "한국산업은행"}),
    # 수요기관명은 일부만 넣어도 조회된다(명세 v1.3) → "(주)한국거래소", "사단법인 금융보안원"도 잡힘
    *[(f"{n}(나라장터)", G_INFRA, {"dminsttNm": n}) for n in (
        "코스콤", "금융결제원", "금융보안원", "한국거래소", "한국예탁결제원", "한국증권금융", "한국신용정보원", "보험개발원",
        "금융감독원", "한국은행", "예금보험공사", "한국투자공사")],
    *[(f"{n}(나라장터)", G_COOP, {"dminsttNm": n}) for n in (
        "한국수출입은행", "한국자산관리공사", "한국주택금융공사", "신용보증기금", "기술보증기금", "서민금융진흥원", "신용회복위원회",
        "한국무역보험공사", "서울보증보험", "수협은행", "신협중앙회", "새마을금고중앙회", "저축은행중앙회")],
]


def _g2b_items(payload) -> list:
    body = (payload.get("response") or payload).get("body") or {}
    items = body.get("items") or []
    if isinstance(items, dict):
        items = items.get("item") or []
    if isinstance(items, dict):
        items = [items]
    return items, int(body.get("totalCount") or 0)


def collect_g2b(name: str, query: dict, days: int, service_key: str, base: str) -> Tuple[List[UnifiedNotice], str]:
    """나라장터 API 수집 → (공고목록, 상태문자열). 공고게시일시 기준(inqryDiv=1)"""
    now = datetime.now()
    start = (now - timedelta(days=days)).replace(hour=0, minute=0, second=0, microsecond=0)
    session = requests.Session()
    found, errors, calls = {}, [], 0
    win_start = start
    while win_start < now:
        win_end = min(win_start + timedelta(days=7) - timedelta(minutes=1), now)
        for kind, op in G2B_OPS:
            page = 1
            while page <= 10:
                params = {"serviceKey": service_key, "pageNo": page, "numOfRows": 100, "type": "json", "inqryDiv": 1,
                          "inqryBgnDt": win_start.strftime("%Y%m%d%H%M"), "inqryEndDt": win_end.strftime("%Y%m%d%H%M")}
                params.update(query)
                try:
                    if RUN.get("g2b_end") and time.time() > RUN["g2b_end"]:
                        raise RuntimeError("시간 상한을 넘겨 건너뜀")
                    for attempt in range(2):           # 일시 오류는 한 번 더
                        try:
                            r = session.get(f"{base.rstrip('/')}/{op}", params=params, timeout=(5, 12))
                            if r.status_code < 500 or attempt:
                                break
                        except requests.exceptions.RequestException:
                            if attempt:
                                raise
                        time.sleep(1.5)
                    calls += 1
                    if r.status_code >= 400:
                        raise RuntimeError(f"HTTP {r.status_code} {op}: {r.text[:200].strip()}")
                    payload = r.json()
                    header = (payload.get("response") or payload).get("header") or {}
                    if str(header.get("resultCode", "00")) not in ("00", "0"):
                        raise RuntimeError(f"{header.get('resultCode')} {header.get('resultMsg')}")
                    items, total = _g2b_items(payload)
                except Exception as e:
                    errors.append(f"{kind}:{redact(e)[:300]}")
                    break
                for it in items:
                    no = str(it.get("bidNtceNo") or "")
                    title = str(it.get("bidNtceNm") or "").strip()
                    dt, date_str = _parse_date(str(it.get("bidNtceDt") or it.get("rgstDt") or ""))
                    if not title or dt is None:
                        continue
                    url = it.get("bidNtceDtlUrl") or it.get("bidNtceUrl") or "https://www.g2b.go.kr"
                    key = no or (date_str, title)
                    ordv = str(it.get("bidNtceOrd") or "")
                    if key not in found or ordv >= found[key][0]:      # 정정공고는 최신 차수만
                        found[key] = (ordv, UnifiedNotice(bank=name, date_str=date_str, title=f"[{kind}] {title}",
                                                           url=url, is_new=check_is_new(dt),
                                                           deadline=(_parse_date(str(it.get("bidClseDt") or ""))[1] or "").replace(".", "-")))
                if page * 100 >= total or not items:
                    break
                page += 1
        win_start += timedelta(days=7)
    notices = sorted((v[1] for v in found.values()), key=lambda n: n.date_str, reverse=True)
    if errors and not notices:
        if "SERVICE_KEY_IS_NOT_REGISTERED" in errors[0]:
            return notices, ("실패(나라장터 API): 등록되지 않은 서비스키 - ①공공데이터포털에서 '조달청_나라장터 입찰공고정보서비스' "
                             "활용신청이 승인됐는지 ②일반 인증키(Decoding)를 넣었는지 ③발급 직후라면 1~2시간 뒤 재시도")
        return notices, f"실패(나라장터 API): {errors[0]}"
    return notices, f"나라장터 API: 호출 {calls}회 → 공고 {len(notices)}" + (f" (일부 오류 {len(errors)}건)" if errors else "")


# ==========================================
# 1-5. 금융사별 뉴스 (Google 뉴스 RSS — 인증키 불필요)
# ==========================================
@dataclass
class NewsItem:
    company: str
    date_str: str
    title: str
    press: str
    url: str
    dt: Optional[datetime] = None


NEWS_RSS = "https://news.google.com/rss/search"
# (그룹, 표시명, 검색어, 제목에 반드시 들어가야 하는 이름들)
NEWS_TARGETS = [
    (G_KB, "KB금융", "KB금융", ["KB금융"]),
    (G_KB, "KB국민은행", "KB국민은행", ["KB국민은행", "국민은행"]),
    (G_KB, "KB국민카드", "KB국민카드", ["KB국민카드", "국민카드"]),
    (G_KB, "KB증권", "KB증권", ["KB증권"]),
    (G_KB, "KB손해보험", "KB손해보험", ["KB손해보험", "KB손보"]),
    (G_KB, "KB라이프", "KB라이프생명", ["KB라이프"]),
    (G_KB, "KB캐피탈", "KB캐피탈", ["KB캐피탈"]),
    (G_SH, "신한금융", "신한금융", ["신한금융"]),
    (G_SH, "신한은행", "신한은행", ["신한은행"]),
    (G_SH, "신한카드", "신한카드", ["신한카드"]),
    (G_SH, "신한투자증권", "신한투자증권", ["신한투자증권", "신한투자"]),
    (G_SH, "신한라이프", "신한라이프", ["신한라이프"]),
    (G_HN, "하나금융", "하나금융", ["하나금융"]),
    (G_HN, "하나은행", "하나은행", ["하나은행"]),
    (G_HN, "하나카드", "하나카드", ["하나카드"]),
    (G_HN, "하나증권", "하나증권", ["하나증권"]),
    (G_WR, "우리금융", "우리금융", ["우리금융"]),
    (G_WR, "우리은행", "우리은행", ["우리은행"]),
    (G_WR, "우리카드", "우리카드", ["우리카드"]),
    (G_NH, "NH농협금융", "NH농협금융", ["농협금융"]),
    (G_NH, "NH농협은행", "NH농협은행", ["농협은행"]),
    (G_NH, "NH투자증권", "NH투자증권", ["NH투자증권", "NH투자"]),
    (G_IBK, "IBK기업은행", "IBK기업은행", ["기업은행", "IBK"]),
    (G_JB, "JB금융", "JB금융", ["JB금융"]),
    (G_JB, "전북은행", "전북은행", ["전북은행"]),
    (G_JB, "광주은행", "광주은행", ["광주은행"]),
    (G_BNK, "BNK금융", "BNK금융", ["BNK금융"]),
    (G_BNK, "BNK부산은행", "BNK부산은행", ["부산은행"]),
    (G_BNK, "BNK경남은행", "BNK경남은행", ["경남은행"]),
    (G_IM, "iM금융", "iM금융", ["iM금융"]),
    (G_IM, "iM뱅크", "iM뱅크", ["iM뱅크", "아이엠뱅크"]),
    (G_KDB, "KDB산업은행", "KDB산업은행", ["산업은행", "KDB"]),
    *[(g, n, n, keys or [n]) for g, n, keys in (
        (G_INFRA, "코스콤", None), (G_INFRA, "금융결제원", None), (G_INFRA, "금융보안원", None),
        (G_INFRA, "한국거래소", ["한국거래소", "KRX"]), (G_INFRA, "한국예탁결제원", ["예탁결제원", "예탁원"]),
        (G_NICE, "NICE평가정보", ["NICE평가정보", "나이스평가정보"]), (G_NICE, "NICE정보통신", ["NICE정보통신", "나이스정보통신"]),
        (G_NICE, "한국전자금융", None),
        (G_SEC, "한국투자증권", ["한국투자증권", "한투증권", "한투"]), (G_SEC, "미래에셋증권", None), (G_SEC, "삼성증권", None),
        (G_SEC, "키움증권", None), (G_SEC, "메리츠증권", None), (G_SEC, "대신증권", None),
        (G_LIFE, "삼성생명", None), (G_LIFE, "한화생명", None), (G_LIFE, "교보생명", None), (G_LIFE, "미래에셋생명", None),
        (G_LIFE, "흥국생명", None),
        (G_FIRE, "삼성화재", None), (G_FIRE, "현대해상", None), (G_FIRE, "DB손해보험", ["DB손해보험", "DB손보"]),
        (G_FIRE, "메리츠화재", None), (G_FIRE, "한화손해보험", ["한화손해보험", "한화손보"]),
        (G_CARD, "삼성카드", None), (G_CARD, "현대카드", None), (G_CARD, "롯데카드", None), (G_CARD, "BC카드", ["BC카드", "비씨카드"]),
        (G_CARD, "카카오뱅크", None), (G_CARD, "케이뱅크", None), (G_CARD, "토스뱅크", None),
        (G_COOP, "새마을금고", None), (G_COOP, "신협중앙회", ["신협"]), (G_COOP, "수협은행", None))],
]
NEWS_SKIP_RE = re.compile(r"\[(인사|부고|부음|포토|사진|게시판|동정)\]|^(인사|부고)\b")


def parse_news_rss(xml_text: str, company: str, names: List[str], cutoff: datetime, limit: int) -> List[NewsItem]:
    """Google 뉴스 RSS → 기사 목록. 제목에 금융사 이름이 있는 기사만, 최신순, 같은 제목은 한 번만."""
    import xml.etree.ElementTree as ET
    from email.utils import parsedate_to_datetime
    root = ET.fromstring(xml_text.encode("utf-8") if isinstance(xml_text, str) else xml_text)
    out, seen = [], set()
    for it in root.iter("item"):
        raw_title = (it.findtext("title") or "").strip()
        link = (it.findtext("link") or "").strip()
        press = (it.findtext("source") or "").strip()
        title = raw_title
        if press and title.endswith(" - " + press):         # "제목 - 언론사" 꼴에서 언론사 꼬리 제거
            title = title[: -len(" - " + press)].strip()
        elif not press and " - " in title:
            title, press = [x.strip() for x in title.rsplit(" - ", 1)]
        if not title or not link or NEWS_SKIP_RE.search(title):
            continue
        low = title.lower()
        if names and not any(n.lower() in low for n in names):
            continue
        dt = None
        try:
            dt = parsedate_to_datetime(it.findtext("pubDate") or "")
            if dt.tzinfo is not None:                         # 한국 시간으로 맞춘 뒤 tz 정보 제거
                dt = (dt.astimezone(timezone(timedelta(hours=9)))).replace(tzinfo=None)
        except Exception:
            dt = None
        if dt is None or dt < cutoff:
            continue
        key = _title_key(title)[:24]                          # 같은 보도자료를 여러 매체가 받아쓴 경우 정리
        if key in seen:
            continue
        seen.add(key)
        out.append(NewsItem(company, dt.strftime("%Y-%m-%d"), title, press, link, dt))
    out.sort(key=lambda n: n.dt, reverse=True)
    return out[:limit]


NEWS_BUDGET, G2B_BUDGET = 150, 150        # 뉴스·나라장터에 쓰는 최대 시간(초)


def _news_get(q: str, insecure: bool = False):
    return requests.get(NEWS_RSS, params={"q": q, "hl": "ko", "gl": "KR", "ceid": "KR:ko"},
                        headers={"User-Agent": UA}, timeout=(5, 12), verify=not insecure)


def collect_news(targets, days: int, limit: int, keywords: List[str], insecure: bool = False):
    """금융사별 뉴스 수집. 반환: ({표시명: [NewsItem]}, {표시명: 상태})"""
    cutoff = _cutoff(days)
    result: Dict[str, List[NewsItem]] = {}
    status: Dict[str, str] = {}

    end = time.time() + NEWS_BUDGET

    def one(target):
        _, name, query, names = target
        q = f'"{query}"'
        if keywords:
            q += " (" + " OR ".join(keywords) + ")"
        q += f" when:{max(1, days)}d"
        for wait in (0, 6, 15):                      # 429(요청 과다)면 쉬었다가 다시. 전체 시간을 넘기면 남은 뉴스는 건너뛴다
            if time.time() + wait > end:
                raise TimeoutError("뉴스 시간 상한")
            time.sleep(wait or 0.4)
            r = _news_get(q, insecure)
            if r.status_code != 429:
                break
        r.raise_for_status()
        return parse_news_rss(r.content, name, names, cutoff, limit)

    with concurrent.futures.ThreadPoolExecutor(max_workers=2) as ex:
        futs = {ex.submit(one, t): t for t in targets}
        for fut in concurrent.futures.as_completed(futs):
            name = futs[fut][1]
            try:
                result[name] = fut.result()
                status[name] = f"뉴스 {len(result[name])}건"
            except Exception as e:
                result[name] = []
                status[name] = f"실패(뉴스): {type(e).__name__}: {str(e)[:100]}"
                logging.warning(f"[뉴스:{name}] 수집 실패: {type(e).__name__}")

    # 한 기사가 여러 금융사에 걸리면(예: 지주·은행) 목록에서 먼저 나오는 쪽에만 남긴다
    seen_url, seen_title = set(), set()
    ordered = {}
    for t in targets:
        keep = []
        for n in result.get(t[1], []):
            k = _title_key(n.title)[:24]
            if n.url in seen_url or k in seen_title:
                continue
            seen_url.add(n.url); seen_title.add(k); keep.append(n)
        ordered[t[1]] = keep
    return ordered, status


def build_news_html(news: Dict[str, List[NewsItem]], days: int, colors: Dict[str, str], status: Dict[str, str]) -> str:
    """리포트 맨 끝에 붙는 금융사별 뉴스 표 (입찰공고 표와 같은 모양)"""
    html = f"""
    <div style="font-family: 'Malgun Gothic', '맑은 고딕', sans-serif; font-size: 13px; color: #333; max-width: 850px; margin: 30px auto 0;">
        <h2 style="color: #1a1a1a; border-bottom: 3px solid #2c3e50; padding-bottom: 10px; margin-bottom: 5px;">금융사별 뉴스</h2>
        <p style="font-size: 12px; color: #888; margin-bottom: 20px;">기준: 최근 {days}일 이내 | 출처: Google 뉴스</p>
        <table style="width: 100%; border-collapse: collapse; text-align: left; border-top: 2px solid #333;">
            <thead>
                <tr style="background-color: #f8f9fa; border-bottom: 1px solid #ddd;">
                    <th style="padding: 12px 10px; width: 18%;">금융사</th>
                    <th style="padding: 12px 10px; width: 15%;">일자</th>
                    <th style="padding: 12px 10px; width: 67%;">기사</th>
                </tr>
            </thead>
            <tbody>
    """
    for company, items in news.items():
        color = colors.get(company, "#333")
        if not items:
            if not status.get(company, "").startswith("실패"):
                continue                                    # 기사 없는 금융사는 줄을 만들지 않는다
            html += f"""
            <tr style="border-bottom: 1px solid #eee;">
                <td style="padding: 12px 10px; color: {color}; font-weight: bold;">{_html.escape(company)}</td>
                <td colspan="2" style="padding: 12px 10px; color: #999; text-align: center;">뉴스 수집 실패</td>
            </tr>
            """
            continue
        for idx, n in enumerate(items):
            name_cell = f'<span style="color: {color}; font-weight: bold;">{_html.escape(company)}</span>' if idx == 0 else ""
            press = f' <span style="color: #999; font-size: 12px;">{_html.escape(n.press)}</span>' if n.press else ""
            html += f"""
            <tr style="border-bottom: 1px solid #eee;">
                <td style="padding: 12px 10px; vertical-align: top;">{name_cell}</td>
                <td style="padding: 12px 10px; color: #555; vertical-align: top;">{_html.escape(n.date_str)}</td>
                <td style="padding: 12px 10px; vertical-align: top;">
                    <a href="{_html.escape(n.url, quote=True)}" target="_blank" style="color: #212529; text-decoration: none; font-size: 14px;">{_html.escape(n.title)}</a>{press}
                </td>
            </tr>
            """
    html += """
            </tbody>
        </table>
    </div>
    """
    return html


def append_history(path: str, data: Dict[str, List[UnifiedNotice]]) -> int:
    """지금까지 본 공고를 한 파일에 누적(이미 있는 줄은 건너뜀). 반환: 새로 추가한 건수"""
    seen = set()
    exists = os.path.exists(path)
    if exists:
        try:
            with open(path, encoding="utf-8-sig", newline="") as f:
                for row in csv.reader(f):
                    if len(row) >= 5:
                        seen.add((row[1], row[2], row[3]))
        except Exception:
            pass
    added, today = 0, datetime.now().strftime("%Y-%m-%d")
    with open(path, "a", encoding="utf-8-sig" if not exists else "utf-8", newline="") as f:
        w = csv.writer(f)
        if not exists:
            w.writerow(["수집일", "기관명", "등록일", "공고명", "URL"])
        for items in data.values():
            for it in items:
                k = (it.bank, it.date_str, it.title)
                if k in seen:
                    continue
                seen.add(k); added += 1
                w.writerow([today, it.bank, it.date_str, it.title, it.url])
    return added



def apply_state(data: Dict[str, List[UnifiedNotice]], path: str, commit: bool = True):
    """이전에 본 공고를 기억해 두고 처음 보는 공고만 NEW로 표시.
    commit=False면 저장하지 않고 저장 함수를 돌려준다 → 메일이 실패하거나 미리보기만 한 날의 새 공고가 묻히지 않는다"""
    seen = read_json(path)
    first_run, today = not seen, datetime.now().strftime("%Y-%m-%d")
    before = (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")
    for items in data.values():
        for it in items:
            key = f"{it.bank}|{it.date_str}|{it.title}"
            if first_run:                           # 첫 실행은 기존 기준(오늘·어제 등록)으로 표시
                seen.setdefault(key, today if it.is_new else before)
            else:                                   # 이후에는 '오늘 처음 본 공고'만 NEW (같은 날 다시 돌려도 유지)
                it.is_new = seen.setdefault(key, today) == today
    limit = (datetime.now() - timedelta(days=180)).strftime("%Y-%m-%d")
    seen = {k: v for k, v in seen.items() if v >= limit}

    def save():
        write_text_safe(path, json.dumps(seen, ensure_ascii=False, indent=0))
    if commit:
        save()
    return save


# ==========================================
# 1-6. 직전 수집분 보관(접속 실패 대비)과 마감일
# ==========================================
def use_cache(cache: dict, names, failed: Dict[str, str], all_data, status, cutoff: datetime) -> Dict[str, str]:
    """오늘 실패한 기관은 직전에 성공한 공고(기간 안의 것만)로 채운다. 반환: {기관: 그 공고를 모은 날}"""
    src, today, stale = cache.setdefault("sources", {}), datetime.now().strftime("%Y-%m-%d"), {}
    for n in names:
        rec = src.setdefault(n, {})
        if n not in failed:
            rec.update(ok=today, fail=0, items=[[i.date_str, i.title, i.url, i.deadline] for i in all_data.get(n, [])])
            if n in FOUND_URL:
                rec["url"] = re.sub(r";jsessionid=[^?#]*", "", FOUND_URL[n], flags=re.I)
            continue
        if rec.get("day") != today:                 # 같은 날 여러 번 돌려도 연속 실패는 하루로 센다
            rec["fail"] = int(rec.get("fail", 0)) + 1
        rec["day"] = today
        if all_data.get(n):
            continue
        old = [UnifiedNotice(n, d, t, u, False, dl) for d, t, u, dl in rec.get("items", [])
               if (_parse_date(d)[0] or datetime.min) >= cutoff]
        if old and rec.get("ok"):
            all_data[n], stale[n] = old, rec["ok"]
            status[n] += f" → {rec['ok']} 수집분 {len(old)}건 표시"
    return stale


DEADLINE_LABELS = [      # 앞쪽일수록 믿을 만한 표현
    r"(?:제안서|입찰서|입찰\s*참가\s*신청서|참가\s*신청서?|견적서|서류)\s*(?:등\s*)?(?:제출|접수)?\s*(?:마감|기한|기간|일시)",
    r"(?:접수|제출|신청|응모|투찰|입찰)\s*(?:마감\s*일시|마감\s*일|마감|기한|기간)|마감\s*일시|마감일",
    r"공고\s*기간|게시\s*기간",
]
_YMD = r"(?:(20\d{2}|'?\d{2})\s*[-./년]\s*)?(\d{1,2})\s*[-./월]\s*(\d{1,2})"
DEADLINE_DATE_RE = re.compile(r"(?<![\d.\-/:])" + _YMD + r"(?![\d\-/])")


def find_deadline(text: str, posted: datetime) -> str:
    """공고 본문에서 접수·제출 마감일을 찾는다. 이름표 바로 뒤의 날짜만 쓰고, 'A ~ B'면 B. 애매하면 빈 문자열"""
    text = re.sub(r"\s+", " ", text)
    for label in DEADLINE_LABELS:
        for m in re.finditer(label, text):
            tail = text[m.end():m.end() + 90]
            found, prev_end, year = None, None, posted.year
            for d in DEADLINE_DATE_RE.finditer(tail):
                if prev_end is None:
                    if d.start() > 25:
                        break
                elif not re.fullmatch(r"[^~∼～\-–]{0,28}(?:[~∼～–]|-|부터)[^~∼～\d]{0,8}", tail[prev_end:d.start()]):
                    break                             # 물결표로 이어진 기간만 끝 날짜로 인정
                y, mo, da = d.groups()
                if y:
                    year = int(y.strip("'")) + (0 if len(y.strip("'")) == 4 else 2000)
                try:
                    dt = datetime(year, int(mo), int(da))
                    if not y and dt < (found or posted) - timedelta(days=1):
                        dt = datetime(year + 1, int(mo), int(da))   # 12월 공고의 1월 마감
                except ValueError:
                    break
                found, prev_end = dt, d.end()
            if found and posted.date() <= found.date() <= (posted + timedelta(days=90)).date():
                return found.strftime("%Y-%m-%d")
    return ""


def fill_deadlines(data, board_urls, cache: dict, insecure: bool = False, limit: int = 80, seconds: int = 60) -> int:
    """상세 페이지 주소가 있는 공고의 본문을 열어 마감일을 채운다. 읽은 주소는 기억해 다시 열지 않는다"""
    memo = cache.setdefault("deadlines", {})
    today = datetime.now().strftime("%Y-%m-%d")
    todo = []
    for it in [i for v in data.values() for i in v]:
        if it.deadline or not it.url.startswith("http") or it.url in board_urls:
            continue
        if it.url in memo:
            it.deadline = memo[it.url][0]
        else:
            todo.append(it)
    todo.sort(key=lambda i: (i.is_new, i.date_str), reverse=True)
    todo = todo[:limit]
    end = time.time() + seconds

    def one(it):
        if time.time() > end:
            return None
        with requests.get(it.url, headers={"User-Agent": UA, "Accept-Language": "ko-KR"}, timeout=(5, 8),
                          verify=not insecure, stream=True) as r:
            r.raise_for_status()
            if "html" not in r.headers.get("Content-Type", "html").lower():
                return ""
            raw = b""
            for chunk in r.iter_content(65536):
                raw += chunk
                if len(raw) > 2_000_000 or time.time() > end:
                    break
        soup = BeautifulSoup(raw, "html.parser")
        for t in soup(["script", "style", "noscript"]):
            t.decompose()
        text = soup.get_text(" ", strip=True)
        if _title_core(it.title)[:12] not in _title_key(text):       # 다른 화면(로그인·목록)으로 넘어간 경우
            return ""
        return find_deadline(text, _parse_date(it.date_str)[0] or datetime.now())

    if todo:
        with concurrent.futures.ThreadPoolExecutor(max_workers=8) as ex:
            futs = {ex.submit(one, it): it for it in todo}
            for fut in concurrent.futures.as_completed(futs):
                it = futs[fut]
                try:
                    got = fut.result()
                except Exception:
                    continue                          # 다음 실행에서 다시 시도
                if got is not None:
                    it.deadline = got
                    memo[it.url] = [got, today]
    old = (datetime.now() - timedelta(days=60)).strftime("%Y-%m-%d")
    cache["deadlines"] = {u: v for u, v in memo.items() if v[1] >= old}
    return sum(1 for v in data.values() for i in v if i.deadline)


# ==========================================
# 2. HTML 생성 및 구글 SMTP 발송 (출력 포맷 기존과 동일)
# ==========================================
def build_html_content(data_dict: Dict[str, List[UnifiedNotice]], days: int, colors: Dict[str, str],
                       failed: Dict[str, str] = None) -> str:
    current_time = datetime.now().strftime("%Y-%m-%d %H:%M")
    failed = failed or {}
    html = f"""
    <div style="font-family: 'Malgun Gothic', '맑은 고딕', sans-serif; font-size: 13px; color: #333; max-width: 850px; margin: 0 auto;">
        <h2 style="color: #1a1a1a; border-bottom: 3px solid #2c3e50; padding-bottom: 10px; margin-bottom: 5px;">금융권 입찰공고 수집 결과</h2>
        <p style="font-size: 12px; color: #888; margin-bottom: 20px;">기준: 최근 {days}일 이내 | 수집일시: {current_time}</p>
        
        <table style="width: 100%; border-collapse: collapse; text-align: left; border-top: 2px solid #333;">
            <thead>
                <tr style="background-color: #f8f9fa; border-bottom: 1px solid #ddd;">
                    <th style="padding: 12px 10px; width: 18%;">기관</th>
                    <th style="padding: 12px 10px; width: 15%;">등록일</th>
                    <th style="padding: 12px 10px; width: 67%;">공고명</th>
                </tr>
            </thead>
            <tbody>
    """

    for bank, items in data_dict.items():
        color = colors.get(bank, "#333")

        if not items:
            msg = f"수집 실패 — 원문 확인 필요" if bank in failed else f"최근 {days}일 내 등록된 공고가 없습니다."
            html += f"""
            <tr style="border-bottom: 1px solid #eee;">
                <td style="padding: 12px 10px; color: {color}; font-weight: bold;">{_html.escape(bank)}</td>
                <td colspan="2" style="padding: 12px 10px; color: #999; text-align: center;">{msg}</td>
            </tr>
            """
            continue

        for idx, item in enumerate(items):
            bank_display = f'<span style="color: {color}; font-weight: bold;">{_html.escape(bank)}</span>' if idx == 0 else ""
            new_tag = '<span style="color: #d9534f; font-weight: bold; margin-right: 4px;">[NEW]</span>' if item.is_new else ""

            html += f"""
            <tr style="border-bottom: 1px solid #eee;">
                <td style="padding: 12px 10px; vertical-align: top;">{bank_display}</td>
                <td style="padding: 12px 10px; color: #555; vertical-align: top;">{_html.escape(item.date_str)}</td>
                <td style="padding: 12px 10px; vertical-align: top;">
                    {new_tag}<a href="{_html.escape(item.url, quote=True)}" target="_blank" style="color: #212529; font-weight: bold; text-decoration: none; font-size: 14px;">{_html.escape(item.title)}</a>
                </td>
            </tr>
            """

    html += """
            </tbody>
        </table>
    </div>
    """
    return html


# ==========================================
# 2-1. 보기 쉬운 리포트 (기본). 이전 표 형식은 --style classic
# ==========================================
FOCUS_DEFAULT = ("서버,하드웨어,HW,스토리지,네트워크,방화벽,백업,클라우드,가상화,컨테이너,쿠버네티스,인프라,데이터센터,전산센터,통신장비,노후장비,"
                 "망분리,분리망,보안,정보보호,접근제어,취약점,위협,정보유출,DR,DBMS,오라클,VMware,HSM,APT,DLP,GPU,L2,L3,L4,VDI")
TAG_RULES = [("취소", re.compile(r"취소\s*공고|입찰\s*취소")),
             ("재공고", re.compile(r"재\s*공고|재\s*입찰")),
             ("긴급", re.compile(r"긴급")),
             ("RFI", re.compile(r"정보\s*요청서|RFI", re.I)),
             ("POC", re.compile(r"POC\s*공고", re.I)),
             ("사전규격", re.compile(r"사전\s*규격"))]
TAG_STYLE = {"취소": "#8a8f98", "재공고": "#8a5a00", "긴급": "#c0271d"}
_FONT = "font-family:'Malgun Gothic','맑은 고딕','Apple SD Gothic Neo',sans-serif"
MAJOR_DEFAULT = ",".join([G_KB, G_SH, G_HN, G_WR, G_NH, G_IBK])     # 위쪽에 그룹별로 보여줄 곳. 나머지는 아래 한 묶음
OTHER_LABEL = "그 외 금융사·유관기관"
MAIL_LIMIT = 95_000      # Gmail은 본문이 약 102KB를 넘으면 뒤를 잘라 '전체 보기' 링크로 바꾼다


def focus_regex(words: str):
    parts = []
    for w in [x.strip() for x in (words or "").split(",") if x.strip()]:
        # 영문·숫자 약어는 다른 단어의 일부로 잡히지 않게 (예: DR ≠ ANDROID)
        parts.append(rf"(?<![A-Za-z0-9]){re.escape(w)}(?![A-Za-z0-9])" if re.fullmatch(r"[A-Za-z0-9]+", w) else re.escape(w))
    return re.compile("|".join(parts), re.I) if parts else None


def tidy_title(title: str) -> Tuple[str, List[str]]:
    """화면용 제목: '[입찰공고]', '입찰 공고 안내' 같은 상투어를 덜어내고 재공고·취소·긴급은 꼬리표로 뺀다.
    CSV에는 원래 제목이 그대로 남는다."""
    tags = [n for n, rx in TAG_RULES if rx.search(title)]
    if "취소" in tags:
        tags = ["취소"]
    t = title
    word = (r"(?:긴급|재\s*공고|긴급\s*-\s*재\s*공고|취소\s*공고|입찰\s*취소|입찰\s*재?\s*공고|입찰\s*안내|제안\s*공고|입찰|공고|"
            r"POC\s*공고|사전\s*규격\s*공개)")
    t = re.sub(rf"[\[(]\s*{word}\s*[\])]", " ", t, flags=re.I)
    tail = (r"\s*(?:관련\s*)?(?:(?:일반|제한|지명)\s*경쟁\s*)?(?:입찰\s*\(제안\)|입찰|제안)?\s*재?\s*(?:입찰)?\s*공고(?:\s*안내)?\s*$")
    t2 = re.sub(tail, "", t).strip()
    if len(re.sub(r"\W", "", t2)) >= 6:                 # 너무 짧아지면 원래 제목 유지
        t = t2
    t = re.sub(r"\s+", " ", t).strip()
    # 제목 전체를 감싼 괄호 한 겹만 제거
    for a, b in ("「」", "『』", "“”", "()", "''", '""'):
        if len(t) > 2 and t.startswith(a) and t.endswith(b):
            depth, inner_ok = 0, True
            for ch in t[1:-1]:                          # 안쪽 괄호 짝이 맞을 때만 바깥 한 겹을 벗긴다
                depth += (ch == a) - (ch == b) if a != b else (ch == a)
                if depth < 0 or (a == b and depth):
                    inner_ok = False
                    break
            if inner_ok and depth == 0:
                t = t[1:-1].strip()
    t = t.replace("`", "'")
    if len(re.sub(r"\W", "", t)) < 4:
        t = title.strip()
    return t, tags


def _md(date_str: str) -> str:
    m = re.search(r"(\d{1,2})\D+(\d{1,2})\D*$", date_str or "")
    return f"{int(m.group(1))}.{int(m.group(2)):02d}" if m else (date_str or "")


def merge_for_view(data: Dict[str, List[UnifiedNotice]], group_of: Dict[str, str]):
    """같은 그룹 안에서 두 게시판에 똑같이 올라온 공고(같은 날짜·같은 정리 제목)는 화면에 한 번만 보인다"""
    seen, view, merged = set(), {}, 0
    for bank, items in data.items():
        keep = []
        for it in items:
            t, tags = tidy_title(re.sub(r"^\[(용역|물품|공사|외자|기타)\]\s*", "", it.title))
            digits = re.sub(r"\D", "", it.date_str)
            k = (group_of.get(bank, bank), digits, re.sub(r"\W", "", t).lower(), tuple(tags))
            other = (k, bank)
            if any(prev[0] == k and prev[1] != bank for prev in seen):
                merged += 1
                continue
            seen.add(other)
            keep.append(it)
        view[bank] = keep
    return view, merged


def _doc(body: str) -> str:
    return ('<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width,initial-scale=1"><title>금융권 입찰공고</title></head>'
            f'<body style="margin:0;padding:0;background:#fff">{body}</body></html>')


def _heading(text: str, note: str = "") -> str:
    n = f' <span style="font-size:13px;font-weight:normal;color:#6b7280">{note}</span>' if note else ""
    return (f'<h2 style="font-size:18px;line-height:1.4;color:#111827;margin:32px 0 4px;padding-bottom:8px;'
            f'border-bottom:2px solid #111827">{text}{n}</h2>')


def _deadline_tag(it) -> str:
    if not it.deadline:
        return ""
    left = (datetime.strptime(it.deadline, "%Y-%m-%d").date() - datetime.now().date()).days
    if left < 0:
        return ' <span style="font-size:12px;color:#8a8f98;white-space:nowrap">마감됨</span>'
    when = "오늘 마감" if left == 0 else f"마감 {_md(it.deadline)} (D-{left})"
    return f' <span style="font-size:12px;color:{"#c0271d;font-weight:bold" if left <= 3 else "#4b5563"};white-space:nowrap">{when}</span>'


def _bid_rows(items: List[UnifiedNotice], focus, who: str = "", mark_new: bool = False) -> str:
    out = []
    for it in items:
        t, tags = tidy_title(it.title)
        hit = bool(focus and focus.search(it.title)) and "취소" not in tags
        style = "color:#111827;text-decoration:none"
        if "취소" in tags:
            style = "color:#8a8f98;text-decoration:line-through"
        elif hit:
            style += ";font-weight:bold"
        tag_html = "".join(f' <span style="font-size:12px;color:{TAG_STYLE.get(x, "#4b5563")};white-space:nowrap">[{x}]</span>' for x in tags)
        if mark_new and it.is_new:
            tag_html += ' <span style="font-size:12px;color:#c0271d">[새 공고]</span>'
        if "취소" not in tags:
            tag_html += _deadline_tag(it)
        lead = f'<div style="font-size:12px;color:#6b7280">{_html.escape(who)}</div>' if who else ""
        out.append(f'<tr valign="top"><td width="44" style="padding:6px 8px 6px 0;font-size:13px;color:#6b7280">{_md(it.date_str)}</td>'
                   f'<td style="padding:6px 0">{lead}'
                   f'<a href="{_html.escape(it.url, quote=True)}" target="_blank" style="{style}">{_html.escape(t)}</a>{tag_html}</td></tr>')
    return "".join(out)


def _latest_block(view, latest, group_of, focus, pick, days: int) -> str:
    """기간 안에 공고가 없던 기관의 가장 최근 공고. 수집 실패와 '원래 공고가 뜸한 곳'을 구분해 보여 준다"""
    items = [(b, it) for b, v in view.items() if not v and pick(b) for it in (latest.get(b) or [])[:1]]
    if not items:
        return ""
    items.sort(key=lambda x: re.sub(r"\D", "", x[1].date_str), reverse=True)
    rows = "".join(_bid_rows([it], focus, who=b) for b, it in items)
    return (f'<p style="font-size:14px;line-height:1.6;color:#374151;margin:24px 0 0;padding-bottom:6px;border-bottom:1px solid #d1d5db">'
            f'<b>최근 {days}일 안에 공고가 없던 {len(items)}곳의 마지막 공고</b></p>'
            f'<table role="presentation" style="width:100%;border-collapse:collapse;font-size:14px;line-height:1.45;margin-top:4px">{rows}</table>')


def _bid_block(view: Dict[str, List[UnifiedNotice]], group_of, focus, pick) -> str:
    """그룹 → 기관 → 공고 순. pick(it)이 참인 공고만."""
    html, last_group = [], None
    for bank, items in view.items():
        rows = sorted([it for it in items if pick(it)], key=lambda x: re.sub(r"\D", "", x.date_str), reverse=True)
        if not rows:
            continue
        g = group_of.get(bank, "기타")
        if g != last_group:
            last_group = g
            html.append(f'<tr><td colspan="2" style="padding:20px 0 2px;font-size:16px;font-weight:bold;color:#111827">'
                        f'<span style="color:{GROUP_COLORS.get(g, "#555")}">&#9632;</span> {_html.escape(g)}</td></tr>')
        html.append(f'<tr><td colspan="2" style="padding:10px 0 4px;font-size:13px;color:#374151;border-bottom:1px solid #e5e7eb">'
                    f'{_html.escape(bank)} <span style="color:#6b7280">{len(rows)}</span></td></tr>')
        html.append(_bid_rows(rows, focus))
    return f'<table role="presentation" style="width:100%;border-collapse:collapse;font-size:15px;line-height:1.45">{"".join(html)}</table>' if html else ""


def _other_block(view: Dict[str, List[UnifiedNotice]], group_of, focus, major) -> str:
    """주요 그룹이 아닌 곳은 기관 구분 없이 한 목록으로: 새 공고 먼저, 그다음 최신순. 기관명은 각 줄에 적는다"""
    items = [(bank, it) for bank, v in view.items() if group_of.get(bank, "기타") not in major for it in v]
    if not items:
        return ""
    items.sort(key=lambda x: (x[1].is_new, re.sub(r"\D", "", x[1].date_str)), reverse=True)
    rows = "".join(_bid_rows([it], focus, who=bank.replace("(나라장터)", ""), mark_new=True) for bank, it in items)
    return f'<table role="presentation" style="width:100%;border-collapse:collapse;font-size:15px;line-height:1.45;margin-top:8px">{rows}</table>'


def _news_block(news: Dict[str, List[NewsItem]], news_status: Dict[str, str], days: int, group_of: Dict[str, str], cap: int, major) -> str:
    rows, last_group, others = [], None, []

    def line(n):
        press = f' <span style="font-size:12px;color:#6b7280">{_html.escape(n.press)}</span>' if n.press else ""
        return (f'<tr valign="top"><td width="44" style="padding:5px 8px 5px 0;font-size:13px;color:#6b7280">{_md(n.date_str)}</td>'
                f'<td style="padding:5px 0"><a href="{_html.escape(n.url, quote=True)}" target="_blank" '
                f'style="color:#111827;text-decoration:none">{_html.escape(n.title)}</a>{press}</td></tr>')

    for company, items in news.items():
        items = items[:cap]
        if not items:
            continue
        g = group_of.get(company, "기타")
        if g not in major:
            others += items
            continue
        if g != last_group:
            last_group = g
            rows.append(f'<tr><td colspan="2" style="padding:20px 0 2px;font-size:16px;font-weight:bold;color:#111827">'
                        f'<span style="color:{GROUP_COLORS.get(g, "#555")}">&#9632;</span> {_html.escape(g)}</td></tr>')
        rows.append(f'<tr><td colspan="2" style="padding:10px 0 4px;font-size:13px;color:#374151;border-bottom:1px solid #e5e7eb">{_html.escape(company)}</td></tr>')
        rows += [line(n) for n in items]
    if others:
        rows.append(f'<tr><td colspan="2" style="padding:24px 0 6px;font-size:16px;font-weight:bold;color:#111827;border-bottom:1px solid #e5e7eb">{OTHER_LABEL}</td></tr>')
        rows += [line(n) for n in sorted(others, key=lambda x: x.date_str, reverse=True)]
    bad = [c for c, st in news_status.items() if st.startswith("실패")]
    if not rows and not bad:
        return ""
    html = _heading("금융사별 뉴스", f"최근 {days}일")
    if rows:
        html += f'<table role="presentation" style="width:100%;border-collapse:collapse;font-size:14px;line-height:1.45">{"".join(rows)}</table>'
    if bad:
        html += (f'<p style="font-size:13px;line-height:1.6;color:#6b7280;margin:12px 0 0">뉴스를 가져오지 못한 곳: '
                 f'{_html.escape(", ".join(bad))}</p>')
    return html


def trim_news(news: Dict[str, List[NewsItem]], budget: int) -> Dict[str, List[NewsItem]]:
    """메일에 남은 용량(바이트)만큼 금융사별로 한 건씩 돌아가며 채운다"""
    slim: Dict[str, List[NewsItem]] = {c: [] for c in news}
    budget -= 3000                                   # 그룹 제목 등 고정 비용
    for depth in range(max((len(v) for v in news.values()), default=0)):
        for c, items in news.items():
            if depth >= len(items):
                continue
            n = items[depth]
            cost = len(_html.escape(n.url + n.title + n.press).encode("utf-8")) + 260 + (150 if depth == 0 else 0)
            if cost > budget:
                return slim
            budget -= cost
            slim[c].append(n)
    return slim


def build_easy_report(view: Dict[str, List[UnifiedNotice]], days: int, group_of: Dict[str, str], failed: Dict[str, str],
                      url_of: Dict[str, str], focus, news=None, news_status=None, news_days: int = 0,
                      news_group: Dict[str, str] = None, news_cap: int = 5, major=None, latest=None, stale=None, streak=None) -> str:
    now = datetime.now()
    major = set(major or MAJOR_DEFAULT.split(","))
    is_major = lambda b: group_of.get(b, "기타") in major
    main_view = {b: v for b, v in view.items() if is_major(b)}
    main_all = [it for v in main_view.values() for it in v]
    main_new = sum(1 for it in main_all if it.is_new)
    every = [it for v in view.values() for it in v]
    n_new = sum(1 for it in every if it.is_new)
    n_focus = sum(1 for it in every if focus and focus.search(it.title) and "취소" not in tidy_title(it.title)[1])
    counts: Dict[str, int] = {}
    for bank, v in view.items():
        if v:
            g = group_of.get(bank, "기타") if is_major(bank) else "그 외"
            counts[g] = counts.get(g, 0) + len(v)
    if "그 외" in counts:                              # 항상 맨 뒤
        counts["그 외"] = counts.pop("그 외")

    h = [f'<div style="{_FONT};max-width:720px;margin:0 auto;padding:20px 16px 40px;color:#111827">']
    h.append(f'<h1 style="font-size:22px;line-height:1.35;margin:0 0 4px">금융권 입찰공고</h1>'
             f'<p style="font-size:13px;color:#6b7280;margin:0 0 16px">{now:%Y-%m-%d %H:%M} 수집, 최근 {days}일</p>')
    cell = ('<td style="width:33%;padding:12px 8px 12px 0;vertical-align:top"><div style="font-size:26px;line-height:1.2;font-weight:bold;color:{c}">{n}</div>'
            '<div style="font-size:13px;color:#4b5563">{t}</div></td>')
    h.append('<table role="presentation" style="width:100%;border-collapse:collapse;border-top:1px solid #d1d5db;border-bottom:1px solid #d1d5db"><tr>'
             + cell.format(n=n_new, t="새 공고", c="#c0271d" if n_new else "#111827")
             + cell.format(n=len(every), t="전체 공고", c="#111827")
             + cell.format(n=n_focus, t="인프라·보안 관련", c="#111827") + '</tr></table>')
    if counts:
        h.append('<p style="font-size:14px;line-height:1.7;color:#374151;margin:12px 0 0">'
                 + ", ".join(f'<span style="white-space:nowrap">{_html.escape(g)} <b>{n}</b></span>' for g, n in counts.items()) + '</p>')
    if n_focus:
        h.append('<p style="font-size:13px;color:#6b7280;margin:6px 0 0">굵은 제목은 인프라·보안 관련 공고입니다.</p>')
    if any(it.deadline for it in every):
        h.append('<p style="font-size:13px;color:#6b7280;margin:6px 0 0">마감일은 공고 본문에서 자동으로 읽은 값입니다. 참여 전에 원문을 확인하세요.</p>')
    undated = [b for b in view if view[b] and b in UNDATED]
    if undated:
        h.append(f'<p style="font-size:13px;color:#6b7280;margin:6px 0 0">{_html.escape(", ".join(undated))}: 등록일을 공개하지 않아 처음 확인한 날짜로 표시합니다.</p>')
    stale, streak = stale or {}, streak or {}
    if stale:
        h.append('<p style="font-size:13px;line-height:1.6;color:#92400e;margin:6px 0 0">오늘 접속하지 못해 이전에 모은 공고를 보여 주는 곳: '
                 + _html.escape(", ".join(f"{b} ({_md(d)} 수집)" for b, d in stale.items())) + '</p>')

    h.append(_heading("주요 금융그룹 새 공고", f"{main_new}건"))
    h.append(_bid_block(main_view, group_of, focus, lambda it: it.is_new)
             or '<p style="font-size:14px;color:#4b5563;margin:12px 0 0">새로 올라온 공고가 없습니다.</p>')
    if len(main_all) > main_new:
        h.append(_heading("주요 금융그룹 이전 공고", f"{len(main_all) - main_new}건"))
        h.append(_bid_block(main_view, group_of, focus, lambda it: not it.is_new))
    latest = latest or {}
    h.append(_latest_block(view, latest, group_of, focus, is_major, days))
    other = _other_block(view, group_of, focus, major)
    other_last = _latest_block(view, latest, group_of, focus, lambda b: not is_major(b), days)
    if other or other_last:
        o_new = n_new - main_new
        h.append(_heading(OTHER_LABEL, f"{len(every) - len(main_all)}건" + (f", 새 공고 {o_new}건" if o_new else "")))
        h.append(other or f'<p style="font-size:14px;color:#4b5563;margin:12px 0 0">최근 {days}일 안에 올라온 공고가 없습니다.</p>')
        h.append(other_last)

    empty = [b for b, v in view.items() if not v and b not in failed and not latest.get(b)]
    if failed:
        links = ", ".join((f'<a href="{_html.escape(url_of[b], quote=True)}" target="_blank" style="color:#1d4ed8">{_html.escape(b)}</a>'
                           if url_of.get(b) else _html.escape(b)) + "".join(f" ({x})" for x in [(re.search(r"사유: ([^)]+)", failed[b]) or [None, ""])[1],
                                                                 f"{streak[b]}일째" if streak.get(b, 0) > 1 else ""] if x)
                          for b in view if b in failed and not view[b] and not b.endswith("(나라장터)"))
        g2b_bad = [b for b in view if b in failed and not view[b] and b.endswith("(나라장터)")]
        if links or g2b_bad:
            h.append(_heading("직접 확인할 곳"))
        if g2b_bad:
            why = "인증키가 등록되지 않았습니다" if "서비스키" in failed[g2b_bad[0]] else "API 호출에 실패했습니다"
            h.append(f'<p style="font-size:14px;line-height:1.7;color:#374151;margin:8px 0 0">나라장터 {len(g2b_bad)}개 기관: {why}. '
                     f'{_html.escape(", ".join(b[:-6] for b in g2b_bad))}</p>')
        if links:
            h.append(f'<p style="font-size:14px;line-height:1.7;color:#374151;margin:8px 0 0">자동 수집에 실패했습니다. 누르면 공고 페이지가 열립니다.<br>{links}</p>')
    if empty:
        names = ", ".join((f'<a href="{_html.escape(url_of[b], quote=True)}" target="_blank" style="color:#4b5563">{_html.escape(b)}</a>'
                           if url_of.get(b) else _html.escape(b)) for b in sorted(empty, key=lambda b: not is_major(b)))
        h.append(f'<p style="font-size:13px;line-height:1.7;color:#6b7280;margin:16px 0 0">기간 내 공고 없음: 게시판은 열렸지만 '
                 f'최근 글에 입찰 공고가 없는 {len(empty)}곳입니다. {names}</p>')
    if news is not None:
        h.append(_news_block(news, news_status or {}, news_days or days, news_group or {}, news_cap, major))
    h.append('</div>')
    return _doc("".join(h))


def send_gmail(html_content: str, sender_email: str, app_password: str, receiver_arg: str, subject: str,
               to_addr: str = "lcscom@kakao.com"):
    logging.info("구글 SMTP 연결 및 메일 발송 시도 중...")
    try:
        # 받는 사람(To)에는 대표 주소 하나만 표시하고, 실제 수신자는 모두 숨은참조(BCC)로 보낸다.
        # BCC는 헤더에 쓰지 않고 SMTP 수신 목록에만 넣어야 서로의 주소가 보이지 않는다.
        to_addr = (to_addr or "").strip() or sender_email
        bcc = [r.strip() for r in (receiver_arg or "").split(",") if r.strip()]
        receivers = list(dict.fromkeys([to_addr] + bcc))

        msg = MIMEMultipart("alternative")
        msg["Subject"] = subject
        msg["From"] = sender_email
        msg["To"] = to_addr

        msg.attach(MIMEText(html_content, "html", "utf-8"))

        for attempt in range(1, 4):                 # 접속 단계의 일시 오류만 재시도(전송이 시작된 뒤에는 중복 발송 위험)
            step = "connect"
            try:
                with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=60) as server:
                    server.login(sender_email, app_password)
                    step = "sending"
                    refused = server.sendmail(sender_email, receivers, msg.as_string())
                    step = "sent"
                    if refused:
                        logging.warning(f"일부 주소가 거부됨: {', '.join(refused)}")
                break
            except smtplib.SMTPAuthenticationError:
                raise
            except (OSError, smtplib.SMTPException) as e:
                if step == "sent":                  # 전송은 끝났고 접속을 닫다가 난 오류
                    break
                if step == "sending" or attempt == 3:
                    raise
                logging.warning(f"메일 서버 접속 실패({type(e).__name__}), {attempt * 20}초 뒤 다시 시도")
                time.sleep(attempt * 20)

        logging.info(f"이메일 발송 성공: To {to_addr} / BCC {len([r for r in receivers if r != to_addr])}명")
        return True
    except smtplib.SMTPAuthenticationError as e:
        logging.error(f"이메일 발송 실패(로그인 거부): Gmail 2단계 인증 후 발급한 '앱 비밀번호' 16자리인지 확인하세요. {e}")
    except Exception as e:
        logging.error(f"이메일 발송 실패: {e}")
    return False


# ==========================================
# 3. 메인 실행부
# ==========================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "fsi_config.json")
KEYRING_SERVICE = "fsiradar"


def load_config() -> dict:
    """스크립트 폴더의 fsi_config.json (setup_windows.bat 이 생성). 비밀번호는 여기에 저장하지 않음"""
    try:
        with open(CONFIG_PATH, encoding="utf-8-sig") as f:
            return json.load(f)
    except FileNotFoundError:
        return {}
    except Exception as e:
        logging.warning(f"설정 파일을 읽지 못했습니다({CONFIG_PATH}): {e}")
        return {}


def secret_from_keyring(name: str) -> str:
    """Windows 자격 증명 관리자(keyring)에 저장된 값 조회. 없거나 keyring 미설치면 빈 문자열"""
    if not name:
        return ""
    try:
        import keyring
        return keyring.get_password(KEYRING_SERVICE, name) or ""
    except Exception:
        return ""


KR_HOLIDAYS = {                       # 평일에 걸리는 공휴일·대체공휴일 (주말은 요일로 거른다). 2027년은 우주항공청 월력요항과 대조
    "2026-01-01": "신정연휴", "2026-02-16": "설날 전날", "2026-02-17": "설날",
    "2026-02-18": "설날 다음날", "2026-03-02": "삼일절 대체공휴일", "2026-05-01": "노동절",
    "2026-05-05": "어린이날", "2026-05-25": "부처님오신날 대체공휴일", "2026-06-03": "지방선거일",
    "2026-07-17": "제헌절", "2026-08-17": "광복절 대체공휴일", "2026-09-24": "추석 전날",
    "2026-09-25": "추석", "2026-10-05": "개천절 대체공휴일", "2026-10-09": "한글날",
    "2026-12-25": "기독탄신일",
    "2027-01-01": "신정연휴", "2027-02-08": "설날 다음날", "2027-02-09": "설날 대체공휴일",
    "2027-03-01": "삼일절", "2027-05-03": "노동절 대체공휴일", "2027-05-05": "어린이날",
    "2027-05-13": "부처님오신날", "2027-07-19": "제헌절 대체공휴일", "2027-08-16": "광복절 대체공휴일",
    "2027-09-14": "추석 전날", "2027-09-15": "추석", "2027-09-16": "추석 다음날",
    "2027-10-04": "개천절 대체공휴일", "2027-10-11": "한글날 대체공휴일", "2027-12-27": "기독탄신일 대체공휴일",
    "2028-01-26": "설날 전날", "2028-01-27": "설날", "2028-01-28": "설날 다음날",
    "2028-03-01": "삼일절", "2028-04-12": "국회의원 선거일", "2028-05-01": "노동절",
    "2028-05-02": "부처님오신날", "2028-05-05": "어린이날", "2028-06-06": "현충일",
    "2028-07-17": "제헌절", "2028-08-15": "광복절", "2028-10-02": "추석 전날",
    "2028-10-03": "개천절; 추석", "2028-10-04": "추석 다음날", "2028-10-05": "추석 대체공휴일",
    "2028-10-09": "한글날", "2028-12-25": "기독탄신일",
}


def closed_reason(day, extra=()) -> str:
    """발송하지 않는 날이면 이유(토요일·일요일·공휴일 이름), 평일이면 빈 문자열"""
    if day.weekday() >= 5:
        return "토요일" if day.weekday() == 5 else "일요일"
    key = day.strftime("%Y-%m-%d")
    if key in KR_HOLIDAYS:
        return KR_HOLIDAYS[key]
    if key in {str(x).strip() for x in extra}:
        return "추가 지정 휴일"
    if key > max(KR_HOLIDAYS)[:4] + "-12-31":
        logging.warning(f"{key[:4]}년 공휴일 표가 없어 주말만 거릅니다. 설정 파일의 holidays 에 날짜를 추가하세요.")
    return ""


def run():
    for stream in (sys.stdout, sys.stderr):        # Windows 콘솔/작업 스케줄러 로그에서 한글 깨짐 방지
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    cfg = load_config()
    parser = argparse.ArgumentParser(description="금융그룹·전 계열사 입찰공고 수집 및 구글 메일 발송기")
    parser.add_argument("--days", type=int, default=int(cfg.get("days", 7)), help="최근 N일치 (기본값: 7일)")
    parser.add_argument("--html", type=str, default=os.path.join(BASE_DIR, "fsi_report.html"), help="저장할 HTML 경로")
    parser.add_argument("--csv", type=str, default=os.path.join(BASE_DIR, "fsi_report.csv"), help="저장할 CSV 경로")

    parser.add_argument("--send-email", action="store_true", help="이메일 발송 실행 여부")
    parser.add_argument("--sender", type=str, default=cfg.get("sender"), help="구글 메일 주소")
    parser.add_argument("--password", type=str, default=os.environ.get("FSI_SMTP_PASSWORD"),
                        help="구글 16자리 앱 비밀번호 (환경변수 FSI_SMTP_PASSWORD 로도 지정 가능)")
    parser.add_argument("--receiver", type=str, default=cfg.get("receiver"), help="숨은참조(BCC)로 받을 주소 (2개 이상일 경우 콤마로 구분)")
    parser.add_argument("--to", type=str, default=cfg.get("to", "lcscom@kakao.com"), help="받는 사람(To)에 표시할 대표 주소")

    parser.add_argument("--only", type=str, default="", help="그룹/기관명 부분일치 필터 (콤마 구분, 예: KB,하나)")
    parser.add_argument("--workers", type=int, default=12, help="정적 수집 동시 실행 수")
    parser.add_argument("--engine", choices=["selenium", "auto", "static"], default="selenium",
                        help="selenium(기본): 전 소스를 Chrome으로 렌더링 수집 / auto: requests 우선, 실패 시 Selenium / static: requests만")
    parser.add_argument("--selenium-workers", type=int, default=4, help="Selenium(Chrome) 동시 실행 수")
    parser.add_argument("--no-selenium", action="store_true", help="--engine static 과 동일")
    parser.add_argument("--g2b-key", type=str, default=os.environ.get("G2B_SERVICE_KEY", ""),
                        help="공공데이터포털 나라장터 입찰공고정보서비스 인증키(Decoding). 환경변수 G2B_SERVICE_KEY 가능. 없으면 나라장터 수집 생략")
    parser.add_argument("--g2b-orgs", type=str, default=cfg.get("g2b_orgs", ""), help="나라장터 수요기관명 추가 (콤마 구분, 예: 한국수출입은행,신용보증기금)")
    parser.add_argument("--g2b-base", type=str, default=G2B_BASE, help="나라장터 API Base URL")
    parser.add_argument("--keywords", type=str, default=cfg.get("keywords", ""),
                        help="관심 키워드(콤마 구분). 지정 시 제목에 하나라도 포함된 공고만 리포트에 남김")
    parser.add_argument("--state", type=str, default=cfg.get("state", os.path.join(BASE_DIR, "fsi_seen.json")),
                        help="이전 실행 기록 파일(JSON). 지정 시 처음 보는 공고만 NEW 표시")
    parser.add_argument("--headed", action="store_true", help="Chrome 창을 띄워 실행(헤드리스 차단 사이트 대응)")
    parser.add_argument("--debug-dir", type=str, default=os.path.join(BASE_DIR, "fsi_debug"),
                        help="목록을 못 읽은 소스의 화면(PNG)·HTML 저장 폴더 (빈 문자열이면 저장 안 함)")
    parser.add_argument("--insecure", action="store_true", help="TLS 인증서 검증 생략(인증서 체인 오류 사이트용)")
    parser.add_argument("--hide-empty", action="store_true", help="공고 0건 기관 행을 리포트에서 제외")
    parser.add_argument("--status", type=str, default=os.path.join(BASE_DIR, "fsi_status.csv"), help="기관별 수집 상태 진단 CSV 경로")
    parser.add_argument("--no-news", action="store_true", help="금융사별 뉴스 수집 생략")
    parser.add_argument("--news-days", type=int, default=int(cfg.get("news_days", 0)), help="뉴스 수집 기간(일). 0이면 --days 와 같게")
    parser.add_argument("--news-max", type=int, default=int(cfg.get("news_max", 5)), help="금융사별 뉴스 최대 건수 (기본 5)")
    parser.add_argument("--news-keywords", type=str, default=cfg.get("news_keywords", ""),
                        help="뉴스 주제 키워드(콤마 구분, 예: 클라우드,AI,차세대,전산). 지정 시 해당 주제 기사만")
    parser.add_argument("--news-csv", type=str, default=os.path.join(BASE_DIR, "fsi_news.csv"), help="뉴스 CSV 경로")
    parser.add_argument("--history", type=str, default=os.path.join(BASE_DIR, "fsi_history.csv"),
                        help="공고 누적 기록 CSV 경로 (빈 문자열이면 기록 안 함)")
    parser.add_argument("--no-retry", action="store_true", help="실패한 기관 재시도 생략")
    parser.add_argument("--style", choices=["easy", "classic"], default=cfg.get("style", "easy"),
                        help="easy(기본): 새 공고 먼저, 그룹별로 묶은 리포트 / classic: 이전의 3열 표")
    parser.add_argument("--major-groups", type=str, default=cfg.get("major_groups", MAJOR_DEFAULT),
                        help="위쪽에 그룹별로 보여줄 주요 금융그룹(콤마 구분). 나머지는 아래 한 묶음")
    parser.add_argument("--focus-keywords", type=str, default=cfg.get("focus_keywords", FOCUS_DEFAULT),
                        help="굵게 표시할 관심 키워드(콤마 구분). 기본은 인프라·보안")

    parser.add_argument("--max-minutes", type=int, default=int(cfg.get("max_minutes", 12)),
                        help="홈페이지 수집 시간 상한(분). 넘으면 모은 데까지로 리포트를 만든다. 0이면 제한 없음")
    parser.add_argument("--no-deadline", action="store_true", help="공고 본문에서 마감일 찾기 생략")
    parser.add_argument("--force", action="store_true", help="오늘 이미 메일을 보냈어도 다시 보냄")
    parser.add_argument("--weekdays-only", action="store_true",
                        help="토·일·공휴일이면 수집도 발송도 하지 않고 바로 종료 (예약 실행용)")

    args = parser.parse_args()
    if args.weekdays_only:
        why = closed_reason(datetime.now(), cfg.get("holidays") or [])
        if why:
            logging.info(f"휴일({why})이라 수집과 메일 발송을 건너뜁니다.")
            return
    lock = single_instance(os.path.join(BASE_DIR, "fsi.lock"))
    if lock is None:
        logging.error("이미 다른 창에서 수집이 돌고 있어 끝냅니다.")
        sys.exit(4)
    cache_path = os.path.join(os.path.dirname(os.path.abspath(args.state)), "fsi_cache.json") if args.state else ""
    cache = read_json(cache_path)
    if args.weekdays_only:
        if args.send_email and not args.force and cache.get("mailed") == datetime.now().strftime("%Y-%m-%d"):
            logging.info("오늘은 이미 메일을 보냈습니다. 다시 보내려면 --force 를 붙이세요.")
            return
        wait_network()
    if cfg.get("hide_empty"):
        args.hide_empty = True
    if cfg.get("news") is False:
        args.no_news = True
    if not args.password:                           # 인자·환경변수에 없으면 Windows 자격 증명 관리자에서 조회
        args.password = secret_from_keyring(args.sender)
    if not args.g2b_key:
        args.g2b_key = secret_from_keyring("g2b_service_key")
    if args.insecure:
        requests.packages.urllib3.disable_warnings()

    if args.headed:
        os.environ["FSI_HEADED"] = "1"
    DEBUG["dir"] = args.debug_dir
    if args.no_selenium:
        args.engine = "static"
    args.no_selenium = args.engine == "static"
    only = [k.strip() for k in args.only.split(",") if k.strip()]
    def wanted(group, name):
        return not only or any(k in group or k in name for k in only)

    logging.info(f"수집 시작 (최근 {args.days}일 기준)")
    start_time = time.time()
    RUN["deadline"] = start_time + args.max_minutes * 60 if args.max_minutes > 0 else 0.0

    all_data: Dict[str, List[UnifiedNotice]] = {}
    status: Dict[str, str] = {}
    legacy = [(g, n, f) for g, n, f in LEGACY if wanted(g, n)]
    sources = [s for s in SOURCES if wanted(s.group, s.name) or (s.fallback_for and wanted(s.group, s.fallback_for))]
    primary = [s for s in sources if not s.fallback_for]
    fallbacks = [s for s in sources if s.fallback_for]
    # 지난번에 메뉴를 눌러 찾아낸 입찰 게시판은 바로 연다 (안 열리면 아래에서 원래 주소로 다시 시도)
    original = {s.name: s for s in primary}
    UNDATED.clear(); UNDATED.update(cache.get("undated") or {})
    known = {n: v["url"] for n, v in (cache.get("sources") or {}).items() if v.get("url")}
    primary = [replace(s, url=known[s.name], bid_only=True) if s.name in known else s for s in primary]
    REUSED.clear(); REUSED.update(s.name for s in primary if s.name in known)
    selenium_jobs: List[Source] = []
    if DEBUG["dir"] and os.path.isdir(DEBUG["dir"]):     # 지난 실행의 진단 화면이 섞이지 않게 이번 대상 것만 지운다
        for s_ in primary:
            base = os.path.join(DEBUG["dir"], re.sub(r"[^0-9A-Za-z가-힣]+", "_", s_.name))
            for ext in (".html", ".png"):
                try: os.remove(base + ext)
                except OSError: pass

    def run_source(src: Source):
        items, raw = collect_static(src, args.days, args.insecure)
        return items, raw

    with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, args.workers)) as executor:
        futures = {}
        for g, n, f in legacy:
            futures[executor.submit(_bounded, lambda f=f: f(args.days), 90)] = ("legacy", n)
        for s in primary:
            if args.engine == "selenium" or (s.mode == "selenium" and args.engine == "auto"):
                selenium_jobs.append(s)
            else:
                futures[executor.submit(run_source, s)] = ("src", s)

        for future in concurrent.futures.as_completed(futures):
            kind, ref = futures[future]
            if kind == "legacy":
                try:
                    all_data[ref] = future.result() or []
                    for it in all_data[ref]:
                        it.title = TAIL_NOISE_RE.sub("", it.title).strip()
                    status[ref] = f"전용 수집기: 공고 {len(all_data[ref])}"
                except Exception as e:
                    logging.error(f"[{ref}] 치명적 오류 발생: {e}")
                    all_data[ref] = []
                    status[ref] = f"실패: {type(e).__name__}"
                continue
            src = ref
            try:
                items, raw = future.result()
                if raw == 0 and src.mode == "auto" and args.engine == "auto":
                    selenium_jobs.append(src)          # 정적 HTML에 목록이 없음 → JS 렌더링 재시도
                    status[src.name] = "static: 목록 없음 → Selenium 재시도"
                else:
                    all_data[src.name] = items
                    status[src.name] = f"static: 행 {raw} → 공고 {len(items)}" if raw else "static: 목록 행을 찾지 못함"
                    logging.info(f"[{src.name}] 완료 ({len(items)}건)")
            except Exception as e:
                if src.mode == "auto" and args.engine == "auto":
                    selenium_jobs.append(src)
                    status[src.name] = f"static 실패({type(e).__name__}) → Selenium 재시도"
                else:
                    all_data[src.name] = []
                    status[src.name] = f"실패(static): {type(e).__name__}: {str(e)[:120]}"
                    logging.warning(f"[{src.name}] 수집 실패: {type(e).__name__}")

    # 지난번에 실패한 곳을 먼저 돌린다 → 느린 사이트가 맨 끝에 남아 전체를 붙잡지 않는다
    selenium_jobs.sort(key=lambda x: -int((cache.get("sources") or {}).get(x.name, {}).get("fail", 0) or 0))
    run_selenium_queue(selenium_jobs, args.days, args.selenium_workers, all_data, status,
                       static_fallback=True, insecure=args.insecure)

    # 일시적 오류(접속 끊김·타임아웃)로 실패한 기관은 마지막에 한 번 더 시도
    if not args.no_retry:
        retry_jobs = [original[s.name] for s in primary if s.name not in HUNG and (status.get(s.name, "").startswith("실패")
                      and not re.search(r"Timeout|HTTPError|사유", status.get(s.name, "")) or (s.name in known and "찾지 못함" in status.get(s.name, "")))]
        if retry_jobs and _time_left() > 60:
            REUSED.clear()
            logging.info(f"실패 {len(retry_jobs)}곳 재시도: {', '.join(s.name for s in retry_jobs)}")
            before = {s.name: status.get(s.name, "") for s in retry_jobs}
            if args.engine == "static":
                for s_ in retry_jobs:
                    try:
                        items, raw = collect_static(s_, args.days, args.insecure)
                        all_data[s_.name] = items
                        status[s_.name] = f"static: 행 {raw} → 공고 {len(items)}" if raw else "static: 목록 행을 찾지 못함"
                    except Exception as e:
                        status[s_.name] = f"실패(static): {type(e).__name__}: {str(e)[:120]}"
            else:
                run_selenium_queue(retry_jobs, args.days, min(2, args.selenium_workers), all_data, status,
                                   static_fallback=True, insecure=args.insecure)
            for s_ in retry_jobs:
                if status.get(s_.name, "").startswith("실패"):
                    status[s_.name] = before[s_.name] + " (재시도도 실패)"
                else:
                    status[s_.name] = "재시도 성공 · " + status[s_.name]

    # 전용 수집기가 0건일 때만 대체 소스 사용 (예: IBK시스템 전자구매 → IBK시스템 홈페이지 게시판)
    for fb in fallbacks:
        if all_data.get(fb.fallback_for):
            continue
        try:
            items, raw = collect_static(fb, args.days, args.insecure)
            for it in items:
                it.bank = fb.fallback_for
            if items:
                all_data[fb.fallback_for] = items
                status[fb.fallback_for] = f"대체소스({fb.name}): 행 {raw} → 공고 {len(items)}"
        except Exception as e:
            logging.warning(f"[{fb.name}] 대체 수집 실패: {type(e).__name__}")

    # 나라장터 API (인증키가 있을 때만)
    g2b_orgs = [o for o in G2B_ORGS if wanted(o[1], o[0])]
    for extra in [x.strip() for x in args.g2b_orgs.split(",") if x.strip()]:
        g2b_orgs.append((f"{extra}(나라장터)", "나라장터", {"dminsttNm": extra}))
    if args.g2b_key and g2b_orgs:
        first, rest = g2b_orgs[0], g2b_orgs[1:]
        RUN["g2b_end"] = time.time() + G2B_BUDGET
        try:
            all_data[first[0]], status[first[0]] = collect_g2b(first[0], first[2], args.days, args.g2b_key, args.g2b_base)
        except Exception as e:
            all_data[first[0]], status[first[0]] = [], f"실패(나라장터 API): {type(e).__name__}"
        logging.info(f"[{first[0]}] {status[first[0]]}")
        if "등록되지 않은 서비스키" in status[first[0]]:      # 키 문제면 나머지 기관도 똑같이 실패하므로 부르지 않는다
            for n, _, _ in rest:
                all_data[n], status[n] = [], status[first[0]]
            rest = []
        with concurrent.futures.ThreadPoolExecutor(max_workers=4) as executor:
            futs = {executor.submit(collect_g2b, n, q, args.days, args.g2b_key, args.g2b_base): n for n, g, q in rest}
            for fut in concurrent.futures.as_completed(futs):
                n = futs[fut]
                try:
                    all_data[n], status[n] = fut.result()
                except Exception as e:
                    all_data[n], status[n] = [], f"실패(나라장터 API): {type(e).__name__}"
                logging.info(f"[{n}] {status[n]}")
    elif g2b_orgs:
        g2b_orgs = []
        logging.info("나라장터 API 생략: --g2b-key 또는 환경변수 G2B_SERVICE_KEY 미지정")

    # 출력 순서: 그룹 순 → (기존 전용 수집기 → 레지스트리 순)
    ordered_names, colors = [], {}
    legacy_colors = {"KB국민은행": "#ffbc00", "하나금융TI": "#008485", "IBK기업은행": "#0056a6",
                     "농협": "#009341", "우리에프아이에스": "#0072bc", "신한금융그룹": "#0046ff"}
    for g in GROUP_ORDER:
        for lg, n, _ in legacy:
            if lg == g:
                ordered_names.append(n); colors[n] = legacy_colors.get(n, GROUP_COLORS[g])
        for s in primary:
            if s.group == g:
                ordered_names.append(s.name); colors[s.name] = GROUP_COLORS[g]
        for n, og, _ in g2b_orgs:
            if og == g:
                ordered_names.append(n); colors[n] = GROUP_COLORS[g]
    for n, og, _ in g2b_orgs:
        if og not in GROUP_ORDER:
            ordered_names.append(n); colors[n] = "#555"

    failed = {n: st for n, st in status.items() if st.startswith("실패") or "찾지 못함" in st}
    if args.engine != "static":
        for n in known:                             # 기억해 둔 주소로 성공한 곳
            if n in original and n not in failed:
                FOUND_URL.setdefault(n, known[n])
    stale = use_cache(cache, ordered_names, failed, all_data, status, _cutoff(args.days))
    streak = {n: cache["sources"].get(n, {}).get("fail", 0) for n in failed}
    if stale:
        logging.warning(f"오늘 실패해 이전 수집분으로 채운 곳: {', '.join(stale)}")
    ordered_data = {n: all_data.get(n, []) for n in ordered_names}
    kws = [k.strip().lower() for k in args.keywords.split(",") if k.strip()]
    if kws:
        ordered_data = {n: [it for it in v if any(k in it.title.lower() for k in kws)] for n, v in ordered_data.items()}
    save_state = None
    if args.state:                                  # 메일을 쓰는 PC에서는 메일이 나간 뒤에만 '본 공고'로 확정한다
        save_state = apply_state(ordered_data, args.state, commit=not (args.send_email or (args.sender and args.receiver)))
    if not args.no_deadline:
        try:
            boards = {s_.url for s_ in SOURCES} | set(FOUND_URL.values())
            logging.info(f"마감일 확인: {fill_deadlines(ordered_data, boards, cache, args.insecure)}건에서 찾음")
        except Exception as e:
            logging.warning(f"마감일 확인 생략: {type(e).__name__}")
    for n, v in ordered_data.items():               # 이전 수집분에도 마감일이 남도록
        if n in cache["sources"] and n not in failed and not kws:
            cache["sources"][n]["items"] = [[i.date_str, i.title, i.url, i.deadline] for i in v]
    cache["undated"] = UNDATED
    if cache_path:
        write_text_safe(cache_path, json.dumps(cache, ensure_ascii=False))
    if args.hide_empty:
        ordered_data = {n: v for n, v in ordered_data.items() if v or n in failed}

    html_content = build_html_content(ordered_data, args.days, colors, failed)

    # 금융사별 뉴스 (리포트 맨 끝)
    news_data, news_status = {}, {}
    if not args.no_news:
        targets = [t for t in NEWS_TARGETS if wanted(t[0], t[1])]
        news_days = args.news_days or args.days
        news_kws = [k.strip() for k in args.news_keywords.split(",") if k.strip()]
        if targets:
            logging.info(f"금융사별 뉴스 수집 시작 ({len(targets)}곳, 최근 {news_days}일, 금융사당 최대 {args.news_max}건)")
            news_data, news_status = collect_news(targets, news_days, max(1, args.news_max), news_kws, args.insecure)
            news_colors = {t[1]: GROUP_COLORS.get(t[0], "#333") for t in targets}
            n_total = sum(len(v) for v in news_data.values())
            n_fail = sum(1 for v in news_status.values() if v.startswith("실패"))
            logging.info(f"뉴스 수집 완료: {n_total}건 (실패 {n_fail}곳)")
            if args.style == "classic" and (n_total or n_fail):
                html_content += build_news_html(news_data, news_days, news_colors, news_status)
            write_csv_safe(args.news_csv, [["금융사", "일자", "제목", "언론사", "URL"]] + [
                [n.company, n.date_str, n.title, n.press, n.url] for items in news_data.values() for n in items])

    total_count = sum(len(v) for v in ordered_data.values())
    mail_html = html_content
    if args.style == "easy":
        group_of = {s_.name: s_.group for s_ in primary}
        group_of.update({n: g for g, n, _ in legacy})
        group_of.update({n: g for n, g, _ in g2b_orgs})
        page_of = {s_.name: FOUND_URL.get(s_.name) or s_.url for s_ in SOURCES}
        latest = {n: v for n, v in LATEST.items() if n in ordered_data and not ordered_data[n] and n not in failed}
        if kws:
            latest = {n: [it for it in v if any(k in it.title.lower() for k in kws)] for n, v in latest.items()}
        view, merged = merge_for_view(ordered_data, group_of)
        total_count -= merged
        if merged:
            logging.info(f"같은 그룹 두 게시판에 겹쳐 올라온 공고 {merged}건은 리포트에서 한 번만 표시 (CSV에는 모두 저장)")

        def render(news):
            return build_easy_report(view, args.days, group_of, failed, page_of, focus_regex(args.focus_keywords),
                                     None if args.no_news else news, news_status, args.news_days or args.days,
                                     {t[1]: t[0] for t in NEWS_TARGETS}, max(1, args.news_max),
                                     [x.strip() for x in args.major_groups.split(",") if x.strip()], latest, stale, streak)
        html_content = mail_html = render(news_data)
        if news_data and len(html_content.encode("utf-8")) > MAIL_LIMIT:
            room = MAIL_LIMIT - len(render({}).encode("utf-8"))
            slim = trim_news(news_data, room)
            mail_html = render(slim)
            for _ in range(3):                         # 어림값이라 남은 자리가 있으면 더 채운다
                left = MAIL_LIMIT - len(mail_html.encode("utf-8"))
                room += left
                more = trim_news(news_data, room)
                html2 = render(more)
                if left < 700 or len(html2.encode("utf-8")) > MAIL_LIMIT:
                    break
                slim, mail_html = more, html2
            logging.info(f"메일 본문 크기 때문에 뉴스를 {sum(map(len, news_data.values()))}건 중 "
                         f"{sum(map(len, slim.values()))}건만 실음 (HTML 파일에는 모두)")
    else:
        html_content = mail_html = _doc(html_content)

    logging.info(f"HTML 저장: {write_text_safe(args.html, html_content) or '실패'}")
    saved = write_csv_safe(args.csv, [["기관명", "등록일", "NEW여부", "공고명", "URL", "마감일"]] + [
        [i.bank, i.date_str, "NEW" if i.is_new else "", i.title, i.url, i.deadline] for v in ordered_data.values() for i in v])
    logging.info(f"CSV 저장: {saved or '실패'}")

    if args.history:
        try:
            added = append_history(args.history, ordered_data)
            logging.info(f"누적 기록 저장: {args.history} (신규 {added}건)")
        except Exception as e:
            logging.warning(f"누적 기록 저장 실패: {type(e).__name__}")

    if args.status:
        url_of = {s.name: s.url for s in SOURCES}
        out = [["기관명", "수집상태", "목록URL", "판정", "기간 이전 최근 공고", "연속 실패(일)", "마지막 성공일"]]
        for n in ordered_names:
            last, rec = LATEST.get(n) or [], cache["sources"].get(n, {})
            verdict = ("실패 (이전 수집분 표시)" if n in stale else "실패" if n in failed else "공고 있음" if all_data.get(n) else
                       "정상 (기간 내 공고 없음)" if last or n in EMPTY else "게시판은 열렸지만 입찰 글 없음")
            out.append([n, redact(status.get(n, "미실행")), FOUND_URL.get(n) or url_of.get(n, ""), verdict,
                        f"{last[0].date_str} {last[0].title}" if last else "", rec.get("fail") or "", rec.get("ok", "")])
        out += [[f"[뉴스] {n}", st, NEWS_RSS, "", "", "", ""] for n, st in news_status.items()]
        write_csv_safe(args.status, out)
        logging.info(f"상태 진단 저장 완료: {args.status} (실패/미검출 {len(failed)}곳)")

    elapsed = round(time.time() - start_time, 2)
    logging.info(f"수집 완료: {len(ordered_names)}개 기관, 총 {total_count}건 (소요시간: {elapsed}초)")

    if args.send_email:
        if not (args.sender and args.password and args.receiver):
            logging.error("이메일 발송 실패: 발신 주소·앱 비밀번호·수신 주소가 필요합니다. setup_windows.bat 을 실행하거나 --sender/--password/--receiver 를 지정하세요.")
            sys.exit(2)
        else:
            today_str = datetime.now().strftime("%Y-%m-%d")
            subject = f"[금융권 입찰공고] {today_str} 수집 리포트 (총 {total_count}건)"
            homepage = [n for n in ordered_names if not n.endswith("(나라장터)")]
            bad = sum(1 for n in homepage if n in failed)
            if homepage and bad * 2 > len(homepage):       # 절반 넘게 실패 = 인터넷·Chrome 문제일 가능성
                subject = f"[수집 이상: {bad}/{len(homepage)}곳 실패] " + subject
            if not send_gmail(mail_html, args.sender, args.password, args.receiver, subject, args.to):
                sys.exit(3)
            if save_state:
                save_state()
            cache["mailed"] = today_str
            if cache_path:
                write_text_safe(cache_path, json.dumps(cache, ensure_ascii=False))


def main():
    """예상 못 한 오류로 멈추면 로그에 남기고, 메일 발송 실행이었다면 보내는 사람 본인에게만 알린다"""
    try:
        return run()
    except Exception as e:
        logging.error("실행 중 오류로 중단:\n" + redact(traceback.format_exc()))
        if "--send-email" in sys.argv:
            cfg = load_config()
            sender = cfg.get("sender")
            pw = os.environ.get("FSI_SMTP_PASSWORD") or (secret_from_keyring(sender) if sender else "")
            if sender and pw:
                body = _doc(f'<p style="font-size:15px;line-height:1.6;padding:16px">입찰공고 수집이 오류로 멈췄습니다.<br>'
                            f'{_html.escape(redact(f"{type(e).__name__}: {e}"))[:500]}<br>자세한 내용은 logs 폴더의 오늘 파일에 있습니다.</p>')
                send_gmail(body, sender, pw, "", f"[금융권 입찰공고] {datetime.now():%Y-%m-%d} 수집 중단", sender)
        sys.exit(1)


if __name__ == "__main__":
    main()
