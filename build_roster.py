#!/usr/bin/env python3
"""
构建并维护 IEEE/ACM Fellow 与中外院士权威名单库。

数据来源（全为公开权威数据源，无人工猜测）：
  1. Wikidata SPARQL：IEEE Fellow、ACM Fellow、CAS、CAE、US NAS、US NAE、UK FRS、
     UK FREng、Academia Europaea (MAE)、FCAE、ATSE、FAA（含中英文名、现工作单位 P108、
     国家/地区 P27、OpenAlex Author ID P10283、ORCID P496、当选年份 P585）。
  2. 中国科学院学部官网 (casad.cas.cn)：6 大学部全体院士 + 外籍院士。
  3. 中国工程院官网 (cae.cn)：全体院士名单。
  4. 本地人工官网核实覆盖层 (data/curated_overrides.json)：2024–2027 最新增选（含 IEEE
     Class of 2026/2027、ACM 2025、CAS/CAE 2025 等）、头衔勘误与非 Fellow 防误报黑名单。
  5. 可选实时查询官方 IEEE Fellows Directory (services27.ieee.org/fellowsdirectory)。

用法：
  python build_roster.py                      # 正常构建（自动复用 data/cache_roster 缓存）
  python build_roster.py --refresh            # 忽略缓存重新拉取全部公开数据源
  python build_roster.py --query-ieee "Luo, Jiebo"  # 测试实时查询官方 IEEE Fellows Directory
"""

import argparse
import csv
import json
import os
import re
import sys
import time
import unicodedata
from collections import defaultdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import requests
from bs4 import BeautifulSoup

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
CACHE_DIR = DATA_DIR / "cache_roster"
LEGACY_DIR = DATA_DIR / "legacy_rosters"
OVERRIDES_PATH = DATA_DIR / "curated_overrides.json"
ROSTER_JSON = DATA_DIR / "fellow_academician_roster.json"
ROSTER_XLSX = DATA_DIR / "fellow_academician_roster.xlsx"
ROSTER_CSV = DATA_DIR / "fellow_academician_roster.csv"
ROSTER_HTML = DATA_DIR / "fellow_academician_roster_viewer.html"

BROWSER_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
}

HEADERS = {
    "User-Agent": "CitationAuditToolkit/1.0 (Academic citation verification; mailto:research@local.edu)",
    "Accept": "application/json, text/html;q=0.9,*/*;q=0.8",
}

WIKIDATA_SPARQL = "https://query.wikidata.org/sparql"
IEEE_SEARCH_URL = "https://services27.ieee.org/fellowsdirectory/keywordsearch.html"

# 12 个权威头衔/院士类别定义（过滤 2010 年前已故历史人物以保持当代施引核验精度）
WIKIDATA_SOURCES = [
    ("IEEE_Fellow", "wdt:P166", "wd:Q111734", "p:P166", "ps:P166", "IEEE Fellow", False),
    ("ACM_Fellow", "wdt:P166", "wd:Q18748039", "p:P166", "ps:P166", "ACM Fellow", False),
    ("CAS", "wdt:P463", "wd:Q530471", "p:P463", "ps:P463", "中国科学院院士(CAS)", True),
    ("CAE", "wdt:P463", "wd:Q689633", "p:P463", "ps:P463", "中国工程院院士(CAE)", True),
    ("US_NAE", "wdt:P463", "wd:Q1493021", "p:P463", "ps:P463", "美国国家工程院院士(NAE)", True),
    ("US_NAS", "wdt:P463", "wd:Q270794", "p:P463", "ps:P463", "美国国家科学院院士(NAS)", True),
    ("UK_FRS", "wdt:P463", "wd:Q123885", "p:P463", "ps:P463", "英国皇家学会院士(FRS)", True),
    ("UK_FREng_award", "wdt:P166", "wd:Q18342538", "p:P166", "ps:P166", "英国皇家工程院院士(FREng)", True),
    ("UK_FREng_member", "wdt:P463", "wd:Q1478095", "p:P463", "ps:P463", "英国皇家工程院院士(FREng)", True),
    ("MAE", "wdt:P463", "wd:Q337234", "p:P463", "ps:P463", "欧洲科学院院士(MAE)", True),
    ("FCAE", "wdt:P463", "wd:Q2822264", "p:P463", "ps:P463", "加拿大工程院院士(FCAE)", True),
    ("ATSE", "wdt:P463", "wd:Q4823783", "p:P463", "ps:P463", "澳大利亚技术科学与工程院院士(FTSE/ATSE)", True),
    ("FAA", "wdt:P463", "wd:Q514105", "p:P463", "ps:P463", "澳大利亚科学院院士(FAA)", True),
]

# 国际顶级奖项（图灵奖、诺贝尔奖、菲尔兹奖、女王工程奖及 CS/AI/CV 学会最高奖）
# 格式：(英文官方 Wikidata 标签, 中文规范展示名, 奖项等级 Tier)
WIKIDATA_MAJOR_AWARDS = [
    ("Turing Award", "图灵奖(Turing Award)", "T0"),
    ("Nobel Prize in Physics", "诺贝尔物理学奖", "T0"),
    ("Nobel Prize in Chemistry", "诺贝尔化学奖", "T0"),
    ("Nobel Prize in Physiology or Medicine", "诺贝尔生理学或医学奖", "T0"),
    ("Nobel Memorial Prize in Economic Sciences", "诺贝尔经济学奖", "T0"),
    ("Fields Medal", "菲尔兹奖(Fields Medal)", "T0"),
    ("Abel Prize", "阿贝尔奖(Abel Prize)", "T0"),
    ("Queen Elizabeth Prize for Engineering", "伊丽莎白女王工程奖(QEPrize)", "T0"),
    ("Kyoto Prize", "京都奖(Kyoto Prize)", "T0"),
    ("Japan Prize", "日本国际奖(Japan Prize)", "T0"),
    ("Wolf Prize", "沃尔夫奖(Wolf Prize)", "T0"),
    ("Princess of Asturias Award for Technical and Scientific Research", "阿斯图里亚斯公主科学技术奖", "T0"),
    ("ACM Prize in Computing", "ACM计算奖(小图灵奖)", "T1"),
    ("IEEE Medal of Honor", "IEEE荣誉奖章(Medal of Honor)", "T1"),
    ("IEEE John von Neumann Medal", "IEEE冯·诺依曼奖", "T1"),
    ("IEEE Richard W. Hamming Medal", "IEEE汉明奖", "T1"),
    ("ACM-AAAI Allen Newell Award", "ACM-AAAI艾伦·纽厄尔奖(Allen Newell Award)", "T1"),
    ("IJCAI Award for Research Excellence", "IJCAI卓越研究奖", "T1"),
    ("IJCAI Computers and Thought Award", "IJCAI计算机与思维奖", "T1"),
    ("Gödel Prize", "哥德尔奖(Gödel Prize)", "T1"),
    ("Knuth Prize", "高德纳奖(Knuth Prize)", "T1"),
    ("Paris Kanellakis Award", "ACM卡内拉基斯奖", "T1"),
    ("Azriel Rosenfeld Award", "IEEE PAMI Azriel Rosenfeld终身成就奖", "T1"),
    ("PAMI Distinguished Researcher Award", "IEEE PAMI杰出研究奖", "T1"),
    ("Marr Prize", "ICCV马尔奖(Marr Prize)", "T1"),
    ("IEEE Neural Networks Pioneer Award", "IEEE神经网络先驱奖", "T1"),
    ("IEEE Frank Rosenblatt Award", "IEEE罗森布拉特奖", "T1"),
    ("Royal Society Bakerian Medal", "英国皇家学会Bakerian奖章", "T1"),
    ("Milner Award and Lecture", "英国皇家学会Milner奖", "T1"),
    ("Steven A. Coons Award", "ACM SIGGRAPH Coons终身成就奖", "T1"),
    ("King-Sun Fu Prize", "IAPR傅京孙奖(King-Sun Fu Prize)", "T1"),
]

CAS_DIVISIONS = [
    ("数学物理学部", "https://casad.cas.cn/ysxx2022/ysmd/sxwl/"),
    ("化学部", "https://casad.cas.cn/ysxx2022/ysmd/hxb/"),
    ("生命科学和医学学部", "https://casad.cas.cn/ysxx2022/ysmd/smkx/"),
    ("地学部", "https://casad.cas.cn/ysxx2022/ysmd/dxb/"),
    ("信息技术科学部", "https://casad.cas.cn/ysxx2022/ysmd/xxjs/"),
    ("技术科学部", "https://casad.cas.cn/ysxx2022/ysmd/jskx/"),
]


def norm_name(s: str) -> str:
    """标准化英文/拉丁人名，去除重音符号与多余标点，统一为小写单空格。"""
    if not s:
        return ""
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.lower().strip()
    # 去掉括号内中文或备注
    s = re.sub(r"[（(].*?[）)]", " ", s)
    s = re.sub(r"[^a-z0-9\u4e00-\u9fff\s-]", " ", s)
    s = s.replace("-", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def norm_zh(s: str) -> str:
    if not s:
        return ""
    return re.sub(r"[^\u4e00-\u9fff]", "", s).strip()


def query_ieee_fellows_directory(name: str, session: Optional[requests.Session] = None) -> List[dict]:
    """
    实时查询官方 IEEE Fellows Directory（无需登录、无验证码）。
    建议传入 "LastName, FirstName" 或 "FirstName LastName"。
    """
    sess = session or requests.Session()
    q = name.strip()
    # 若为 "First Last" 形式，转换为 "Last, First" 命中率最高
    if "," not in q and " " in q:
        parts = q.split()
        if len(parts) >= 2:
            q_try = f"{parts[-1]}, {parts[0]}"
        else:
            q_try = q
    else:
        q_try = q

    results = []
    try:
        r = sess.get(IEEE_SEARCH_URL, params={"keyword": q_try}, headers=HEADERS, timeout=10)
        if r.status_code != 200:
            return []
        soup = BeautifulSoup(r.text, "html.parser")
        seen = set()
        for row in soup.select(".results_row"):
            lines = [x.strip() for x in row.get_text("\n").splitlines() if x.strip()]
            if not lines:
                continue
            full_name = lines[0]
            year_m = re.search(r"\b(19[5-9]\d|20[0-3]\d)\b", " ".join(lines[1:4]))
            region_m = re.search(r"\bR(\d{1,2})\b", " ".join(lines[1:4]))
            citation = ""
            for ln in lines:
                if ln.lower().startswith("for "):
                    citation = ln
                    break
            key = (full_name.lower(), year_m.group(1) if year_m else "")
            if key in seen:
                continue
            seen.add(key)
            # 转 "Last, First" -> "First Last"
            if "," in full_name:
                last, first = [x.strip() for x in full_name.split(",", 1)]
                display_name = f"{first} {last}".strip()
            else:
                display_name = full_name
            results.append({
                "directory_name": full_name,
                "name_en": display_name,
                "ieee_year": int(year_m.group(1)) if year_m else None,
                "ieee_region": f"R{region_m.group(1)}" if region_m else "",
                "citation": citation,
                "source_url": r.url,
            })
    except Exception as e:
        print(f"  [WARN] IEEE Directory query failed for {name}: {e}", file=sys.stderr)
    return results


def fetch_wikidata_category(
    key: str,
    prop_direct: str,
    qid: str,
    stmt_prop: str,
    stmt_val: str,
    refresh: bool = False,
) -> List[dict]:
    """按类别从 Wikidata SPARQL 拉取当代学者列表，并缓存到 data/cache_roster/。"""
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_file = CACHE_DIR / f"wd_{key}.json"
    if cache_file.exists() and not refresh:
        return json.loads(cache_file.read_text(encoding="utf-8"))

    if key == "US_NAS":
        # US_NAS 历史规模大，省略多重 OPTIONAL label 聚合以在 10 秒内稳定返回全部在世院士
        sparql = f"""
        SELECT ?person
               (SAMPLE(?enName) AS ?name_en)
               (SAMPLE(?zhName) AS ?name_zh)
               (SAMPLE(?empLabel) AS ?affiliations)
               (SAMPLE(?oa) AS ?openalex_id)
        WHERE {{
          ?person {prop_direct} {qid} .
          FILTER NOT EXISTS {{ ?person wdt:P570 ?dod }}
          ?person rdfs:label ?enName . FILTER(LANG(?enName) = "en")
          OPTIONAL {{ ?person rdfs:label ?zhName . FILTER(LANG(?zhName) = "zh") }}
          OPTIONAL {{ ?person wdt:P108 ?emp . ?emp rdfs:label ?empLabel . FILTER(LANG(?empLabel) = "en") }}
          OPTIONAL {{ ?person wdt:P10283 ?oa . }}
        }}
        GROUP BY ?person
        """
    else:
        sparql = f"""
        SELECT ?person
               (SAMPLE(?enName) AS ?name_en)
               (SAMPLE(?zhName) AS ?name_zh)
               (GROUP_CONCAT(DISTINCT ?empLabel; SEPARATOR=" ; ") AS ?affiliations)
               (SAMPLE(?countryLabel) AS ?country)
               (SAMPLE(?oa) AS ?openalex_id)
               (SAMPLE(?orcidVal) AS ?orcid)
               (MIN(YEAR(?pt)) AS ?year)
        WHERE {{
          ?person {prop_direct} {qid} .
          FILTER NOT EXISTS {{ ?person wdt:P570 ?dod . FILTER(YEAR(?dod) < 2010) }}
          OPTIONAL {{ ?person rdfs:label ?enName . FILTER(LANG(?enName) = "en") }}
          OPTIONAL {{ ?person rdfs:label ?zhName . FILTER(LANG(?zhName) = "zh" || LANG(?zhName) = "zh-hans" || LANG(?zhName) = "zh-cn") }}
          OPTIONAL {{
            ?person wdt:P108 ?emp .
            ?emp rdfs:label ?empLabel .
            FILTER(LANG(?empLabel) = "en")
          }}
          OPTIONAL {{
            ?person wdt:P27 ?cty .
            ?cty rdfs:label ?countryLabel .
            FILTER(LANG(?countryLabel) = "en")
          }}
          OPTIONAL {{ ?person wdt:P10283 ?oa . }}
          OPTIONAL {{ ?person wdt:P496 ?orcidVal . }}
          OPTIONAL {{
            ?person {stmt_prop} ?st .
            ?st {stmt_val} {qid} .
            OPTIONAL {{ ?st pq:P585 ?pt . }}
            OPTIONAL {{ ?st pq:P580 ?pt . }}
          }}
        }}
        GROUP BY ?person
        """

    for attempt in range(4):
        try:
            r = requests.get(
                WIKIDATA_SPARQL,
                params={"query": sparql, "format": "json"},
                headers=HEADERS,
                timeout=90,
            )
            if r.status_code == 200:
                bindings = r.json().get("results", {}).get("bindings", [])
                rows = []
                for b in bindings:
                    def gv(k):
                        return b[k]["value"].strip() if k in b and b[k].get("value") else ""
                    rows.append({
                        "qid": gv("person").split("/")[-1],
                        "name_en": gv("name_en"),
                        "name_zh": gv("name_zh"),
                        "affiliations": gv("affiliations"),
                        "country": gv("country"),
                        "openalex_id": gv("openalex_id"),
                        "orcid": gv("orcid"),
                        "year": int(gv("year")) if gv("year").isdigit() else None,
                    })
                cache_file.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
                time.sleep(2.0)
                return rows
            elif r.status_code in (429, 502, 503, 504):
                wait = 4 * (attempt + 1)
                print(f"  [WAIT] Wikidata {key} HTTP {r.status_code}, retrying in {wait}s...")
                time.sleep(wait)
            else:
                print(f"  [WARN] Wikidata {key} HTTP {r.status_code}: {r.text[:160]}")
                return []
        except Exception as e:
            wait = 4 * (attempt + 1)
            print(f"  [WARN] Wikidata {key} attempt {attempt+1} failed ({e}), retrying in {wait}s...")
            time.sleep(wait)
    return []


def fetch_official_cas(refresh: bool = False) -> List[dict]:
    """从中国科学院学部官网拉取 6 大学部全体在世院士及外籍院士名单。"""
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_file = CACHE_DIR / "official_cas.json"
    if cache_file.exists() and not refresh:
        return json.loads(cache_file.read_text(encoding="utf-8"))

    rows = []
    seen = set()
    # 1. 六大学部国内院士
    for div_name, url in CAS_DIVISIONS:
        try:
            r = requests.get(url, headers=HEADERS, timeout=25)
            r.encoding = "utf-8"
            soup = BeautifulSoup(r.text, "html.parser")
            for a in soup.select("a[href]"):
                href = a.get("href", "")
                name = a.get_text(strip=True)
                if "t20" not in href or "ysmd" not in href and "ysjj" not in href and "/20" not in href:
                    continue
                if not re.fullmatch(r"[\u4e00-\u9fff·]{2,5}", name):
                    continue
                if name in ("学部简介", "学部概况", "院士大会", "学术活动"):
                    continue
                full_url = href if href.startswith("http") else ("https:" + href if href.startswith("//") else "https://casad.cas.cn" + href)
                key = (name, "CAS")
                if key in seen:
                    continue
                seen.add(key)
                rows.append({
                    "name_zh": name,
                    "name_en": "",
                    "title": f"中国科学院院士({div_name})",
                    "country": "China",
                    "profile_url": full_url,
                    "source": "CAS官网(casad.cas.cn)",
                })
        except Exception as e:
            print(f"  [WARN] CAS {div_name} failed: {e}")
        time.sleep(0.4)

    # 2. 中国科学院外籍院士
    try:
        r = requests.get("https://casad.cas.cn/ysxx2022/wjys/", headers=HEADERS, timeout=25)
        r.encoding = "utf-8"
        soup = BeautifulSoup(r.text, "html.parser")
        for a in soup.select("a[href]"):
            href = a.get("href", "")
            text = a.get_text(" ", strip=True)
            if "t20" not in href or not text or len(text) < 2 or len(text) > 80:
                continue
            if any(x in text for x in ("院士名单", "简介", "概况", "大会", "工作", "章程", "咨询", "新闻")):
                continue
            full_url = href if href.startswith("http") else ("https:" + href if href.startswith("//") else "https://casad.cas.cn" + href)
            # 外籍院士通常写作 "中文名（English Name）" 或纯中文/英文
            m_en = re.search(r"[（(]([A-Za-z][A-Za-z\s.\-']+)[）)]", text)
            name_en = m_en.group(1).strip() if m_en else (text if re.search(r"[A-Za-z]", text) and not re.search(r"[\u4e00-\u9fff]", text) else "")
            name_zh = re.sub(r"[（(].*?[）)]", "", text).strip() if re.search(r"[\u4e00-\u9fff]", text) else ""
            key = (name_zh or name_en.lower(), "CAS_Foreign")
            if key in seen:
                continue
            seen.add(key)
            rows.append({
                "name_zh": name_zh,
                "name_en": name_en,
                "title": "中国科学院外籍院士(CAS Foreign)",
                "country": "",
                "profile_url": full_url,
                "source": "CAS外籍院士官网(casad.cas.cn)",
            })
    except Exception as e:
        print(f"  [WARN] CAS foreign failed: {e}")

    cache_file.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    return rows


def fetch_official_cae(refresh: bool = False) -> List[dict]:
    """从中国工程院官网拉取全体院士名单。"""
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_file = CACHE_DIR / "official_cae.json"
    if cache_file.exists() and not refresh:
        return json.loads(cache_file.read_text(encoding="utf-8"))

    rows = []
    seen = set()
    try:
        r = requests.get("https://www.cae.cn/cae/html/main/col48/column_48_1.html", headers=BROWSER_HEADERS, timeout=25)
        r.encoding = "utf-8"
        soup = BeautifulSoup(r.text, "html.parser")
        for a in soup.select("li.name_list a, .name_list a"):
            name = a.get_text(strip=True)
            href = a.get("href", "")
            if not re.fullmatch(r"[\u4e00-\u9fff·]{2,5}", name):
                continue
            full_url = href if href.startswith("http") else "https://www.cae.cn" + href
            key = (name, full_url)
            if key in seen:
                continue
            seen.add(key)
            rows.append({
                "name_zh": name,
                "name_en": "",
                "title": "中国工程院院士(CAE)",
                "country": "China",
                "profile_url": full_url,
                "source": "CAE官网(cae.cn)",
            })
    except Exception as e:
        print(f"  [WARN] CAE official list failed: {e}")

    cache_file.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    return rows


def fetch_wikidata_major_awards(refresh: bool = False) -> List[dict]:
    """从 Wikidata SPARQL 分批拉取 31 项国际顶级奖项的当代获奖者（过滤 2000 年前已故历史人物），缓存至 wd_major_awards.json。"""
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_file = CACHE_DIR / "wd_major_awards.json"
    if cache_file.exists() and not refresh:
        return json.loads(cache_file.read_text(encoding="utf-8"))

    label_to_zh = {en: zh for en, zh, _ in WIKIDATA_MAJOR_AWARDS}
    all_rows = []
    # 分两批查询以防 SPARQL 超时（诺贝尔/沃尔夫/京都体量较大放第二批）
    batches = [WIKIDATA_MAJOR_AWARDS[:12], WIKIDATA_MAJOR_AWARDS[12:]]
    for bi, batch in enumerate(batches, 1):
        vals = "\n            ".join(f'"{en}"@en' for en, _, _ in batch)
        sparql = f"""
        SELECT ?person ?prizeTitle
               (SAMPLE(?enName) AS ?name_en)
               (SAMPLE(?zhName) AS ?name_zh)
               (SAMPLE(?empLabel) AS ?affiliations)
               (SAMPLE(?countryLabel) AS ?country)
               (SAMPLE(?oa) AS ?openalex_id)
               (MIN(YEAR(?pt)) AS ?year)
        WHERE {{
          VALUES ?prizeTitle {{
            {vals}
          }}
          ?prize rdfs:label ?prizeTitle .
          ?person wdt:P166 ?prize .
          FILTER NOT EXISTS {{ ?person wdt:P570 ?dod . FILTER(YEAR(?dod) < 2000) }}
          ?person rdfs:label ?enName . FILTER(LANG(?enName) = "en")
          OPTIONAL {{ ?person rdfs:label ?zhName . FILTER(LANG(?zhName) = "zh" || LANG(?zhName) = "zh-hans" || LANG(?zhName) = "zh-cn") }}
          OPTIONAL {{ ?person wdt:P108 ?emp . ?emp rdfs:label ?empLabel . FILTER(LANG(?empLabel) = "en") }}
          OPTIONAL {{ ?person wdt:P27 ?cty . ?cty rdfs:label ?countryLabel . FILTER(LANG(?countryLabel) = "en") }}
          OPTIONAL {{ ?person wdt:P10283 ?oa . }}
          OPTIONAL {{
            ?person p:P166 ?st .
            ?st ps:P166 ?prize .
            OPTIONAL {{ ?st pq:P585 ?pt . }}
          }}
        }}
        GROUP BY ?person ?prizeTitle
        """
        for attempt in range(4):
            try:
                r = requests.post(
                    WIKIDATA_SPARQL,
                    data={"query": sparql},
                    headers={**HEADERS, "Accept": "application/sparql-results+json"},
                    timeout=90,
                )
                if r.status_code == 200:
                    for b in r.json().get("results", {}).get("bindings", []):
                        def gv(k):
                            return b[k]["value"].strip() if k in b and b[k].get("value") else ""
                        en_award = gv("prizeTitle")
                        all_rows.append({
                            "qid": gv("person").split("/")[-1],
                            "award_en": en_award,
                            "award_zh": label_to_zh.get(en_award, en_award),
                            "name_en": gv("name_en"),
                            "name_zh": gv("name_zh"),
                            "affiliations": gv("affiliations"),
                            "country": gv("country"),
                            "openalex_id": gv("openalex_id"),
                            "year": int(gv("year")) if gv("year").isdigit() else None,
                        })
                    break
                time.sleep(2.5 * (attempt + 1))
            except Exception as e:
                print(f"  [WARN] Major awards batch {bi} attempt {attempt+1} failed: {e}", file=sys.stderr)
                time.sleep(3 * (attempt + 1))
        time.sleep(1.0)

    cache_file.write_text(json.dumps(all_rows, ensure_ascii=False, indent=2), encoding="utf-8")
    return all_rows


def _clean_legacy_en_name(raw: str) -> str:
    """清洗 legacy 名单中的 Dr./Prof. 前缀、全大写与 Last, First 格式。"""
    s = re.sub(r"\s+", " ", (raw or "").replace("\xa0", " ")).strip()
    s = re.sub(r"^(?:Dr\.?|Prof\.?|Professor|Mr\.?|Ms\.?|Mrs\.?)\s+", "", s, flags=re.I).strip()
    s = re.sub(r"\(female\)", "", s, flags=re.I).strip()
    if "," in s and len(s.split(",")) == 2:
        last, first = [x.strip() for x in s.split(",", 1)]
        if last and first:
            s = f"{first} {last}"
    if s.isupper():
        s = " ".join(w.capitalize() if len(w) > 2 else w for w in s.split())
    return s


def _extract_region_code(region_str: str) -> str:
    m = re.search(r"\b(R\d{1,2})\b", region_str or "")
    return m.group(1) if m else ""


def merge_rosters(refresh: bool = False) -> Tuple[List[dict], dict]:
    """合并 Wikidata + CAS官网 + CAE官网 + 本地 IEEE/ACM/CAE 历史全量名录 + curated_overrides.json。"""
    overrides = json.loads(OVERRIDES_PATH.read_text(encoding="utf-8"))
    denylist = {norm_name(k): v for k, v in overrides.get("non_fellow_denylist", {}).items()}
    common_homonyms = {norm_name(x) for x in overrides.get("common_homonym_names", [])}

    # 按实体聚合：优先使用 Wikidata QID，其次中文名/规范英文名合并
    entities: Dict[str, dict] = {}
    zh_to_eid: Dict[str, str] = {}
    en_to_eid: Dict[str, str] = {}

    def get_or_create(eid: str, name_en: str = "", name_zh: str = "") -> dict:
        if eid not in entities:
            entities[eid] = {
                "id": eid,
                "qid": eid if eid.startswith("Q") else "",
                "name_en": name_en,
                "name_zh": name_zh,
                "aliases": [],
                "is_academician": False,
                "academician_titles": [],
                "is_ieee_fellow": False,
                "ieee_year": None,
                "ieee_region": "",
                "ieee_citation": "",
                "is_acm_fellow": False,
                "acm_year": None,
                "is_major_awardee": False,
                "major_awards": [],
                "affiliation": "",
                "country": "",
                "openalex_id": "",
                "orcid": "",
                "profile_url": "",
                "sources": [],
                "curated": False,
            }
        rec = entities[eid]
        if name_en and not rec["name_en"]:
            rec["name_en"] = name_en
        if name_zh and not rec["name_zh"]:
            rec["name_zh"] = name_zh
        return rec

    # 1. 拉取 Wikidata 13 个查询
    print("[1/4] Fetching Wikidata SPARQL authoritative rosters...")
    for key, p_dir, qid, s_prop, s_val, label_zh, is_acad in WIKIDATA_SOURCES:
        rows = fetch_wikidata_category(key, p_dir, qid, s_prop, s_val, refresh=refresh)
        print(f"  - {key:16s}: {len(rows):5d} records")
        for r in rows:
            eid = r["qid"]
            if not eid:
                continue
            ne = r["name_en"]
            nz = r["name_zh"]
            # 过滤掉极少数非英文标签为纯 QID 的噪声条目
            if re.fullmatch(r"Q\d+", ne):
                ne = ""
            if not ne and not nz:
                continue
            rec = get_or_create(eid, ne, nz)
            if is_acad:
                rec["is_academician"] = True
                t_str = f"{label_zh}" if not r["year"] else f"{label_zh}({r['year']})"
                # 避免同院重复
                if not any(label_zh in x for x in rec["academician_titles"]):
                    rec["academician_titles"].append(t_str)
            elif key == "IEEE_Fellow":
                rec["is_ieee_fellow"] = True
                if r["year"] and (not rec["ieee_year"] or r["year"] < rec["ieee_year"]):
                    rec["ieee_year"] = r["year"]
            elif key == "ACM_Fellow":
                rec["is_acm_fellow"] = True
                if r["year"] and (not rec["acm_year"] or r["year"] < rec["acm_year"]):
                    rec["acm_year"] = r["year"]
            if r["affiliations"] and len(r["affiliations"]) > len(rec["affiliation"]):
                # 截断过长的历史兼职链，保留前 4 个单位
                affs = [a.strip() for a in r["affiliations"].split(" ; ") if a.strip()]
                rec["affiliation"] = " ; ".join(affs[:4])
            if r["country"] and not rec["country"]:
                rec["country"] = r["country"]
            if r["openalex_id"] and not rec["openalex_id"]:
                rec["openalex_id"] = r["openalex_id"]
            if r["orcid"] and not rec["orcid"]:
                rec["orcid"] = r["orcid"]
            if "Wikidata" not in rec["sources"]:
                rec["sources"].append("Wikidata")
            if nz:
                zh_to_eid.setdefault(norm_zh(nz), eid)
            if ne:
                en_to_eid.setdefault(norm_name(ne), eid)
        if refresh:
            time.sleep(2.2)

    # 1.5 合并国际顶级奖项（图灵奖、诺贝尔奖、菲尔兹奖、女王工程奖、纽厄尔奖、马尔奖等 31 项）
    print("[1.5/4] Fetching Wikidata international major awards (31 top prizes)...")
    award_rows = fetch_wikidata_major_awards(refresh=refresh)
    print(f"  - Major awards   : {len(award_rows):5d} award-laureate pairs")
    for r in award_rows:
        eid = r["qid"]
        if not eid:
            continue
        ne = r["name_en"]
        nz = r["name_zh"]
        if re.fullmatch(r"Q\d+", ne):
            ne = ""
        if not ne and not nz:
            continue
        rec = get_or_create(eid, ne, nz)
        rec["is_major_awardee"] = True
        aw_base = r["award_zh"]
        aw_str = f"{aw_base}({r['year']})" if r["year"] else aw_base
        if not any(aw_base in x for x in rec["major_awards"]):
            rec["major_awards"].append(aw_str)
        if r["affiliations"] and not rec["affiliation"]:
            rec["affiliation"] = r["affiliations"]
        if r["country"] and not rec["country"]:
            rec["country"] = r["country"]
        if r["openalex_id"] and not rec["openalex_id"]:
            rec["openalex_id"] = r["openalex_id"]
        if "Wikidata(顶级奖项)" not in rec["sources"]:
            rec["sources"].append("Wikidata(顶级奖项)")
        if nz:
            zh_to_eid.setdefault(norm_zh(nz), eid)
        if ne:
            en_to_eid.setdefault(norm_name(ne), eid)

    # 2. 合并中科院官网 CAS
    print("[2/4] Fetching official CAS (casad.cas.cn) roster...")
    cas_rows = fetch_official_cas(refresh=refresh)
    print(f"  - CAS official: {len(cas_rows)} records")
    for r in cas_rows:
        nz_k = norm_zh(r["name_zh"])
        ne_k = norm_name(r["name_en"])
        eid = (zh_to_eid.get(nz_k) if nz_k else None) or (en_to_eid.get(ne_k) if ne_k else None)
        if not eid:
            eid = f"CAS_{nz_k or ne_k}"
        rec = get_or_create(eid, r["name_en"], r["name_zh"])
        rec["is_academician"] = True
        # 用含学部的官方 CAS 头衔替代泛化 CAS 头衔
        if not any("中国科学院" in t for t in rec["academician_titles"]):
            rec["academician_titles"].append(r["title"])
        elif "外籍" not in r["title"]:
            rec["academician_titles"] = [
                r["title"] if t.startswith("中国科学院院士(CAS)") else t
                for t in rec["academician_titles"]
            ]
        if r["country"] and not rec["country"]:
            rec["country"] = r["country"]
        if r["profile_url"] and not rec["profile_url"]:
            rec["profile_url"] = r["profile_url"]
        if r["source"] not in rec["sources"]:
            rec["sources"].append(r["source"])
        if nz_k:
            zh_to_eid.setdefault(nz_k, eid)
        if ne_k:
            en_to_eid.setdefault(ne_k, eid)

    # 3. 合并中国工程院官网 CAE
    print("[3/4] Fetching official CAE (cae.cn) roster...")
    cae_rows = fetch_official_cae(refresh=refresh)
    print(f"  - CAE official: {len(cae_rows)} records")
    for r in cae_rows:
        nz_k = norm_zh(r["name_zh"])
        eid = zh_to_eid.get(nz_k) if nz_k else None
        if not eid:
            eid = f"CAE_{nz_k}"
        rec = get_or_create(eid, "", r["name_zh"])
        rec["is_academician"] = True
        if not any("中国工程院" in t for t in rec["academician_titles"]):
            rec["academician_titles"].append(r["title"])
        if not rec["country"]:
            rec["country"] = "China"
        if r["profile_url"] and not rec["profile_url"]:
            rec["profile_url"] = r["profile_url"]
        if r["source"] not in rec["sources"]:
            rec["sources"].append(r["source"])
        if nz_k:
            zh_to_eid.setdefault(nz_k, eid)

    # 3.5 合并本地历史全量名录（data/legacy_rosters：IEEE 7,523 / ACM 1,512 / CAE 英文名录）
    print("[3.5/4] Merging local legacy IEEE/ACM/CAE rosters (with homonym isolation)...")
    ieee_legacy = LEGACY_DIR / "ieee-fellows.json"
    if ieee_legacy.exists():
        raw_ieee = json.loads(ieee_legacy.read_text(encoding="utf-8"))
        added_ieee = merged_ieee = 0
        for idx_i, item in enumerate(raw_ieee):
            cname = _clean_legacy_en_name(item.get("name", ""))
            nk = norm_name(cname)
            if not nk or nk in denylist:
                continue
            yr = item.get("year") if isinstance(item.get("year"), int) else None
            reg = _extract_region_code(item.get("region", ""))
            cit = re.sub(r"\s+", " ", str(item.get("citation") or "").replace("\xa0", " ")).strip()
            existing_eid = en_to_eid.get(nk)
            # 仅当已有实体本身也是 IEEE Fellow（或非高频重名且非纯国内无IEEE院士）时合并，防异人串并
            can_merge = False
            if existing_eid:
                ex = entities[existing_eid]
                if ex["is_ieee_fellow"]:
                    can_merge = True
                elif nk not in common_homonyms and not ex["is_academician"]:
                    can_merge = True
            if can_merge:
                rec = entities[existing_eid]
                merged_ieee += 1
            else:
                eid = f"IEEE_LEG_{idx_i}_{nk.replace(' ', '_')[:24]}"
                rec = get_or_create(eid, cname, "")
                if nk not in en_to_eid:
                    en_to_eid[nk] = eid
                added_ieee += 1
            rec["is_ieee_fellow"] = True
            if yr and (not rec["ieee_year"] or yr < rec["ieee_year"]):
                rec["ieee_year"] = yr
            if reg and not rec["ieee_region"]:
                rec["ieee_region"] = reg
            if cit and not rec["ieee_citation"]:
                rec["ieee_citation"] = cit
            if "IEEE官方名录(1964-2024)" not in rec["sources"]:
                rec["sources"].append("IEEE官方名录(1964-2024)")
        print(f"  - IEEE legacy (1964-2024): merged={merged_ieee}, newly_added={added_ieee}")

    acm_legacy = LEGACY_DIR / "acm-fellow.json"
    if acm_legacy.exists():
        raw_acm = json.loads(acm_legacy.read_text(encoding="utf-8"))
        added_acm = merged_acm = 0
        for idx_a, item in enumerate(raw_acm):
            cname = _clean_legacy_en_name(item.get("name", ""))
            nk = norm_name(cname)
            if not nk or nk in denylist:
                continue
            yr_raw = str(item.get("year") or "").strip()
            yr = int(yr_raw) if yr_raw.isdigit() else None
            existing_eid = en_to_eid.get(nk)
            can_merge = False
            if existing_eid:
                ex = entities[existing_eid]
                if ex["is_acm_fellow"] or (nk not in common_homonyms and not ex["is_academician"]):
                    can_merge = True
            if can_merge:
                rec = entities[existing_eid]
                merged_acm += 1
            else:
                eid = f"ACM_LEG_{idx_a}_{nk.replace(' ', '_')[:24]}"
                rec = get_or_create(eid, cname, "")
                if nk not in en_to_eid:
                    en_to_eid[nk] = eid
                added_acm += 1
            rec["is_acm_fellow"] = True
            if yr and (not rec["acm_year"] or yr < rec["acm_year"]):
                rec["acm_year"] = yr
            if "ACM官方名录(1994-2023)" not in rec["sources"]:
                rec["sources"].append("ACM官方名录(1994-2023)")
        print(f"  - ACM legacy (1994-2023): merged={merged_acm}, newly_added={added_acm}")

    cae_txt_path = LEGACY_DIR / "中国工程院院士名单.txt"
    if cae_txt_path.exists():
        cur_div = ""
        added_cae_en = merged_cae_en = 0
        for idx_c, raw_ln in enumerate(cae_txt_path.read_text(encoding="utf-8", errors="ignore").splitlines()):
            ln = raw_ln.strip()
            if not ln:
                continue
            if "Division" in ln:
                cur_div = re.sub(r"\(\d+\)$", "", ln).strip()
                continue
            cname = _clean_legacy_en_name(ln)
            parts = cname.split()
            if len(parts) < 2:
                continue
            # 该文件采用中文姓在前拼写（如 Pan Yunhe），同时生成名在前标准英文名（Yunhe Pan）
            rev_name = f"{' '.join(parts[1:])} {parts[0]}"
            nk_orig = norm_name(cname)
            nk_rev = norm_name(rev_name)
            existing_eid = None
            for cand_k in (nk_rev, nk_orig):
                if cand_k in en_to_eid and any("中国工程院" in t for t in entities[en_to_eid[cand_k]]["academician_titles"]):
                    existing_eid = en_to_eid[cand_k]
                    break
            if existing_eid:
                rec = entities[existing_eid]
                for al in (cname, rev_name):
                    if al != rec["name_en"] and al not in rec["aliases"]:
                        rec["aliases"].append(al)
                merged_cae_en += 1
            else:
                eid = f"CAE_EN_{idx_c}_{nk_rev.replace(' ', '_')[:24]}"
                rec = get_or_create(eid, rev_name, "")
                rec["aliases"].append(cname)
                rec["is_academician"] = True
                div_tag = f"中国工程院院士(CAE - {cur_div})" if cur_div else "中国工程院院士(CAE)"
                rec["academician_titles"].append(div_tag)
                rec["country"] = "China"
                rec["sources"].append("CAE英文名录")
                added_cae_en += 1
        print(f"  - CAE English roster: merged={merged_cae_en}, newly_added={added_cae_en}")

    # 4. 叠加人工官网核实层 curated_overrides.json（最高权威优先级）
    print("[4/4] Applying curated 2024–2027 official overrides & corrections...")
    curated_list = overrides.get("verified_additions", [])
    for c in curated_list:
        ne_k = norm_name(c["name_en"])
        nz_k = norm_zh(c.get("name_zh", ""))
        alias_keys = [norm_name(al) for al in c.get("aliases", []) if norm_name(al)]
        eid = en_to_eid.get(ne_k) or (zh_to_eid.get(nz_k) if nz_k else None)
        if not eid:
            for ak in alias_keys:
                if ak in en_to_eid:
                    eid = en_to_eid[ak]
                    break
        if not eid:
            eid = f"CUR_{ne_k.replace(' ', '_')}"
        rec = get_or_create(eid, c["name_en"], c.get("name_zh", ""))
        # 人工核实层权威覆盖
        rec["name_en"] = c["name_en"]
        if c.get("name_zh"):
            rec["name_zh"] = c["name_zh"]
        for al in c.get("aliases", []):
            if al not in rec["aliases"]:
                rec["aliases"].append(al)
        rec["is_academician"] = bool(c.get("is_academician"))
        if c.get("academician_titles"):
            rec["academician_titles"] = list(c["academician_titles"])
        rec["is_ieee_fellow"] = bool(c.get("is_ieee_fellow"))
        rec["ieee_year"] = c.get("ieee_year") or rec["ieee_year"]
        rec["is_acm_fellow"] = bool(c.get("is_acm_fellow"))
        rec["acm_year"] = c.get("acm_year") or rec["acm_year"]
        if c.get("major_awards"):
            rec["is_major_awardee"] = True
            # 人工核实层顶级奖项优先置顶并去重
            merged_aw = list(c["major_awards"])
            for old_aw in rec["major_awards"]:
                base_old = re.sub(r"\(.*?\)", "", old_aw).strip()
                if not any(base_old and base_old in x for x in merged_aw):
                    merged_aw.append(old_aw)
            rec["major_awards"] = merged_aw
        if c.get("affiliation"):
            rec["affiliation"] = c["affiliation"]
        if c.get("country"):
            rec["country"] = c["country"]
        rec["curated"] = True
        src_tag = f"人工官网核实({c.get('source', 'Official')})"
        if src_tag not in rec["sources"]:
            rec["sources"].insert(0, src_tag)
        en_to_eid[ne_k] = eid
        for ak in alias_keys:
            en_to_eid[ak] = eid
        if nz_k:
            zh_to_eid[nz_k] = eid

    # 整理最终列表并过滤明显黑名单项
    final_list = []
    for rec in entities.values():
        # 黑名单防护：禁止将已证伪非 Fellow 误标为 IEEE/ACM Fellow（但保留经核实的顶级奖项/院士头衔）
        rec["norm_en"] = norm_name(rec["name_en"])
        rec["norm_zh"] = norm_zh(rec["name_zh"])
        if rec["norm_en"] in denylist and not rec["curated"]:
            rec["is_ieee_fellow"] = False
            rec["is_acm_fellow"] = False
        # 拼接完整可读头衔字符串（国际顶级奖项 -> 院士 -> IEEE/ACM Fellow）
        titles = []
        if rec["major_awards"]:
            titles.extend(rec["major_awards"])
        if rec["academician_titles"]:
            titles.extend(rec["academician_titles"])
        if rec["is_ieee_fellow"]:
            titles.append(f"IEEE Fellow({rec['ieee_year']})" if rec["ieee_year"] else "IEEE Fellow")
        if rec["is_acm_fellow"]:
            titles.append(f"ACM Fellow({rec['acm_year']})" if rec["acm_year"] else "ACM Fellow")
        if not titles:
            continue
        rec["full_titles"] = "；".join(titles)
        final_list.append(rec)

    # 排序：人工核实优先 -> 顶级奖项得主 -> 院士+双Fellow -> Fellow -> 院士 -> 英文名/中文名
    def sort_key(r):
        if r["curated"]:
            tier = 0 if r["is_major_awardee"] else 1
        elif r["is_major_awardee"]:
            tier = 2
        elif r["is_academician"] and (r["is_ieee_fellow"] or r["is_acm_fellow"]):
            tier = 3
        elif r["is_ieee_fellow"] or r["is_acm_fellow"]:
            tier = 4
        else:
            tier = 5
        return (tier, r["name_en"].lower() or "zzz", r["name_zh"])

    final_list.sort(key=sort_key)
    return final_list, overrides


def export_roster_outputs(roster: List[dict], overrides: dict):
    """输出 JSON、Excel（5 张工作表）与 CSV。"""
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    # 1. JSON 索引库
    stats = {
        "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "total_scholars": len(roster),
        "curated_verified": sum(1 for r in roster if r["curated"]),
        "ieee_fellows": sum(1 for r in roster if r["is_ieee_fellow"]),
        "acm_fellows": sum(1 for r in roster if r["is_acm_fellow"]),
        "dual_ieee_acm": sum(1 for r in roster if r["is_ieee_fellow"] and r["is_acm_fellow"]),
        "academicians_total": sum(1 for r in roster if r["is_academician"]),
        "major_awardees_total": sum(1 for r in roster if r["is_major_awardee"]),
        "t0_top_prize_laureates": sum(1 for r in roster if any(k in "；".join(r["major_awards"]) for k in ("图灵奖", "诺贝尔", "菲尔兹奖", "阿贝尔奖", "伊丽莎白女王工程奖", "京都奖", "日本国际奖", "沃尔夫奖"))),
        "cas_academicians": sum(1 for r in roster if any("中国科学院" in t for t in r["academician_titles"])),
        "cae_academicians": sum(1 for r in roster if any("中国工程院" in t for t in r["academician_titles"])),
        "with_affiliation": sum(1 for r in roster if r["affiliation"]),
        "with_openalex_id": sum(1 for r in roster if r["openalex_id"]),
    }

    payload = {
        "meta": stats,
        "non_fellow_denylist": overrides.get("non_fellow_denylist", {}),
        "common_homonym_names": overrides.get("common_homonym_names", []),
        "scholars": roster,
    }
    ROSTER_JSON.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

    # 2. CSV 全库
    csv_cols = [
        "英文名", "中文名", "别名", "是否国际顶级奖项", "国际顶级奖项",
        "是否院士", "院士头衔",
        "是否IEEE Fellow", "IEEE年份", "是否ACM Fellow", "ACM年份",
        "完整头衔", "现工作单位", "国家/地区", "OpenAlex ID", "Wikidata/官网链接", "数据来源", "核实层级",
    ]
    with open(ROSTER_CSV, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(csv_cols)
        for r in roster:
            link = r["profile_url"] or (f"https://www.wikidata.org/wiki/{r['qid']}" if r["qid"] else "")
            w.writerow([
                r["name_en"], r["name_zh"], "; ".join(r["aliases"]),
                "是" if r["is_major_awardee"] else "否",
                "；".join(r["major_awards"]),
                "是" if r["is_academician"] else "否",
                "；".join(r["academician_titles"]),
                "是" if r["is_ieee_fellow"] else "否", r["ieee_year"] or "",
                "是" if r["is_acm_fellow"] else "否", r["acm_year"] or "",
                r["full_titles"], r["affiliation"], r["country"],
                r["openalex_id"], link, " | ".join(r["sources"]),
                "人工官网核实" if r["curated"] else "权威库自动汇总",
            ])

    # 3. Excel 格式化工作簿
    wb = openpyxl.Workbook()
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(name="Microsoft YaHei", size=10.5, bold=True, color="FFFFFF")
    body_font = Font(name="Microsoft YaHei", size=10)
    bold_font = Font(name="Microsoft YaHei", size=10, bold=True)

    def style_sheet(ws, widths: List[int]):
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 24
        for idx, w in enumerate(widths, 1):
            col_letter = openpyxl.utils.get_column_letter(idx)
            ws.column_dimensions[col_letter].width = w

    # Sheet 1: 汇总统计
    ws_sum = wb.active
    ws_sum.title = "汇总统计"
    ws_sum.append(["统计项", "数量", "口径与数据源说明"])
    summary_rows = [
        ("去重高层次学者总数", stats["total_scholars"], "Wikidata(2010年后在世/当代) + 31项国际顶级奖项 + CAS/CAE官网 + IEEE/ACM历史全量 + 2024–2027人工官网核实"),
        ("其中：国际顶级奖项得主总数", stats["major_awardees_total"], "覆盖图灵奖、诺贝尔奖、菲尔兹奖、女王工程奖、ACM计算奖、IEEE荣誉奖章/冯·诺依曼奖、纽厄尔奖、IJCAI卓越奖、马尔奖、PAMI杰出研究奖等31项大奖+人工核实"),
        ("  - 其中 T0 最高综合大奖（图灵/诺奖/菲尔兹/女王工程奖等）", stats["t0_top_prize_laureates"], "全球最高综合科学/工程大奖当代得主"),
        ("其中：人工官网逐一核实（CS/AI/CV核心）", stats["curated_verified"], "含 IEEE Fellow Class of 2026/2027、ACM 2025、CAS/CAE 2025 及国际顶级奖项核实"),
        ("IEEE Fellow 总数（本地库）", stats["ieee_fellows"], "Wikidata + 人工核实；另运行时可自动实时反查官方 IEEE Fellows Directory (~8,230人)"),
        ("ACM Fellow 总数（本地库）", stats["acm_fellows"], "Wikidata (几乎全量覆盖) + 2024–2025 人工增补"),
        ("IEEE & ACM 双 Fellow", stats["dual_ieee_acm"], "同时拥有 IEEE Fellow 与 ACM Fellow 头衔"),
        ("中外院士总数", stats["academicians_total"], "CAS、CAE、US NAS、US NAE、UK FRS、UK FREng、MAE、FCAE、ATSE、FAA 等"),
        ("  - 中国科学院院士(含外籍)", stats["cas_academicians"], "casad.cas.cn 6大学部 + 外籍院士 + Wikidata 合并"),
        ("  - 中国工程院院士(含外籍)", stats["cae_academicians"], "cae.cn 全体院士 + Wikidata + 2025外籍增选合并"),
        ("已附带现工作单位", stats["with_affiliation"], "优先人工核实单位，其次 Wikidata P108 现雇主；运行时再按 OpenAlex 最新论文单位二次校验"),
        ("已关联 OpenAlex Author ID", stats["with_openalex_id"], "用于引用匹配时精准消歧同名作者"),
        ("非 Fellow 防误报黑名单", len(overrides.get("non_fellow_denylist", {})), "经官网证伪的非 IEEE/ACM Fellow 学者（防止历史误报复发）"),
    ]
    for row in summary_rows:
        ws_sum.append(list(row))
    style_sheet(ws_sum, [36, 14, 78])
    for r in ws_sum.iter_rows(min_row=2):
        for c in r:
            c.font = bold_font if c.column == 2 else body_font

    # Sheet 2: 核心核实更新(2024-2027)
    ws_cur = wb.create_sheet("核心核实名单(CS_AI)")
    cur_hdr = ["英文名", "中文名", "别名", "国际顶级奖项", "完整头衔", "现工作单位", "国家/地区", "核实来源"]
    ws_cur.append(cur_hdr)
    for r in roster:
        if r["curated"]:
            ws_cur.append([
                r["name_en"], r["name_zh"], "; ".join(r["aliases"]),
                "；".join(r["major_awards"]),
                r["full_titles"], r["affiliation"], r["country"], " | ".join(r["sources"]),
            ])
    style_sheet(ws_cur, [22, 12, 20, 42, 48, 38, 16, 36])

    # Sheet 3: 国际顶级奖项名录（新增：图灵奖/诺奖/菲尔兹/女王工程奖/纽厄尔奖/马尔奖等31项）
    ws_aw = wb.create_sheet("国际顶级奖项名录")
    aw_hdr = ["英文名", "中文名", "国际顶级奖项", "兼任院士头衔", "兼任IEEE/ACM Fellow", "现工作单位", "国家/地区", "OpenAlex ID", "参考链接", "来源"]
    ws_aw.append(aw_hdr)
    for r in roster:
        if r["is_major_awardee"]:
            flw = []
            if r["is_ieee_fellow"]:
                flw.append(f"IEEE({r['ieee_year']})" if r["ieee_year"] else "IEEE Fellow")
            if r["is_acm_fellow"]:
                flw.append(f"ACM({r['acm_year']})" if r["acm_year"] else "ACM Fellow")
            link = r["profile_url"] or (f"https://www.wikidata.org/wiki/{r['qid']}" if r["qid"] else "")
            ws_aw.append([
                r["name_en"], r["name_zh"], "；".join(r["major_awards"]),
                "；".join(r["academician_titles"]), "；".join(flw),
                r["affiliation"], r["country"], r["openalex_id"], link, " | ".join(r["sources"]),
            ])
    style_sheet(ws_aw, [24, 12, 46, 34, 22, 36, 15, 16, 36, 26])

    # Sheet 3: IEEE_ACM_Fellow名录
    ws_f = wb.create_sheet("IEEE_ACM_Fellow名录")
    f_hdr = ["英文名", "中文名", "IEEE Fellow", "IEEE年份", "IEEE区域", "ACM Fellow", "ACM年份", "兼任院士头衔", "现工作单位", "国家/地区", "IEEE当选理由(摘录)", "OpenAlex ID", "来源"]
    ws_f.append(f_hdr)
    for r in roster:
        if r["is_ieee_fellow"] or r["is_acm_fellow"]:
            ws_f.append([
                r["name_en"], r["name_zh"],
                "是" if r["is_ieee_fellow"] else "", r["ieee_year"] or "", r.get("ieee_region", ""),
                "是" if r["is_acm_fellow"] else "", r["acm_year"] or "",
                "；".join(r["academician_titles"]),
                r["affiliation"], r["country"], (r.get("ieee_citation") or "")[:180],
                r["openalex_id"], " | ".join(r["sources"]),
            ])
    style_sheet(ws_f, [22, 12, 11, 9, 9, 11, 9, 32, 36, 14, 42, 16, 28])

    # Sheet 4: 中外院士名录
    ws_a = wb.create_sheet("中外院士名录")
    a_hdr = ["中文名", "英文名", "院士头衔", "兼任Fellow", "现工作单位", "国家/地区", "OpenAlex ID", "参考链接", "来源"]
    ws_a.append(a_hdr)
    for r in roster:
        if r["is_academician"]:
            flw = []
            if r["is_ieee_fellow"]:
                flw.append(f"IEEE({r['ieee_year']})" if r["ieee_year"] else "IEEE Fellow")
            if r["is_acm_fellow"]:
                flw.append(f"ACM({r['acm_year']})" if r["acm_year"] else "ACM Fellow")
            link = r["profile_url"] or (f"https://www.wikidata.org/wiki/{r['qid']}" if r["qid"] else "")
            ws_a.append([
                r["name_zh"], r["name_en"], "；".join(r["academician_titles"]),
                "；".join(flw), r["affiliation"], r["country"],
                r["openalex_id"], link, " | ".join(r["sources"]),
            ])
    style_sheet(ws_a, [14, 24, 42, 22, 38, 15, 16, 36, 26])

    # Sheet 6: 非Fellow防误报清单（保留在 Excel 中供核查，不在公开 HTML 展示）
    ws_deny = wb.create_sheet("非Fellow防误报黑名单")
    ws_deny.append(["姓名", "排除原因（经官网核实）"])
    for k, v in overrides.get("non_fellow_denylist", {}).items():
        ws_deny.append([k, v])
    style_sheet(ws_deny, [24, 64])

    wb.save(ROSTER_XLSX)
    export_roster_html(roster, stats, overrides, ROSTER_HTML)
    print("\n=== Roster Build Complete ===")
    for k, v in stats.items():
        print(f"  {k:22s}: {v}")
    print(f"Saved JSON : {ROSTER_JSON}")
    print(f"Saved Excel: {ROSTER_XLSX}")
    print(f"Saved CSV  : {ROSTER_CSV}")
    print(f"Saved HTML : {ROSTER_HTML}")


def export_roster_html(roster: List[dict], stats: dict, overrides: dict, out_path: Path = ROSTER_HTML):
    """生成单文件离线交互式「院士 / IEEE & ACM Fellow / 国际顶级奖项」核验网页。"""
    # 压缩行格式: [en, zh, aff, country, awards, acad, fellow, sources, qid, oaid, orcid, purl, flags]
    # flags bitmask: 1=major_award, 2=academician, 4=ieee, 8=acm, 16=curated
    rows = []
    for r in roster:
        flw = []
        if r.get("is_ieee_fellow"):
            yr = r.get("ieee_year")
            reg = r.get("ieee_region") or ""
            tag = f"IEEE Fellow({yr})" if yr else "IEEE Fellow"
            if reg:
                tag += f" [{reg}]"
            flw.append(tag)
        if r.get("is_acm_fellow"):
            yr = r.get("acm_year")
            flw.append(f"ACM Fellow({yr})" if yr else "ACM Fellow")
        flags = (
            (1 if r.get("is_major_awardee") else 0)
            | (2 if r.get("is_academician") else 0)
            | (4 if r.get("is_ieee_fellow") else 0)
            | (8 if r.get("is_acm_fellow") else 0)
            | (16 if r.get("curated") else 0)
        )
        rows.append([
            r.get("name_en") or "",
            r.get("name_zh") or "",
            r.get("affiliation") or "",
            r.get("country") or "",
            "；".join(r.get("major_awards") or []),
            "；".join(r.get("academician_titles") or []),
            "；".join(flw),
            " | ".join(r.get("sources") or []),
            r.get("qid") or "",
            r.get("openalex_id") or "",
            r.get("orcid") or "",
            r.get("profile_url") or "",
            flags,
        ])

    payload = json.dumps({"meta": stats, "rows": rows}, ensure_ascii=False).replace("</", "<\\/")

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>高层次学者底库核验视图 — 中外院士 / IEEE &amp; ACM Fellow / 国际顶级奖项</title>
<style>
  :root {{ --bg:#f5f7fb; --card:#ffffff; --ink:#1f2937; --muted:#5b6472; --line:#dde4ee; --navy:#163a6b; --blue:#2563eb; --gold:#b45309; --green:#15803d; --purple:#6d28d9; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; font-family:"Microsoft YaHei","PingFang SC",-apple-system,BlinkMacSystemFont,sans-serif; background:var(--bg); color:var(--ink); }}
  .wrap {{ max-width:1480px; margin:0 auto; padding:20px 24px 40px; }}
  .hero {{ background:linear-gradient(135deg,#132c52,#1e4b86); color:#fff; border-radius:14px; padding:22px 26px; margin-bottom:16px; }}
  .hero h1 {{ margin:0 0 6px; font-size:22px; font-weight:700; }}
  .hero p {{ margin:0; font-size:13px; color:#dbeafe; line-height:1.6; }}
  .kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(160px,1fr)); gap:12px; margin-bottom:14px; }}
  .kpi {{ background:var(--card); border:1px solid var(--line); border-radius:10px; padding:12px 14px; }}
  .kpi .v {{ font-size:22px; font-weight:700; color:var(--navy); }}
  .kpi .l {{ font-size:12px; color:var(--muted); margin-top:2px; }}
  details.prov {{ background:var(--card); border:1px solid var(--line); border-radius:10px; padding:10px 16px; margin-bottom:14px; font-size:13px; }}
  details.prov summary {{ cursor:pointer; font-weight:600; color:var(--navy); }}
  details.prov ul {{ margin:8px 0 4px 18px; padding:0; line-height:1.7; color:#374151; }}
  .bar {{ background:var(--card); border:1px solid var(--line); border-radius:10px; padding:12px 14px; margin-bottom:12px; display:flex; flex-wrap:wrap; gap:10px; align-items:center; }}
  .bar input[type=text] {{ flex:1 1 280px; padding:8px 12px; border:1px solid #cbd5e1; border-radius:8px; font-size:13px; }}
  .bar select {{ padding:8px 10px; border:1px solid #cbd5e1; border-radius:8px; font-size:13px; background:#fff; }}
  .chips {{ display:flex; flex-wrap:wrap; gap:6px; width:100%; }}
  .chip {{ border:1px solid #cbd5e1; background:#fff; color:#334155; padding:5px 11px; border-radius:999px; font-size:12px; cursor:pointer; }}
  .chip.active {{ background:var(--navy); color:#fff; border-color:var(--navy); }}
  .btn {{ background:var(--blue); color:#fff; border:none; padding:8px 13px; border-radius:8px; font-size:12px; cursor:pointer; font-weight:600; }}
  .btn:hover {{ background:#1d4ed8; }}
  .meta-row {{ display:flex; justify-content:space-between; align-items:center; margin:10px 2px; font-size:13px; color:var(--muted); flex-wrap:wrap; gap:8px; }}
  .pager {{ display:flex; align-items:center; flex-wrap:wrap; gap:4px; }}
  .pager button {{ min-width:32px; padding:5px 9px; border:1px solid #cbd5e1; background:#fff; color:#334155; border-radius:6px; cursor:pointer; font-size:12px; }}
  .pager button:hover:not(:disabled):not(.cur) {{ background:#eff6ff; border-color:#93c5fd; color:var(--navy); }}
  .pager button.cur {{ background:var(--navy); color:#fff; border-color:var(--navy); font-weight:700; cursor:default; }}
  .pager button:disabled {{ opacity:.45; cursor:not-allowed; }}
  .pager .ell {{ padding:0 4px; color:#94a3b8; user-select:none; }}
  .pager .jump {{ display:inline-flex; align-items:center; gap:4px; margin-left:6px; font-size:12px; color:var(--muted); }}
  .pager .jump input {{ width:54px; padding:4px 6px; border:1px solid #cbd5e1; border-radius:6px; font-size:12px; text-align:center; }}
  .bottom-bar {{ justify-content:center; margin-top:16px; }}
  .tbl-box {{ background:var(--card); border:1px solid var(--line); border-radius:10px; overflow-x:auto; }}
  table {{ width:100%; border-collapse:collapse; font-size:12.5px; }}
  th {{ background:#eef3fa; color:#1e3a5f; text-align:left; padding:10px; border-bottom:1px solid var(--line); position:sticky; top:0; white-space:nowrap; }}
  td {{ padding:9px 10px; border-bottom:1px solid #eef2f7; vertical-align:top; line-height:1.5; }}
  tr:hover {{ background:#f8fbff; }}
  .nm {{ font-weight:700; color:#0f172a; }}
  .zh {{ color:#475569; font-size:12px; }}
  .tag {{ display:inline-block; padding:2px 7px; border-radius:5px; font-size:11px; margin:1px 3px 2px 0; }}
  .t-aw {{ background:#fef3c7; color:#92400e; border:1px solid #fde68a; }}
  .t-ac {{ background:#dcfce7; color:#166534; border:1px solid #bbf7d0; }}
  .t-fl {{ background:#dbeafe; color:#1e40af; border:1px solid #bfdbfe; }}
  .t-src {{ background:#f1f5f9; color:#475569; font-size:11px; }}
  .links {{ display:flex; flex-wrap:wrap; gap:4px; min-width:190px; }}
  .lk {{ display:inline-block; padding:2px 7px; border-radius:5px; font-size:11px; text-decoration:none; border:1px solid #cbd5e1; color:#1e3a8a; background:#f8fafc; white-space:nowrap; }}
  .lk:hover {{ background:#e0e7ff; border-color:#818cf8; }}
  .lk.gs {{ color:#0369a1; border-color:#bae6fd; background:#f0f9ff; }}
  .lk.wk {{ color:#374151; border-color:#d1d5db; background:#f9fafb; }}
  .lk.oa {{ color:#7c2d12; border-color:#fed7aa; background:#fff7ed; }}
  .lk.ie {{ color:#1d4ed8; border-color:#93c5fd; background:#eff6ff; }}
  .lk.of {{ color:#15803d; border-color:#86efac; background:#f0fdf4; }}
</style>
</head>
<body>
<div class="wrap">
  <div class="hero">
    <h1>高层次学者底库与人工核验视图</h1>
    <p>整合中外院士、IEEE/ACM Fellow 与 31 项国际顶级奖项的公开权威来源；每条记录均严格标注数据来源，并提供 Google Scholar、Wikipedia、Wikidata、OpenAlex、ORCID 与 IEEE 官方目录直达核验链接。</p>
  </div>
  <div class="kpis" id="kpis"></div>
  <details class="prov">
    <summary>数据来源与更新口径说明（点击展开）</summary>
    <ul>
      <li><b>Wikidata SPARQL（12 类院士/Fellow + 31 项国际顶级奖项）</b>：覆盖 IEEE/ACM Fellow、中科院 CAS、工程院 CAE、美 NAS/NAE、英 FRS/FREng、欧 MAE、加 FCAE、澳 ATSE/FAA 及图灵奖/诺贝尔/菲尔兹/女王工程奖/ACM计算奖/IEEE荣誉奖章/Allen Newell/Marr Prize 等（过滤 2010 年前已故学者）。</li>
      <li><b>中国两院官网直采</b>：中国科学院学部官网（<code>casad.cas.cn</code> 六大学部 + 外籍院士）与中国工程院官网（<code>cae.cn</code>）。</li>
      <li><b>学会历史全量底表</b>：IEEE Fellows 历史名录（1964–2024）、ACM Fellows 历史名录（1994–2023）。</li>
      <li><b>人工官网核实覆盖层（<code>curated_overrides.json</code>）</b>：收录 2024–2027 最新增选与头衔勘误（如区分 FRS 与 FREng）。</li>
      <li><b>实时新增核查命令</b>：运行 <code>python build_roster.py --refresh</code> 自动拉取最新公开增量，或 <code>python build_roster.py --query-ieee "Last, First"</code> 实时反查官方 IEEE Fellows Directory。</li>
    </ul>
  </details>
  <div class="bar">
    <input id="q" type="text" placeholder="搜索英文名 / 中文名 / 现工作单位 / 奖项 / 院士头衔 / 数据来源..." />
    <select id="srcSel">
      <option value="">全部来源</option>
      <option value="Wikidata">Wikidata（全部）</option>
      <option value="Wikidata(顶级奖项)">Wikidata（31项国际顶级奖项）</option>
      <option value="casad.cas.cn">中科院官网 (casad.cas.cn)</option>
      <option value="cae.cn">工程院官网 (cae.cn)</option>
      <option value="CAE英文名录">工程院英文名录 (CAE)</option>
      <option value="IEEE官方名录">IEEE 历史官方名录 (1964–2024)</option>
      <option value="ACM官方名录">ACM 历史官方名录 (1994–2023)</option>
      <option value="人工官网核实">人工官网核实 (2024–2027)</option>
    </select>
    <button class="btn" id="btnReset" style="background:#64748b">重置筛选</button>
    <button class="btn" id="btnCsv">导出当前筛选 CSV</button>
    <div class="chips" id="chips">
      <button class="chip active" data-f="all">全部学者</button>
      <button class="chip" data-f="award">国际顶级奖项</button>
      <button class="chip" data-f="acad">中外院士</button>
      <button class="chip" data-f="ieee">IEEE Fellow</button>
      <button class="chip" data-f="acm">ACM Fellow</button>
      <button class="chip" data-f="dual">IEEE + ACM 双 Fellow</button>
      <button class="chip" data-f="curated">人工官网核实(2024-2027)</button>
    </div>
  </div>
  <div class="meta-row">
    <div id="statLine">加载中...</div>
    <div class="pager" id="pagerTop"></div>
  </div>
  <div class="tbl-box">
    <table>
      <thead id="thead"></thead>
      <tbody id="tbody"></tbody>
    </table>
  </div>
  <div class="meta-row bottom-bar">
    <div class="pager" id="pagerBottom"></div>
  </div>
</div>
<script id="roster-data" type="application/json">{payload}</script>
<script>
const D = JSON.parse(document.getElementById("roster-data").textContent);
const M = D.meta || {{}};
const ROWS = D.rows || [];
const PAGE_SIZE = 100;
let curFilter = "all", curPage = 1, filtered = ROWS;

const kpiItems = [
  ["去重高层次学者总数", (M.total_scholars || ROWS.length).toLocaleString()],
  ["国际顶级奖项得主", (M.major_awardees_total || 0).toLocaleString()],
  ["中外院士总数", (M.academicians_total || 0).toLocaleString()],
  ["IEEE Fellow", (M.ieee_fellows || 0).toLocaleString()],
  ["ACM Fellow", (M.acm_fellows || 0).toLocaleString()],
  ["人工官网核实更新", (M.curated_verified || 0).toLocaleString()],
  ["底库更新时间", M.updated_at || "—"],
];
document.getElementById("kpis").innerHTML = kpiItems.map(([l,v])=>`<div class="kpi"><div class="v">${{v}}</div><div class="l">${{l}}</div></div>`).join("");

function esc(s){{ return (s||"").replace(/[&<>"']/g, c=>({{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}}[c])); }}
function toLastFirst(name){{
  const p = (name||"").trim().split(/\\s+/);
  return p.length >= 2 ? (p[p.length-1] + ", " + p[0]) : name;
}}
function buildLinks(r){{
  const [en,zh,aff,cty,aw,ac,fl,src,qid,oaid,orcid,purl,flags] = r;
  const qName = en || zh;
  const out = [];
  if(qName){{
    out.push(`<a class="lk gs" target="_blank" rel="noopener" href="https://scholar.google.com/citations?view_op=search_authors&mauthors=${{encodeURIComponent(qName)}}">Google Scholar</a>`);
    out.push(`<a class="lk wk" target="_blank" rel="noopener" href="https://en.wikipedia.org/wiki/Special:Search?search=${{encodeURIComponent(qName)}}">Wikipedia</a>`);
  }}
  if(qid) out.push(`<a class="lk wk" target="_blank" rel="noopener" href="https://www.wikidata.org/wiki/${{encodeURIComponent(qid)}}">Wikidata(${{esc(qid)}})</a>`);
  if(oaid){{
    const idNorm = oaid.startsWith("http") ? oaid : ("https://openalex.org/authors/" + oaid.toUpperCase());
    out.push(`<a class="lk oa" target="_blank" rel="noopener" href="${{idNorm}}">OpenAlex</a>`);
  }}
  if(orcid) out.push(`<a class="lk oa" target="_blank" rel="noopener" href="https://orcid.org/${{encodeURIComponent(orcid)}}">ORCID</a>`);
  if((flags & 4) && en) out.push(`<a class="lk ie" target="_blank" rel="noopener" href="https://services27.ieee.org/fellowsdirectory/keywordsearch.html?keyword=${{encodeURIComponent(toLastFirst(en))}}">IEEE目录</a>`);
  if(purl) out.push(`<a class="lk of" target="_blank" rel="noopener" href="${{esc(purl)}}">官网/主页</a>`);
  return out.join("");
}}

function applyFilter(){{
  const q = document.getElementById("q").value.trim().toLowerCase();
  const src = document.getElementById("srcSel").value;
  filtered = ROWS.filter(r => {{
    const fl = r[12];
    if(curFilter === "award" && !(fl & 1)) return false;
    if(curFilter === "acad" && !(fl & 2)) return false;
    if(curFilter === "ieee" && !(fl & 4)) return false;
    if(curFilter === "acm" && !(fl & 8)) return false;
    if(curFilter === "dual" && ((fl & 12) !== 12)) return false;
    if(curFilter === "curated" && !(fl & 16)) return false;
    if(src && !r[7].includes(src)) return false;
    if(q){{
      const hay = (r[0]+" "+r[1]+" "+r[2]+" "+r[3]+" "+r[4]+" "+r[5]+" "+r[6]+" "+r[7]).toLowerCase();
      if(!hay.includes(q)) return false;
    }}
    return true;
  }});
  curPage = 1;
  render();
}}

function buildPagerPages(cur, maxP){{
  if(maxP <= 9) return Array.from({{length:maxP}}, (_,i)=>i+1);
  const s = new Set([1, 2, 3, maxP - 1, maxP, cur - 1, cur, cur + 1]);
  const arr = [...s].filter(p => p >= 1 && p <= maxP).sort((a,b)=>a-b);
  const out = [];
  for(let i = 0; i < arr.length; i++){{
    if(i > 0 && arr[i] - arr[i-1] > 1) out.push("...");
    out.push(arr[i]);
  }}
  return out;
}}

function renderPager(elId, cur, maxP, scrollTopOnClick){{
  const el = document.getElementById(elId);
  const pages = buildPagerPages(cur, maxP);
  const btns = [];
  btns.push(`<button data-p="${{cur-1}}" ${{cur<=1?"disabled":""}}>上一页</button>`);
  pages.forEach(p => {{
    if(p === "...") btns.push(`<span class="ell">…</span>`);
    else btns.push(`<button data-p="${{p}}" class="${{p===cur?"cur":""}}">${{p}}</button>`);
  }});
  btns.push(`<button data-p="${{cur+1}}" ${{cur>=maxP?"disabled":""}}>下一页</button>`);
  btns.push(`<span class="jump">跳至 <input type="number" min="1" max="${{maxP}}" value="${{cur}}" class="jumpIn" /> / ${{maxP}} 页 <button class="jumpGo">跳转</button></span>`);
  el.innerHTML = btns.join("");
  el.onclick = e => {{
    const go = e.target.closest(".jumpGo");
    if(go){{
      const v = parseInt(el.querySelector(".jumpIn").value, 10);
      if(!isNaN(v)){{ curPage = Math.max(1, Math.min(maxP, v)); render(); if(scrollTopOnClick) document.querySelector(".tbl-box").scrollIntoView({{behavior:"smooth"}}); }}
      return;
    }}
    const b = e.target.closest("button[data-p]");
    if(!b || b.disabled || b.classList.contains("cur")) return;
    curPage = Math.max(1, Math.min(maxP, parseInt(b.dataset.p, 10)));
    render();
    if(scrollTopOnClick) document.querySelector(".tbl-box").scrollIntoView({{behavior:"smooth"}});
  }};
  const inp = el.querySelector(".jumpIn");
  if(inp) inp.onkeydown = e => {{
    if(e.key === "Enter"){{
      const v = parseInt(inp.value, 10);
      if(!isNaN(v)){{ curPage = Math.max(1, Math.min(maxP, v)); render(); if(scrollTopOnClick) document.querySelector(".tbl-box").scrollIntoView({{behavior:"smooth"}}); }}
    }}
  }};
}}

function render(){{
  const total = filtered.length;
  const maxPage = Math.max(1, Math.ceil(total / PAGE_SIZE));
  if(curPage > maxPage) curPage = maxPage;
  const start = (curPage - 1) * PAGE_SIZE;
  const slice = filtered.slice(start, start + PAGE_SIZE);
  document.getElementById("statLine").textContent = `当前筛选命中 ${{total.toLocaleString()}} 条（第 ${{curPage}} / ${{maxPage}} 页，每页 ${{PAGE_SIZE}} 条）`;
  renderPager("pagerTop", curPage, maxPage, false);
  renderPager("pagerBottom", curPage, maxPage, true);

  const thead = document.getElementById("thead");
  const tbody = document.getElementById("tbody");
  thead.innerHTML = "<tr><th>#</th><th>学者姓名</th><th>国际顶级奖项 / 院士 / Fellow 头衔</th><th>现工作单位 &amp; 国家/地区</th><th>严格数据来源</th><th>一键人工核实链接</th></tr>";
  tbody.innerHTML = slice.map((r, i)=>{{
    const badges = [];
    if(r[4]) r[4].split("；").forEach(x=>badges.push(`<span class="tag t-aw">${{esc(x)}}</span>`));
    if(r[5]) r[5].split("；").forEach(x=>badges.push(`<span class="tag t-ac">${{esc(x)}}</span>`));
    if(r[6]) r[6].split("；").forEach(x=>badges.push(`<span class="tag t-fl">${{esc(x)}}</span>`));
    const srcs = (r[7]||"").split(" | ").filter(Boolean).map(x=>`<span class="tag t-src">${{esc(x)}}</span>`).join("");
    return `<tr>
      <td>${{start+i+1}}</td>
      <td><div class="nm">${{esc(r[0] || r[1])}}</div>${{r[0] && r[1] ? `<div class="zh">${{esc(r[1])}}</div>` : ""}}</td>
      <td>${{badges.join("")}}</td>
      <td><div>${{esc(r[2] || "—")}}</div>${{r[3] ? `<div class="zh">${{esc(r[3])}}</div>` : ""}}</td>
      <td>${{srcs}}</td>
      <td class="links">${{buildLinks(r)}}</td>
    </tr>`;
  }}).join("");
}}

document.getElementById("q").addEventListener("input", () => applyFilter());
document.getElementById("srcSel").addEventListener("change", () => applyFilter());
document.getElementById("btnReset").onclick = () => {{
  document.getElementById("q").value = "";
  document.getElementById("srcSel").value = "";
  curFilter = "all";
  document.querySelectorAll(".chip").forEach(x=>x.classList.toggle("active", x.dataset.f === "all"));
  applyFilter();
}};
document.getElementById("chips").addEventListener("click", e => {{
  const b = e.target.closest(".chip"); if(!b) return;
  document.querySelectorAll(".chip").forEach(x=>x.classList.remove("active"));
  b.classList.add("active");
  curFilter = b.dataset.f;
  applyFilter();
}});
document.getElementById("btnCsv").onclick = () => {{
  const hdr = ["英文名","中文名","现工作单位","国家地区","国际顶级奖项","院士头衔","Fellow头衔","数据来源","Wikidata_QID","OpenAlex_ID","ORCID","官网链接"];
  const lines = [hdr.join(",")];
  filtered.forEach(r => {{
    lines.push(r.slice(0, 12).map(x => '"' + String(x||"").replace(/"/g,'""') + '"').join(","));
  }});
  const blob = new Blob(["\\uFEFF" + lines.join("\\n")], {{type:"text/csv;charset=utf-8"}});
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `scholar_roster_${{curFilter}}.csv`;
  a.click();
}};
applyFilter();
</script>
</body>
</html>"""
    out_path.write_text(html, encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description="构建 IEEE/ACM Fellow、中外院士与国际顶级奖项权威名单库")
    ap.add_argument("--refresh", action="store_true", help="忽略本地缓存，重新从官网与 Wikidata 拉取")
    ap.add_argument("--html-only", action="store_true", help="直接基于现有 fellow_academician_roster.json 重建离线 HTML 核验页")
    ap.add_argument("--query-ieee", type=str, default="", help="测试实时查询官方 IEEE Fellows Directory（例如 'Luo, Jiebo'）")
    args = ap.parse_args()

    if args.query_ieee:
        res = query_ieee_fellows_directory(args.query_ieee)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    if args.html_only and ROSTER_JSON.exists():
        raw = json.loads(ROSTER_JSON.read_text(encoding="utf-8"))
        overrides = json.loads(OVERRIDES_PATH.read_text(encoding="utf-8")) if OVERRIDES_PATH.exists() else {}
        export_roster_html(raw.get("scholars") or [], raw.get("meta") or {}, overrides, ROSTER_HTML)
        print(f"Saved HTML : {ROSTER_HTML} ({ROSTER_HTML.stat().st_size / 1024 / 1024:.2f} MB)")
        return

    roster, overrides = merge_rosters(refresh=args.refresh)
    export_roster_outputs(roster, overrides)


if __name__ == "__main__":
    main()
