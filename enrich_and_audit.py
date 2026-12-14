#!/usr/bin/env python3
"""
多源元数据补全、全文引文原句抽取、自引判定与院士/IEEE/ACM Fellow 消歧核验引擎。

核心能力：
  1. 目标论文解析：支持通过题名 / DOI / arXiv ID / OpenAlex ID 定位目标论文及其全部作者。
  2. 多源施引拉取与融合：OpenAlex + Semantic Scholar + Google Scholar (browser/serpapi/html/bib) 自动去重合并。
  3. 补全完整作者与全部单位（解决 Google Scholar 作者栏 "..." 截断及缺单位问题）。
  4. 严格自引判定：只要任一施引作者与目标论文作者重叠即标为「自引」，并单列「重叠作者」。
  5. 全文实测引文抽取：自动抓取公开 arXiv HTML（及可选 PDF）定位参考文献编号与正文引用原句，绝不虚构。
  6. 院士与 IEEE/ACM Fellow 消歧核验：结合本地权威名单库（OpenAlex ID + 姓名 + 单位相似度）与
     可选官方 IEEE Fellows Directory 实时反查，自动隔离高频同名误报。
"""

import json
import os
import re
import time
import unicodedata
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

import requests
from bs4 import BeautifulSoup
from tqdm import tqdm

from build_roster import ROSTER_JSON, norm_name, norm_zh, query_ieee_fellows_directory
from gs_collector import load_env_key
from pdf_context_extractor import supplement_records_with_oa_pdfs

COMMON_SURNAMES = {
    "wang", "zhang", "li", "liu", "chen", "yang", "huang", "zhao", "wu", "zhou",
    "xu", "sun", "ma", "zhu", "hu", "guo", "he", "lin", "luo", "gao", "zheng",
    "liang", "xie", "song", "tang", "han", "deng", "feng", "cao", "peng", "zeng",
    "xiao", "tian", "dong", "yuan", "pan", "yu", "lu", "jiang", "cai", "jia",
    "ding", "wei", "shen", "ren", "yao", "cui", "zhong", "tan", "fan", "jin",
    "shi", "qian", "zou", "bai", "hao", "meng", "qiu", "qin", "gu", "hou",
    "shao", "yin", "xue", "yan", "lei", "long", "duan", "tao", "kim", "lee",
    "park", "choi", "singh", "kumar", "patel", "smith", "brown", "jones",
    "miller", "wilson", "taylor", "anderson", "thomas", "white", "martin",
    "clark", "lewis", "hall", "allen", "young", "king", "wright", "scott",
    "green", "baker", "adams", "nelson", "hill", "moore", "jackson", "harris",
}

R10_COUNTRIES = {"CN", "HK", "TW", "SG", "JP", "KR", "AU", "NZ", "IN", "MY", "TH", "VN", "PK", "BD", "ID", "PH"}
R8_COUNTRIES = {"GB", "UK", "DE", "FR", "IT", "ES", "NL", "CH", "SE", "NO", "FI", "DK", "BE", "AT", "PL", "PT", "IE", "IL", "TR", "GR", "CZ", "RU", "AE", "SA", "ZA", "EG", "QA"}
R9_COUNTRIES = {"BR", "MX", "AR", "CL", "CO", "PE"}


def _ieee_region_compatible(ieee_region: str, country_code: str, affil_text: str) -> Optional[bool]:
    """检查 IEEE 区域 (R1-R10) 与施引作者国家/单位是否一致；无法判断返回 None。"""
    if not ieee_region:
        return None
    cc = (country_code or "").upper().strip()
    aff_low = (affil_text or "").lower()
    if not cc and aff_low:
        if any(k in aff_low for k in ("china", "beijing", "shanghai", "hong kong", "singapore", "tsinghua", "peking", "zhejiang", "fudan", "nanyang", "kaist", "seoul", "tokyo", "sydney", "melbourne", "india", "taiwan")):
            cc = "CN"
        elif any(k in aff_low for k in ("united states", "stanford", "mit", "berkeley", "cmu", "harvard", "duke", "stanford", "texas", "california", "illinois", "michigan", "cornell", "nyu", "columbia", "washington", "georgia")):
            cc = "US"
        elif any(k in aff_low for k in ("canada", "toronto", "waterloo", "mcgill", "montreal", "british columbia", "alberta")):
            cc = "CA"
        elif any(k in aff_low for k in ("united kingdom", "oxford", "cambridge", "imperial", "eth zurich", "epfl", "germany", "france", "italy", "netherlands", "spain", "sweden")):
            cc = "GB"
    if not cc:
        return None
    if ieee_region in ("R1", "R2", "R3", "R4", "R5", "R6"):
        return cc == "US"
    if ieee_region == "R7":
        return cc == "CA"
    if ieee_region == "R10":
        return cc in R10_COUNTRIES
    if ieee_region == "R8":
        return cc in R8_COUNTRIES
    if ieee_region == "R9":
        return cc in R9_COUNTRIES
    return None

HEADERS = {
    "User-Agent": "CitationAuditToolkit/1.0 (Academic citation verification; mailto:research@local.edu)",
    "Accept": "application/json, text/html;q=0.9,*/*;q=0.8",
}

OPENALEX_BASE = "https://api.openalex.org"
S2_BASE = "https://api.semanticscholar.org/graph/v1"

# 常见中英文高校/机构别名归一词表（用于同名学者单位消歧）
AFFIL_SYNONYMS = {
    "tsinghua": ["tsinghua", "清华"],
    "peking": ["peking", "beida", "pku", "北大", "北京大"],
    "ustc": ["science and technology of china", "ustc", "中国科学技术大学", "中科大"],
    "zju": ["zhejiang university", "zju", "浙江大学", "浙大"],
    "fudan": ["fudan", "复旦"],
    "sjtu": ["shanghai jiao tong", "sjtu", "上海交通"],
    "nju": ["nanjing university", "南京大学"],
    "hust": ["huazhong university of science", "hust", "华中科技"],
    "hit": ["harbin institute of technology", "hit", "哈尔滨工业"],
    "buaa": ["beihang", "beijing university of aeronautics", "buaa", "北京航空航天", "北航"],
    "casia": ["institute of automation", "casia", "自动化研究", "自动化所", "peng cheng"],
    "bigai": ["bigai", "general artificial intelligence", "通用人工智能"],
    "korea_u": ["korea university", "高丽大学"],
    "utd": ["texas at dallas", "ut dallas", "utd"],
    "gatech": ["georgia institute of technology", "georgia tech"],
    "harvard": ["harvard"],
    "ucas": ["university of chinese academy of sciences", "ucas", "中国科学院大学", "国科大"],
    "hkust": ["hong kong university of science and technology", "hkust", "香港科技"],
    "cuhk": ["chinese university of hong kong", "cuhk", "香港中文"],
    "hku": ["university of hong kong", "hku", "香港大学"],
    "polyu": ["hong kong polytechnic", "polyu", "香港理工"],
    "cityu": ["city university of hong kong", "cityu", "香港城"],
    "ntu": ["nanyang technological", "ntu", "南洋理工"],
    "nus": ["national university of singapore", "nus", "新加坡国立"],
    "smu": ["singapore management", "smu"],
    "stanford": ["stanford"],
    "mit": ["massachusetts institute of technology", "mit"],
    "berkeley": ["berkeley", "ucb"],
    "cmu": ["carnegie mellon", "cmu"],
    "uiuc": ["urbana champaign", "uiuc"],
    "uic": ["university of illinois chicago", "uic"],
    "nyu": ["new york university", "nyu"],
    "columbia": ["columbia university"],
    "duke": ["duke university"],
    "rochester": ["university of rochester"],
    "rutgers": ["rutgers"],
    "ucsd": ["san diego", "ucsd"],
    "ucm": ["merced", "uc merced"],
    "uva": ["university of virginia", "uva"],
    "oxford": ["oxford"],
    "cambridge": ["cambridge"],
    "kaist": ["kaist", "korea advanced institute"],
    "snu": ["seoul national", "snu"],
    "westlake": ["westlake", "西湖大学"],
    "hfut": ["hefei university of technology", "hfut", "合肥工业"],
    "xjtu": ["xi an jiaotong", "xian jiaotong", "xjtu", "西安交通"],
    "sysu": ["sun yat sen", "sysu", "中山大学"],
    "xidian": ["xidian", "西安电子科技"],
    "scut": ["south china university of technology", "scut", "华南理工"],
    "cqu": ["chongqing university", "重庆大学"],
    "szu": ["shenzhen university", "深圳大学"],
    "sxu": ["shanxi university", "山西大学"],
    "zzu": ["zhengzhou university", "郑州大学"],
    "hnu": ["hunan university", "hnu", "湖南大学"],
    "chd": ["chang an university", "changan university", "长安大学"],
    "whu": ["wuhan university", "whu", "武汉大学"],
    "jlu": ["jilin university", "jlu", "吉林大学"],
    "sdu": ["shandong university", "sdu", "山东大学"],
    "seu": ["southeast university", "seu", "东南大学"],
    "bnu": ["beijing normal university", "bnu", "北京师范"],
    "nku": ["nankai university", "nankai", "南开大学"],
    "tju": ["tianjin university", "tju", "天津大学"],
    "dlut": ["dalian university of technology", "dlut", "大连理工"],
    "csu": ["central south university", "csu", "中南大学"],
    "scu": ["sichuan university", "scu", "四川大学"],
    "xmu": ["xiamen university", "xmu", "厦门大学"],
    "lzu": ["lanzhou university", "lzu", "兰州大学"],
    "nwpu": ["northwestern polytechnical", "nwpu", "西北工业"],
    "hdu": ["hangzhou dianzi", "hdu", "杭州电子科技"],
    "sustech": ["southern university of science and technology", "sustech", "南方科技"],
    "tongji": ["tongji", "同济大学"],
    "uestc": ["electronic science and technology of china", "uestc", "电子科技"],
    "nudt": ["national university of defense technology", "nudt", "国防科技"],
    "microsoft": ["microsoft", "msra", "微软"],
    "meta": ["meta", "facebook"],
    "google": ["google", "deepmind"],
    "huawei": ["huawei", "华为"],
    "baidu": ["baidu", "百度"],
    "alibaba": ["alibaba", "damo", "阿里"],
    "tencent": ["tencent", "腾讯"],
    "bytedance": ["bytedance", "字节"],
}

STOPWORDS_AFFIL = {
    "university", "institute", "school", "college", "department", "lab", "laboratory",
    "center", "centre", "technology", "science", "sciences", "research", "national",
    "state", "academy", "of", "the", "and", "for", "in", "at", "china", "usa", "uk",
    "inc", "corp", "ltd", "group", "ai", "computer", "engineering", "information",
}


def norm_title(s: str) -> str:
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", (s or "").lower())


def title_similarity(a: str, b: str) -> float:
    ta = set(re.findall(r"[a-z0-9\u4e00-\u9fff]+", (a or "").lower()))
    tb = set(re.findall(r"[a-z0-9\u4e00-\u9fff]+", (b or "").lower()))
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / max(len(ta), len(tb))


def extract_arxiv_id(text: str) -> str:
    if not text:
        return ""
    m = re.search(r"(?:arxiv\.org/(?:abs|pdf|html)/|arXiv:)\s*(\d{4}\.\d{4,5})(?:v\d+)?", text, re.I)
    if m:
        return m.group(1)
    m2 = re.search(r"10\.48550/arXiv\.(\d{4}\.\d{4,5})", text, re.I)
    return m2.group(1) if m2 else ""


def extract_affil_tokens(affil_text: str) -> Tuple[Set[str], Set[str]]:
    """返回 (canonical_tags, meaningful_words) 以便快速做单位一致性判断。"""
    s = unicodedata.normalize("NFKD", affil_text or "")
    s = "".join(ch for ch in s if not unicodedata.combining(ch)).lower()
    s_clean = re.sub(r"[^a-z0-9\u4e00-\u9fff\s]", " ", s)
    canon = set()
    for tag, kws in AFFIL_SYNONYMS.items():
        if any(kw in s_clean for kw in kws):
            canon.add(tag)
    words = {w for w in s_clean.split() if len(w) >= 3 and w not in STOPWORDS_AFFIL}
    return canon, words


def affiliations_compatible(a: str, b: str) -> bool:
    if not a or not b:
        return False
    ca, wa = extract_affil_tokens(a)
    cb, wb = extract_affil_tokens(b)
    if ca and cb and (ca & cb):
        return True
    overlap = wa & wb
    if len(overlap) >= 2:
        return True
    # 单个极具区分度的专有名词词干（如 monash, adelaide, leiden, notre, dame, utdallas, csiro 等）
    if len(overlap) == 1:
        tok = next(iter(overlap))
        if len(tok) >= 6:
            return True
    return False


# =====================================================================
# 1. 目标论文解析 & OpenAlex / Semantic Scholar 施引拉取
# =====================================================================
def _parse_openalex_work(w: dict) -> dict:
    """将 OpenAlex work JSON 规范化为统一施引论文结构。"""
    title = (w.get("display_name") or w.get("title") or "").strip()
    year = w.get("publication_year")
    doi = (w.get("doi") or "").replace("https://doi.org/", "").strip()
    oa_id = (w.get("id") or "").split("/")[-1]

    # 期刊/会议名称
    loc = w.get("primary_location") or {}
    src = loc.get("source") or {}
    venue = (src.get("display_name") or "").strip()

    # 提取 arXiv ID 与原文/PDF 链接
    urls = [
        loc.get("landing_page_url") or "",
        loc.get("pdf_url") or "",
        (w.get("open_access") or {}).get("oa_url") or "",
        (w.get("ids") or {}).get("doi") or "",
    ]
    for al in w.get("locations") or []:
        urls.append(al.get("landing_page_url") or "")
        urls.append(al.get("pdf_url") or "")
    arxiv_id = ""
    for u in urls:
        aid = extract_arxiv_id(u)
        if aid:
            arxiv_id = aid
            break
    if not venue and arxiv_id:
        venue = "arXiv"

    paper_url = ""
    if doi and not doi.lower().startswith("10.48550/"):
        paper_url = f"https://doi.org/{doi}"
    elif arxiv_id:
        paper_url = f"https://arxiv.org/abs/{arxiv_id}"
    else:
        for u in urls:
            if u:
                paper_url = u
                break

    pdf_url = loc.get("pdf_url") or (w.get("open_access") or {}).get("oa_url") or ""
    if not pdf_url and arxiv_id:
        pdf_url = f"https://arxiv.org/pdf/{arxiv_id}.pdf"

    # 解析全部作者与所有单位
    authors_detail = []
    all_insts = []
    seen_insts = set()
    for au in w.get("authorships") or []:
        a_obj = au.get("author") or {}
        a_name = (a_obj.get("display_name") or "").strip()
        a_id = (a_obj.get("id") or "").split("/")[-1]
        a_insts = []
        for inst in au.get("institutions") or []:
            iname = (inst.get("display_name") or "").strip()
            if iname:
                a_insts.append(iname)
                if iname.lower() not in seen_insts:
                    seen_insts.add(iname.lower())
                    all_insts.append(iname)
        # 若 institutions 为空，回退 raw_affiliation_strings
        if not a_insts:
            for raw_aff in au.get("raw_affiliation_strings") or []:
                ra = re.sub(r"\s+", " ", raw_aff).strip()
                if ra:
                    a_insts.append(ra)
                    if ra.lower() not in seen_insts:
                        seen_insts.add(ra.lower())
                        all_insts.append(ra)
        if a_name:
            authors_detail.append({
                "name": a_name,
                "openalex_id": a_id,
                "institutions": a_insts,
                "country": (au.get("countries") or [""])[0],
            })

    return {
        "title": title,
        "year": year,
        "venue": venue,
        "doi": doi,
        "arxiv_id": arxiv_id,
        "openalex_id": oa_id,
        "paper_url": paper_url,
        "pdf_url": pdf_url,
        "authors": [a["name"] for a in authors_detail],
        "authors_detail": authors_detail,
        "authors_truncated": False,
        "affiliations": all_insts,
        "source_tags": ["OpenAlex"],
    }


def _oa_get(url: str, params: Optional[dict] = None, timeout: int = 35, retries: int = 4):
    """带超时与退避重试的 OpenAlex GET 请求。"""
    last_err = None
    for attempt in range(retries):
        try:
            r = requests.get(url, params=params, headers=HEADERS, timeout=timeout)
            if r.status_code in (429, 500, 502, 503, 504):
                time.sleep(2 * (attempt + 1))
                continue
            return r
        except Exception as e:
            last_err = e
            time.sleep(2 * (attempt + 1))
    if last_err:
        print(f"  [WARN] OpenAlex GET failed after {retries} tries ({url}): {last_err}")
    return None


def resolve_target_paper(
    title: str = "",
    doi: str = "",
    arxiv_id: str = "",
    openalex_id: str = "",
    manual_authors: Optional[List[str]] = None,
) -> dict:
    """定位目标论文并返回规范化元数据与完整作者列表（含 OpenAlex Author ID）。"""
    work = None
    if openalex_id:
        wid = openalex_id.split("/")[-1]
        r = _oa_get(f"{OPENALEX_BASE}/works/{wid}")
        if r is not None and r.status_code == 200:
            work = r.json()
    if work is None and doi:
        clean_doi = doi.replace("https://doi.org/", "").strip()
        r = _oa_get(f"{OPENALEX_BASE}/works/https://doi.org/{clean_doi}")
        if r is not None and r.status_code == 200:
            work = r.json()
    if work is None and arxiv_id:
        aid = extract_arxiv_id(arxiv_id) or arxiv_id.strip()
        r = _oa_get(f"{OPENALEX_BASE}/works/https://doi.org/10.48550/arXiv.{aid}")
        if r is not None and r.status_code == 200:
            work = r.json()
    if work is None and title:
        r = _oa_get(f"{OPENALEX_BASE}/works", params={"search": title, "per-page": 5})
        if r is not None and r.status_code == 200:
            for cand in r.json().get("results", []):
                if title_similarity(title, cand.get("display_name", "")) >= 0.72:
                    work = cand
                    break

    if work is not None:
        parsed = _parse_openalex_work(work)
        if manual_authors:
            parsed["authors"] = list(dict.fromkeys(parsed["authors"] + manual_authors))
        return parsed

    # 若 OpenAlex 未找到，返回用户手动参数构成的基础目标对象
    return {
        "title": title,
        "year": None,
        "venue": "",
        "doi": doi,
        "arxiv_id": extract_arxiv_id(arxiv_id) or arxiv_id,
        "openalex_id": "",
        "paper_url": f"https://arxiv.org/abs/{arxiv_id}" if arxiv_id else (f"https://doi.org/{doi}" if doi else ""),
        "pdf_url": "",
        "authors": manual_authors or [],
        "authors_detail": [{"name": a, "openalex_id": "", "institutions": [], "country": ""} for a in (manual_authors or [])],
        "affiliations": [],
    }


def fetch_openalex_citations(openalex_work_ids: List[str], cache_file: Optional[Path] = None) -> List[dict]:
    """按一个或多个 OpenAlex Work ID（如预印本版 + 正式发表版）拉取全部施引论文并去重。"""
    if cache_file and cache_file.exists():
        return json.loads(cache_file.read_text(encoding="utf-8"))

    merged: Dict[str, dict] = {}
    for wid in openalex_work_ids:
        wid = wid.split("/")[-1].strip()
        if not wid:
            continue
        cursor = "*"
        page = 0
        while cursor:
            page += 1
            r = _oa_get(
                f"{OPENALEX_BASE}/works",
                params={"filter": f"cites:{wid}", "per-page": 200, "cursor": cursor},
                timeout=40,
            )
            if r is None or r.status_code != 200:
                print(f"  [WARN] OpenAlex cites:{wid} page {page} failed ({getattr(r, 'status_code', 'ERR')})")
                break
            data = r.json()
            batch = data.get("results", [])
            if not batch:
                break
            for w in batch:
                rec = _parse_openalex_work(w)
                k = norm_title(rec["title"])
                if not k:
                    continue
                if k not in merged:
                    merged[k] = rec
                else:
                    # 保留更完整的作者与单位
                    if len(rec["authors"]) > len(merged[k]["authors"]):
                        merged[k]["authors"] = rec["authors"]
                        merged[k]["authors_detail"] = rec["authors_detail"]
                    if len(rec["affiliations"]) > len(merged[k]["affiliations"]):
                        merged[k]["affiliations"] = rec["affiliations"]
                    if not merged[k]["arxiv_id"] and rec["arxiv_id"]:
                        merged[k]["arxiv_id"] = rec["arxiv_id"]
            cursor = (data.get("meta") or {}).get("next_cursor")
            time.sleep(0.15)

    out = list(merged.values())
    if cache_file:
        cache_file.parent.mkdir(parents=True, exist_ok=True)
        cache_file.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    return out


def merge_gs_and_open_records(gs_records: List[dict], oa_records: List[dict]) -> List[dict]:
    """
    将 Google Scholar 施引记录与 OpenAlex 施引记录按标准化题名融合：
      - 两边都有的论文：用 OpenAlex 补全完整未截断作者、全部作者单位、DOI、arXiv ID，同时保留 GS 原文/PDF 链接与来源标记。
      - 仅 Google Scholar 有的论文：保留并标记待 OpenAlex 按题名反查补全。
      - 仅 OpenAlex 有的论文：同样保留并标记来源为 OpenAlex。
    """
    by_key: Dict[str, dict] = {}
    for r in oa_records:
        k = norm_title(r["title"])
        if k:
            by_key[k] = dict(r)

    for g in gs_records:
        k = norm_title(g["title"])
        if not k:
            continue
        src_tag = g.get("source_tag", "GoogleScholar")
        if k in by_key:
            base = by_key[k]
            if src_tag not in base["source_tags"]:
                base["source_tags"].insert(0, src_tag)
            if not base.get("paper_url") and g.get("paper_url"):
                base["paper_url"] = g["paper_url"]
            if not base.get("pdf_url") and g.get("pdf_url"):
                base["pdf_url"] = g["pdf_url"]
            if not base.get("arxiv_id"):
                base["arxiv_id"] = extract_arxiv_id(g.get("paper_url", "") + " " + g.get("pdf_url", ""))
            if not base.get("venue") and g.get("venue"):
                base["venue"] = g["venue"]
            if not base.get("year") and g.get("year"):
                base["year"] = g["year"]
            base["gs_snippet"] = g.get("gs_snippet", "")
        else:
            aid = extract_arxiv_id(g.get("paper_url", "") + " " + g.get("pdf_url", ""))
            by_key[k] = {
                "title": g["title"],
                "year": g.get("year"),
                "venue": g.get("venue", ""),
                "doi": g.get("doi", ""),
                "arxiv_id": aid,
                "openalex_id": "",
                "paper_url": g.get("paper_url", ""),
                "pdf_url": g.get("pdf_url", ""),
                "authors": g.get("authors", []),
                "authors_detail": [
                    {"name": a, "openalex_id": "", "institutions": [], "country": ""}
                    for a in g.get("authors", [])
                ],
                "authors_truncated": bool(g.get("authors_truncated")),
                "affiliations": [],
                "gs_snippet": g.get("gs_snippet", ""),
                "source_tags": [src_tag],
            }

    return list(by_key.values())


def extract_doi_from_url(url: str) -> str:
    if not url:
        return ""
    m = re.search(r"(10\.\d{4,9}/[^\s?#\"'<>]+)", url)
    if not m:
        return ""
    doi = m.group(1).rstrip(".,;/)")
    # 去掉常见尾缀 /pdf /full /html
    doi = re.sub(r"/(?:pdf|full|html|abstract|meta)$", "", doi, flags=re.I)
    return doi


def _lookup_crossref_doi(doi: str) -> Optional[dict]:
    """当 OpenAlex 尚未收录最新期刊文章时，通过 Crossref DOI API 补全完整作者、单位与期刊。"""
    try:
        resp = requests.get(f"https://api.crossref.org/works/{doi}", headers=HEADERS, timeout=18)
        if resp.status_code != 200:
            return None
        msg = (resp.json() or {}).get("message") or {}
        titles = msg.get("title") or []
        title = titles[0] if titles else ""
        authors_detail = []
        all_insts = []
        seen_insts = set()
        for a in msg.get("author") or []:
            given = (a.get("given") or "").strip()
            family = (a.get("family") or "").strip()
            full = f"{given} {family}".strip() or (a.get("name") or "").strip()
            if not full:
                continue
            insts = []
            for af in a.get("affiliation") or []:
                an = (af.get("name") or "").strip()
                if an:
                    insts.append(an)
                    if an.lower() not in seen_insts:
                        seen_insts.add(an.lower())
                        all_insts.append(an)
            authors_detail.append({"name": full, "openalex_id": "", "institutions": insts, "country": ""})
        venue = ((msg.get("container-title") or [""])[0] or "").strip()
        yr = None
        for k in ("published-print", "published-online", "issued", "created"):
            dp = ((msg.get(k) or {}).get("date-parts") or [[]])[0]
            if dp and isinstance(dp[0], int):
                yr = dp[0]
                break
        return {
            "title": title,
            "year": yr,
            "venue": venue,
            "doi": doi,
            "arxiv_id": "",
            "openalex_id": "",
            "paper_url": f"https://doi.org/{doi}",
            "pdf_url": "",
            "authors": [a["name"] for a in authors_detail],
            "authors_detail": authors_detail,
            "affiliations": all_insts,
        }
    except Exception:
        return None


def _lookup_crossref_title(title: str) -> Optional[dict]:
    """当 OpenAlex 标题搜索未命中最新 IEEE/Elsevier/CVPR 论文时，通过 Crossref 标题检索补全完整作者、单位与 DOI。"""
    clean_q = re.sub(r"[…\.]+$", "", (title or "")).strip()
    if len(clean_q) < 12:
        return None
    try:
        resp = requests.get(
            "https://api.crossref.org/works",
            params={"query.title": clean_q[:180], "rows": 3},
            headers=HEADERS,
            timeout=18,
        )
        if resp.status_code != 200:
            return None
        items = ((resp.json() or {}).get("message") or {}).get("items") or []
        for msg in items:
            t_list = msg.get("title") or []
            cand_t = t_list[0] if t_list else ""
            sim = title_similarity(clean_q, cand_t)
            # 兼容 Google Scholar 标题末尾被 "…" 截断的前缀匹配
            is_prefix = ("…" in (title or "") or "..." in (title or "")) and norm_title(clean_q)[:32] and norm_title(cand_t).startswith(norm_title(clean_q)[:32])
            if sim >= 0.78 or is_prefix:
                doi = (msg.get("DOI") or "").strip()
                if doi:
                    return _lookup_crossref_doi(doi)
    except Exception:
        return None
    return None


def enrich_gs_only_records(records: List[dict], cache_dir: Path) -> None:
    """对仅来自 Google Scholar、尚未有 OpenAlex 元数据/完整单位的论文，按 DOI / arXiv / 题名反查 OpenAlex 与 Crossref 补全完整作者与所有单位。"""
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_file = cache_dir / "oa_title_lookup_cache.json"
    cache = json.loads(cache_file.read_text(encoding="utf-8")) if cache_file.exists() else {}

    need = [r for r in records if not r.get("openalex_id") and (r.get("authors_truncated") or not r.get("affiliations") or any(len(a.split()[0]) <= 2 for a in (r.get("authors") or []) if a.split()))]
    if not need:
        return
    print(f"[enrich] Looking up {len(need)} GS-only papers in OpenAlex / Crossref for full authors & affiliations...")
    updated = False
    for r in tqdm(need, desc="OpenAlex/Crossref enrichment"):
        k = norm_title(r["title"])
        # 如果缓存里是旧版 None（还没试过 Crossref 标题检索），允许重新试一次 Crossref
        if k in cache and cache[k] is not None:
            hit = cache[k]
        elif k in cache and cache[k] is None and cache.get(f"__cr_tried__{k}"):
            hit = None
        else:
            hit = None
            doi_cand = r.get("doi") or extract_doi_from_url(r.get("paper_url", "")) or extract_doi_from_url(r.get("pdf_url", ""))
            try:
                if doi_cand and not doi_cand.lower().startswith("10.48550/"):
                    resp = requests.get(f"{OPENALEX_BASE}/works/https://doi.org/{doi_cand}", headers=HEADERS, timeout=20)
                    if resp.status_code == 200:
                        hit = _parse_openalex_work(resp.json())
                if hit is None and r.get("arxiv_id"):
                    resp = requests.get(
                        f"{OPENALEX_BASE}/works/https://doi.org/10.48550/arXiv.{r['arxiv_id']}",
                        headers=HEADERS,
                        timeout=20,
                    )
                    if resp.status_code == 200:
                        hit = _parse_openalex_work(resp.json())
                if hit is None:
                    resp = requests.get(
                        f"{OPENALEX_BASE}/works",
                        params={"search": re.sub(r"[…\.]+$", "", r["title"])[:160], "per-page": 3},
                        headers=HEADERS,
                        timeout=20,
                    )
                    if resp.status_code == 200:
                        for cand in resp.json().get("results", []):
                            ct = cand.get("display_name", "")
                            is_pref = ("…" in r["title"] or "..." in r["title"]) and norm_title(r["title"])[:32] and norm_title(ct).startswith(norm_title(r["title"])[:32])
                            if title_similarity(r["title"], ct) >= 0.78 or is_pref:
                                hit = _parse_openalex_work(cand)
                                break
                if hit is None and doi_cand and not doi_cand.lower().startswith("10.48550/"):
                    hit = _lookup_crossref_doi(doi_cand)
                if hit is None:
                    hit = _lookup_crossref_title(r["title"])
            except Exception:
                hit = None
            cache[k] = hit
            cache[f"__cr_tried__{k}"] = True
            updated = True
            time.sleep(0.10)

        if hit:
            if len(hit["authors"]) >= len(r["authors"]) or any(len(a.split()[0]) <= 2 for a in (r.get("authors") or []) if a.split()):
                if hit["authors"]:
                    r["authors"] = hit["authors"]
                    r["authors_detail"] = hit["authors_detail"]
                    r["authors_truncated"] = False
            if hit["affiliations"]:
                r["affiliations"] = hit["affiliations"]
            if not r.get("venue") and hit.get("venue"):
                r["venue"] = hit["venue"]
            if not r.get("year") and hit.get("year"):
                r["year"] = hit["year"]
            if not r.get("doi") and hit.get("doi"):
                r["doi"] = hit["doi"]
            if not r.get("arxiv_id") and hit.get("arxiv_id"):
                r["arxiv_id"] = hit["arxiv_id"]
            if not r.get("paper_url") and hit.get("paper_url"):
                r["paper_url"] = hit["paper_url"]
            if not r.get("pdf_url") and hit.get("pdf_url"):
                r["pdf_url"] = hit["pdf_url"]
            if hit.get("openalex_id"):
                r["openalex_id"] = hit["openalex_id"]
            tag = "OpenAlex补全" if hit.get("openalex_id") else "Crossref补全"
            if tag not in r["source_tags"]:
                r["source_tags"].append(tag)

    if updated:
        cache_file.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")


# =====================================================================
# 2. 批量补齐作者缺失单位（OpenAlex /authors 批量查询 last_known_institutions + h_index）
# =====================================================================
def batch_fetch_author_profiles(records: List[dict], cache_dir: Path) -> Dict[str, dict]:
    """
    批量查询所有带 OpenAlex Author ID 的作者：
      - 补全论文中未记录的现工作单位（last_known_institutions）
      - 获取 h_index 与 cited_by_count（用于高影响候选者实时反查 IEEE Fellows Directory）
    """
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_file = cache_dir / "oa_authors_cache.json"
    cache = json.loads(cache_file.read_text(encoding="utf-8")) if cache_file.exists() else {}

    all_aids = []
    seen = set()
    for r in records:
        for au in r.get("authors_detail") or []:
            aid = au.get("openalex_id", "")
            if aid and aid not in seen:
                seen.add(aid)
                all_aids.append(aid)

    missing = [a for a in all_aids if a not in cache]
    if missing:
        print(f"[authors] Batch-fetching {len(missing)} OpenAlex author profiles (50/req)...")
        for i in tqdm(range(0, len(missing), 50), desc="OpenAlex authors batch"):
            batch = missing[i : i + 50]
            try:
                resp = requests.get(
                    f"{OPENALEX_BASE}/authors",
                    params={"filter": "openalex:" + "|".join(batch), "per-page": 50},
                    headers=HEADERS,
                    timeout=30,
                )
                if resp.status_code == 200:
                    for item in resp.json().get("results", []):
                        aid = (item.get("id") or "").split("/")[-1]
                        lki = [x.get("display_name", "") for x in (item.get("last_known_institutions") or []) if x.get("display_name")]
                        countries = [x.get("country_code", "") for x in (item.get("last_known_institutions") or []) if x.get("country_code")]
                        ss = item.get("summary_stats") or {}
                        cache[aid] = {
                            "display_name": item.get("display_name", ""),
                            "h_index": ss.get("h_index", 0) or 0,
                            "cited_by_count": item.get("cited_by_count", 0) or 0,
                            "last_known_institutions": lki,
                            "country_code": countries[0] if countries else "",
                        }
            except Exception as e:
                print(f"  [WARN] OpenAlex authors batch failed: {e}")
            time.sleep(0.15)
        cache_file.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")

    # 回填每篇论文缺少的作者单位（确保「列出所有单位」覆盖率最高）
    for r in records:
        seen_insts = {x.lower() for x in r["affiliations"]}
        for au in r.get("authors_detail") or []:
            prof = cache.get(au.get("openalex_id", ""))
            if not prof:
                continue
            au["h_index"] = prof.get("h_index", 0)
            au["cited_by_count"] = prof.get("cited_by_count", 0)
            au["last_known_institutions"] = prof.get("last_known_institutions", [])
            if not au["institutions"] and prof.get("last_known_institutions"):
                au["institutions"] = list(prof["last_known_institutions"])
                for inst in prof["last_known_institutions"]:
                    if inst.lower() not in seen_insts:
                        seen_insts.add(inst.lower())
                        r["affiliations"].append(inst)

    return cache


# =====================================================================
# 3. 严格自引判定（只要有一个作者与目标论文作者重叠即判定为自引）
# =====================================================================
def _canon_person_name(raw_name: str) -> str:
    """将 'Smith, Alice' 等倒置逗号人名规范化为 'alice smith'，兼容常规 'Alice Smith'。"""
    s = (raw_name or "").strip()
    if "," in s and len(s.split(",")) == 2:
        last, first = [x.strip() for x in s.split(",", 1)]
        if last and first:
            s = f"{first} {last}"
    return norm_name(s)


def check_self_citation(rec: dict, target: dict) -> Tuple[str, str, str]:
    """
    返回: (self_or_external, overlap_authors_str, disambig_note)
    """
    t_ids = {a["openalex_id"] for a in target.get("authors_detail", []) if a.get("openalex_id")}
    t_names = {_canon_person_name(a): a for a in target.get("authors", []) if _canon_person_name(a)}
    t_affs = " ; ".join(target.get("affiliations") or [])

    overlaps = []
    notes = []
    for au in rec.get("authors_detail") or []:
        an = au["name"]
        ank = _canon_person_name(an)
        aid = au.get("openalex_id", "")
        if aid and aid in t_ids:
            overlaps.append(an)
        elif ank and ank in t_names:
            overlaps.append(an)
            # 若 OpenAlex ID 均存在但不同，且单位无重合，加注「同名自引待复核」以防误杀重名作者
            if aid and t_ids and not affiliations_compatible(" ; ".join(au.get("institutions") or []), t_affs):
                notes.append(f"同名自引待核:{an}(ID不同且单位异)")

    if overlaps:
        dedup_ov = list(dict.fromkeys(overlaps))
        return "自引", "；".join(dedup_ov), "；".join(notes)
    return "他引", "", ""


# =====================================================================
# 4. 全文实测引文抽取（arXiv HTML 优先，绝不编造）+ 保守情感分类
# =====================================================================
POS_PATTERNS = [
    r"\bpioneering\b", r"\bseminal\b", r"\binfluential\b", r"\bnotable\b",
    r"\beffective(?:ly)?\b", r"\bimpressive\b", r"\bpromising\b", r"\bsuperior\b",
    r"\bstate[- ]of[- ]the[- ]art\b", r"\bsota\b", r"\bstrong baseline\b",
    r"\bfollowing\b", r"\binspired by\b", r"\bwe adopt\b", r"\bwe follow\b",
    r"\bbuilds? (?:up)?on\b", r"\bextends?\b", r"\bwidely used\b", r"\bsuccessfully\b",
    r"\bdemonstrates? (?:strong|significant|remarkable)\b",
]
NEG_PATTERNS = [
    r"\bsuffers? from\b", r"\bfails? to\b", r"\blimited by\b", r"\bdrawback\b",
    r"\bshortcoming\b", r"\bweakness\b", r"\bstruggles? (?:to|with)\b",
    r"\bhowever\b.{0,40}\b(?:cannot|unable|lack|lacks|overlook|ignore|fail)\b",
    r"\bneglects?\b", r"\binferior\b", r"\bsuboptimal\b", r"\bbottleneck\b",
]


def classify_citation_sentiment(context: str) -> str:
    if not context:
        return "待核实(无公开全文)"
    low = context.lower()
    has_neg = any(re.search(p, low) for p in NEG_PATTERNS)
    has_pos = any(re.search(p, low) for p in POS_PATTERNS)
    if has_neg and not has_pos:
        return "指出局限/对比改进"
    if has_pos and not has_neg:
        return "正面"
    if has_pos and has_neg:
        return "中性(肯定后改进)"
    return "中性"


def _extract_from_arxiv_html(arxiv_id: str, target_keywords: List[str], target_first_last: str, target_year: Optional[int], target_arxiv: str) -> Tuple[str, str, List[str]]:
    """抓取 arXiv HTML 全文，定位目标论文的参考文献条目、正文引用原句及顶部作者机构。"""
    url = f"https://arxiv.org/html/{arxiv_id}"
    try:
        r = requests.get(url, headers=HEADERS, timeout=20)
        if r.status_code != 200 or len(r.text) < 2000:
            return "", "arXiv无HTML版", []
    except Exception:
        return "", "arXiv HTML请求失败", []

    soup = BeautifulSoup(r.text, "html.parser")
    # 0. 同时顺手从 arXiv HTML 顶部作者栏补采机构文本（用于新预印本 OpenAlex 缺单位时补齐）
    html_affils = []
    for node in soup.select(".ltx_role_affiliation, .ltx_contact.ltx_role_affiliation, .ltx_authors .ltx_note"):
        txt_a = re.sub(r"\s+", " ", node.get_text(" ", strip=True)).strip(" ,;·*")
        if 3 <= len(txt_a) <= 160 and "@" not in txt_a and txt_a not in html_affils:
            html_affils.append(txt_a)

    # 1. 在参考文献列表中找匹配目标论文的 <li id="bib.bib...">
    matched_bib_ids = []
    for li in soup.select("li.ltx_bibitem, li[id*='bib']"):
        bid = li.get("id", "")
        txt = li.get_text(" ", strip=True).lower()
        if not bid or not txt:
            continue
        score = 0
        if target_arxiv and target_arxiv in txt:
            score += 5
        kw_hits = sum(1 for kw in target_keywords if kw in txt)
        if len(target_keywords) >= 2 and kw_hits >= max(2, int(len(target_keywords) * 0.6)):
            score += 4
        elif len(target_keywords) == 1 and kw_hits == 1:
            score += 3
        if target_first_last and target_first_last in txt:
            score += 2
        if target_year and str(target_year) in txt:
            score += 1
        if score >= 4:
            matched_bib_ids.append(bid)

    if not matched_bib_ids:
        return "", "arXiv HTML未检出目标参考文献", html_affils

    # 2. 在正文中找到所有指向 matched_bib_ids 的引用节点，提取所在句子（最多 2 句）
    sentences = []
    seen_s = set()
    for bid in matched_bib_ids:
        for a in soup.select(f"a[href='#{bid}']"):
            # 向上找所属段落 <p> / 表格单元格 <td> / 列表项 <li>（排除参考文献区自身）
            container = a.find_parent(["p", "td", "li", "figcaption"])
            if not container or "ltx_bibitem" in (container.get("class") or []):
                continue
            para = re.sub(r"\s+", " ", container.get_text(" ", strip=True)).strip()
            if not para or len(para) < 15:
                continue
            # 切句并保留包含引用编号/短名的句子
            cite_txt = a.get_text(" ", strip=True)
            sents = re.split(r"(?<=[.!?。！？])\s+", para)
            picked = [s for s in sents if cite_txt and cite_txt in s]
            if not picked:
                picked = [para[:360]]
            for s in picked:
                s_clean = s.strip()[:420]
                if s_clean not in seen_s:
                    seen_s.add(s_clean)
                    sentences.append(s_clean)
                if len(sentences) >= 2:
                    break
            if len(sentences) >= 2:
                break
        if len(sentences) >= 2:
            break

    if sentences:
        return " || ".join(sentences), f"arXiv HTML实测({url})", html_affils
    return "", "arXiv HTML参考文献命中但正文未定位到句", html_affils


def fetch_s2_citation_contexts(s2_paper_ids: List[str], cache_dir: Path, max_pages: int = 8) -> Dict[str, dict]:
    """
    复用并加固 fc.py 的核心能力：调用 Semantic Scholar Graph API 拉取施引论文的
    真实正文引用上下文 (contexts) 与引用意图 (intents)，专补非 arXiv 闭源期刊/会议论文的引文句。
    特点：
      - 支持可选环境变量/~/.env 中的 S2_API_KEY（无 Key 时使用匿名公共池 + 礼貌间隔与 429 指数退避）。
      - 按每页 (offset) 原子缓存到 cache_dir/s2_contexts/，中断重跑零重复请求。
    返回字典支持按 norm_title / doi / arxiv_id 三种键检索。
    """
    s2_cache_dir = cache_dir / "s2_contexts"
    s2_cache_dir.mkdir(parents=True, exist_ok=True)
    s2_key = load_env_key("S2_API_KEY")
    req_headers = dict(HEADERS)
    if s2_key:
        req_headers["x-api-key"] = s2_key

    ctx_index: Dict[str, dict] = {}
    for pid in s2_paper_ids:
        pid = (pid or "").strip()
        if not pid:
            continue
        safe_id = re.sub(r"[^A-Za-z0-9_.\-]+", "_", pid)
        offset = 0
        limit = 100
        for page_i in range(max_pages):
            cfile = s2_cache_dir / f"s2_{safe_id}_off{offset}.json"
            if cfile.exists():
                payload = json.loads(cfile.read_text(encoding="utf-8"))
                items = payload.get("data") or []
            else:
                url = f"{S2_BASE}/paper/{pid}/citations"
                params = {
                    "fields": "contexts,intents,citingPaper.title,citingPaper.year,citingPaper.externalIds",
                    "offset": offset,
                    "limit": limit,
                }
                payload = None
                for attempt in range(4):
                    try:
                        r = requests.get(url, params=params, headers=req_headers, timeout=30)
                        if r.status_code == 200:
                            payload = r.json()
                            tmp = cfile.with_suffix(".tmp")
                            tmp.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
                            os.replace(tmp, cfile)
                            time.sleep(1.2 if s2_key else 2.8)
                            break
                        elif r.status_code == 429:
                            wait = 12 * (attempt + 1)
                            print(f"  [s2-contexts] {pid} off={offset} HTTP 429, sleeping {wait}s (try {attempt+1}/4)...")
                            time.sleep(wait)
                        elif r.status_code == 404:
                            print(f"  [s2-contexts] {pid} not found in Semantic Scholar (404), skipping.")
                            payload = {"data": []}
                            cfile.write_text('{"data": []}', encoding="utf-8")
                            break
                        else:
                            print(f"  [s2-contexts] {pid} off={offset} HTTP {r.status_code}")
                            break
                    except Exception as e:
                        print(f"  [s2-contexts] {pid} off={offset} err: {e}")
                        time.sleep(6)
                if payload is None:
                    break
                items = payload.get("data") or []

            if not items:
                break
            for it in items:
                ctxs = [re.sub(r"\s+", " ", c).strip() for c in (it.get("contexts") or []) if c and c.strip()]
                if not ctxs:
                    continue
                cp = it.get("citingPaper") or {}
                title = (cp.get("title") or "").strip()
                ext = cp.get("externalIds") or {}
                doi = (ext.get("DOI") or "").strip().lower()
                aid = (ext.get("ArXiv") or "").strip()
                intents = [x for x in (it.get("intents") or []) if x]
                entry = {
                    "context": " || ".join(ctxs[:2])[:860],
                    "intents": intents,
                    "s2_source": pid,
                }
                if title:
                    ctx_index.setdefault(f"t:{norm_title(title)}", entry)
                if doi:
                    ctx_index.setdefault(f"d:{doi}", entry)
                if aid:
                    ctx_index.setdefault(f"a:{aid}", entry)
            if len(items) < limit:
                break
            offset += limit

    print(f"[s2-contexts] Loaded {len(ctx_index)} lookup keys from Semantic Scholar ({', '.join(s2_paper_ids)}).")
    return ctx_index


def extract_all_citation_contexts(
    records: List[dict],
    target: dict,
    cache_dir: Path,
    max_workers: int = 4,
    s2_paper_ids: Optional[List[str]] = None,
    local_pdf_dir: Optional[Path] = None,
) -> None:
    """并发为所有含 arXiv ID 的施引论文抽取真实正文引文句子，并用 Semantic Scholar contexts 补齐非 arXiv 论文。"""
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_file = cache_dir / "citation_context_cache.json"
    cache = json.loads(cache_file.read_text(encoding="utf-8")) if cache_file.exists() else {}

    t_stops = {"with", "from", "that", "this", "using", "based", "toward", "towards", "large", "language", "model", "models", "visual", "vision", "question", "answering", "learning", "neural", "network", "networks", "multi", "modal"}
    raw_words = re.findall(r"[a-z0-9]{4,}", (target.get("title") or "").lower())
    target_kws = [w for w in raw_words if w not in t_stops][:5]
    if len(target_kws) < 2:
        target_kws = raw_words[:4]
    first_au = (target.get("authors") or [""])[0]
    first_last = _canon_person_name(first_au).split()[-1] if _canon_person_name(first_au) else ""
    t_year = target.get("year")
    t_arxiv = target.get("arxiv_id", "")

    to_fetch = []
    for r in records:
        aid = r.get("arxiv_id", "")
        if not aid:
            r["citation_context"] = ""
            r["context_status"] = "无arXiv公开HTML(待人工核全文)"
            r["sentiment"] = "待核实(无公开全文)"
            continue
        if aid in cache and "html_affils" in cache[aid]:
            r["citation_context"] = cache[aid]["context"]
            r["context_status"] = cache[aid]["status"]
            r["sentiment"] = classify_citation_sentiment(r["citation_context"])
            seen_a = {x.lower() for x in r["affiliations"]}
            for ha in cache[aid].get("html_affils") or []:
                if ha.lower() not in seen_a:
                    seen_a.add(ha.lower())
                    r["affiliations"].append(ha)
        else:
            to_fetch.append(r)

    if to_fetch:
        print(f"[fulltext] Extracting verbatim citation sentences from {len(to_fetch)} arXiv HTML papers...")
        with ThreadPoolExecutor(max_workers=max_workers) as pool:
            fmap = {
                pool.submit(_extract_from_arxiv_html, r["arxiv_id"], target_kws, first_last, t_year, t_arxiv): r
                for r in to_fetch
            }
            for fut in tqdm(as_completed(fmap), total=len(fmap), desc="arXiv HTML citation extraction"):
                r = fmap[fut]
                ctx, status, h_affs = fut.result()
                cache[r["arxiv_id"]] = {"context": ctx, "status": status, "html_affils": h_affs}
                r["citation_context"] = ctx
                r["context_status"] = status
                r["sentiment"] = classify_citation_sentiment(ctx)
                seen_a = {x.lower() for x in r["affiliations"]}
                for ha in h_affs or []:
                    if ha.lower() not in seen_a:
                        seen_a.add(ha.lower())
                        r["affiliations"].append(ha)
        cache_file.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")

    # 第二路补全（来自 fc.py 的 Semantic Scholar contexts）：补齐非 arXiv 或 arXiv 无 HTML 版的真实引用原句
    need_s2 = [r for r in records if not r.get("citation_context")]
    if need_s2:
        auto_ids = list(s2_paper_ids or [])
        if not auto_ids:
            if target.get("arxiv_id"):
                auto_ids.append(f"ARXIV:{target['arxiv_id']}")
            if target.get("doi") and not target["doi"].lower().startswith("10.48550/"):
                auto_ids.append(f"DOI:{target['doi']}")
        if auto_ids:
            s2_map = fetch_s2_citation_contexts(auto_ids, cache_dir)
            filled_s2 = 0
            for r in need_s2:
                hit = (
                    (s2_map.get(f"d:{(r.get('doi') or '').lower()}") if r.get("doi") else None)
                    or (s2_map.get(f"a:{r['arxiv_id']}") if r.get("arxiv_id") else None)
                    or s2_map.get(f"t:{norm_title(r['title'])}")
                )
                if hit and hit.get("context"):
                    r["citation_context"] = hit["context"]
                    intent_tag = f" [S2意图:{','.join(hit['intents'])}]" if hit.get("intents") else ""
                    r["context_status"] = f"Semantic Scholar实测(contexts){intent_tag}"
                    r["sentiment"] = classify_citation_sentiment(hit["context"])
                    filled_s2 += 1
            print(f"[s2-contexts] Supplemented {filled_s2}/{len(need_s2)} non-arXiv/missing papers with real S2 citation contexts.")

    # 第三路补全（公开 OA PDF + arXiv 同名预印本 + 可选本地手动目录，临时 PDF 自动清理）
    supplement_records_with_oa_pdfs(
        records=records,
        target=target,
        cache_dir=cache_dir,
        classify_sentiment_fn=classify_citation_sentiment,
        max_workers=6,
        local_pdf_dir=local_pdf_dir,
    )


# =====================================================================
# 5. 院士 & IEEE/ACM Fellow 双层消歧核验（本地权威库 + 官方 IEEE 实时反查）
# =====================================================================
class AuthorityMatcher:
    def __init__(self, roster_path: Path = ROSTER_JSON, live_ieee_check: bool = True, cache_dir: Optional[Path] = None):
        if not roster_path.exists():
            raise FileNotFoundError(
                f"未找到权威名单库 {roster_path}，请先运行 python build_roster.py 生成名单库。"
            )
        raw = json.loads(roster_path.read_text(encoding="utf-8"))
        self.scholars = raw["scholars"]
        self.denylist = {norm_name(k): v for k, v in raw.get("non_fellow_denylist", {}).items()}
        self.common_homonyms = {norm_name(x) for x in raw.get("common_homonym_names", [])}
        self.live_ieee_check = live_ieee_check
        self.ieee_cache_file = (cache_dir / "ieee_live_check_cache.json") if cache_dir else None
        self.ieee_cache = (
            json.loads(self.ieee_cache_file.read_text(encoding="utf-8"))
            if (self.ieee_cache_file and self.ieee_cache_file.exists())
            else {}
        )
        self._ieee_dirty = False
        self._sess = requests.Session()

        # 构建多索引：OpenAlex ID / 规范英文名 / 规范中文名 / 别名
        self.by_oa: Dict[str, dict] = {}
        self.by_en: Dict[str, List[dict]] = defaultdict(list)
        self.by_zh: Dict[str, List[dict]] = defaultdict(list)

        for sc in self.scholars:
            if sc.get("openalex_id"):
                self.by_oa[sc["openalex_id"].split("/")[-1]] = sc
            if sc.get("norm_en"):
                self.by_en[sc["norm_en"]].append(sc)
                # 同时索引去中间名缩写版（如 'bhavani m thuraisingham' -> 'bhavani thuraisingham'）
                toks = sc["norm_en"].split()
                if len(toks) >= 3 and any(len(t) == 1 for t in toks[1:-1]):
                    short_k = f"{toks[0]} {toks[-1]}"
                    if sc not in self.by_en[short_k]:
                        self.by_en[short_k].append(sc)
            if sc.get("norm_zh"):
                self.by_zh[sc["norm_zh"]].append(sc)
            for al in sc.get("aliases") or []:
                nk = norm_name(al)
                if nk and sc not in self.by_en[nk]:
                    self.by_en[nk].append(sc)

    def save_live_cache(self):
        if self._ieee_dirty and self.ieee_cache_file:
            self.ieee_cache_file.parent.mkdir(parents=True, exist_ok=True)
            self.ieee_cache_file.write_text(json.dumps(self.ieee_cache, ensure_ascii=False, indent=2), encoding="utf-8")
            self._ieee_dirty = False

    def prefetch_live_ieee(self, records: List[dict], max_workers: int = 6):
        """并发批量预查高影响候选作者（h>=45 或总引>=15000 且不在本地名录中）的官方 IEEE Fellows Directory。"""
        if not self.live_ieee_check:
            return
        candidates = {}
        for r in records:
            for au in r.get("authors_detail") or []:
                aname = au["name"]
                ank = _canon_person_name(aname)
                anz = norm_zh(aname)
                aid = au.get("openalex_id", "")
                if not ank or " " not in ank or ank in self.denylist:
                    continue
                if (aid and aid in self.by_oa) or (ank in self.by_en) or (anz and anz in self.by_zh):
                    continue
                if au.get("h_index", 0) >= 45 or au.get("cited_by_count", 0) >= 15000:
                    if ank not in self.ieee_cache and ank not in candidates:
                        candidates[ank] = aname
        if not candidates:
            return
        print(f"[ieee-live] Concurrently verifying {len(candidates)} high-impact non-local authors in IEEE Fellows Directory...")
        done_cnt = 0
        with ThreadPoolExecutor(max_workers=max_workers) as pool:
            fmap = {pool.submit(query_ieee_fellows_directory, name): (ank, name) for ank, name in candidates.items()}
            for fut in tqdm(as_completed(fmap), total=len(fmap), desc="IEEE Fellows Directory live check"):
                ank, _ = fmap[fut]
                try:
                    hits = fut.result()
                except Exception:
                    hits = []
                self.ieee_cache[ank] = [h for h in hits if norm_name(h["name_en"]) == ank]
                self._ieee_dirty = True
                done_cnt += 1
                if done_cnt % 15 == 0:
                    self.save_live_cache()
        self.save_live_cache()

    def _live_check_ieee(self, author_name: str) -> List[dict]:
        key = _canon_person_name(author_name)
        if key in self.ieee_cache:
            return self.ieee_cache[key]
        hits = query_ieee_fellows_directory(author_name, session=self._sess)
        exact = [h for h in hits if norm_name(h["name_en"]) == key]
        self.ieee_cache[key] = exact
        self._ieee_dirty = True
        time.sleep(0.25)
        return exact

    def match_paper(self, rec: dict) -> dict:
        """
        对一篇施引论文的全部作者进行院士/Fellow/国际顶级奖项匹配与同名消歧。
        返回:
          academicians: [(display_name, titles_str, current_affil, verify_tag)]
          fellows:      [(display_name, titles_str, current_affil, verify_tag)]
          awardees:     [(display_name, awards_str, current_affil, verify_tag)]
          homonym_alerts: [str]
        """
        acads = []
        fellows = []
        awardees = []
        alerts = []
        seen_acad = set()
        seen_fellow = set()
        seen_award = set()

        paper_affil_all = " ; ".join(rec.get("affiliations") or [])

        for au in rec.get("authors_detail") or []:
            aname = au["name"]
            ank = _canon_person_name(aname)
            anz = norm_zh(aname)
            aid = au.get("openalex_id", "")
            au_own_aff = " ; ".join(au.get("institutions") or [])
            # 合并作者单位与论文全单位（防止 OpenAlex 在多机构综述预印本上把所有作者误绑到一作单位）
            au_aff = " ; ".join(x for x in [au_own_aff, paper_affil_all] if x)

            is_denied_fellow = ank in self.denylist
            if is_denied_fellow:
                # 黑名单仅禁标 IEEE/ACM Fellow；若该学者在人工核实层有顶级奖项或院士头衔则允许匹配
                cur_cands = [c for c in self.by_en.get(ank, []) if c.get("curated") and (c.get("is_major_awardee") or c.get("is_academician"))]
                if not cur_cands:
                    continue

            # 1. OpenAlex ID 精准命中
            matched_sc = None
            verify_tag = ""
            if aid and aid in self.by_oa:
                matched_sc = self.by_oa[aid]
                verify_tag = "ID匹配"
            else:
                cands = []
                if ank and ank in self.by_en:
                    cands.extend(self.by_en[ank])
                # 兼容施引作者含单字母中间名（如 'Bhavani M. Thuraisingham' -> 'bhavani thuraisingham'）
                ank_toks = ank.split()
                if not cands and len(ank_toks) >= 3 and any(len(t) == 1 for t in ank_toks[1:-1]):
                    short_ank = f"{ank_toks[0]} {ank_toks[-1]}"
                    if short_ank in self.by_en:
                        cands.extend(self.by_en[short_ank])
                if anz and anz in self.by_zh:
                    for c in self.by_zh[anz]:
                        if c not in cands:
                            cands.append(c)

                if cands:
                    # 优先人工核实条目，且检查单位是否兼容
                    aff_matched = [c for c in cands if affiliations_compatible(au_aff, c.get("affiliation", ""))]
                    if aff_matched:
                        aff_matched.sort(key=lambda x: (0 if x.get("curated") else 1))
                        matched_sc = aff_matched[0]
                        verify_tag = "姓名+单位匹配"
                    else:
                        # 无单位直接命中：对仅来自无单位历史名录(IEEE 7523 / ACM / CAE英文)的条目采用严格区域+资历+姓氏防护，杜绝误报反弹
                        best = sorted(cands, key=lambda x: (0 if x.get("curated") else (1 if x.get("affiliation") else 2)))[0]
                        last_tok = ank.split()[-1] if ank.split() else ""
                        is_no_aff_legacy = (not best.get("affiliation")) and (not best.get("curated"))
                        if is_no_aff_legacy:
                            reg_ok = _ieee_region_compatible(best.get("ieee_region", ""), au.get("country", ""), au_aff)
                            # 区域不符、常见姓氏、多同名候选、或 OpenAlex h_index < 35 的无单位记录一律隔离到待核列
                            au_h = au.get("h_index", 0) or 0
                            au_c = au.get("cited_by_count", 0) or 0
                            if (
                                reg_ok is False
                                or (ank in self.common_homonyms)
                                or (last_tok in COMMON_SURNAMES)
                                or (len(cands) > 1)
                                or (au_h < 35 and au_c < 8000)
                            ):
                                reg_hint = f" {best.get('ieee_region','')}" if best.get("ieee_region") else ""
                                cit_hint = f" | {best.get('ieee_citation','')[:55]}" if best.get("ieee_citation") else ""
                                alerts.append(
                                    f"名录待核(缺单位/同名防护)：{aname}(h={au_h}, 施引单位={au_aff[:35] or '空'}) vs {best['full_titles'][:35]}{reg_hint}{cit_hint}"
                                )
                                continue
                            matched_sc = best
                            verify_tag = "名录+区域+高影响核验"
                        else:
                            is_risky = (ank in self.common_homonyms) or (len(cands) > 1) or (len(ank.split()) == 2 and all(len(p) <= 4 for p in ank.split()))
                            if is_risky:
                                alerts.append(
                                    f"同名待核：{aname}（施引单位={au_aff[:45] or '空'} vs 名录={best.get('affiliation','')[:40]}｜{best['full_titles'][:40]}）"
                                )
                                continue
                            if au_own_aff and au.get("h_index", 0) and au["h_index"] < 15:
                                alerts.append(
                                    f"低h异单位待核：{aname}(h={au['h_index']}, 单位={au_own_aff[:35]}) vs 名录({best.get('affiliation','')[:35]})"
                                )
                                continue
                            matched_sc = best
                            verify_tag = "唯一姓名匹配(待核单位)" if not au_aff else "唯一姓名匹配"

            # 2. 若本地库未命中，且作者在 OpenAlex 属高影响学者（h>=45 或总引>=15000），实时反查官方 IEEE Fellows Directory
            if matched_sc is None and self.live_ieee_check and not is_denied_fellow:
                if (au.get("h_index", 0) >= 45 or au.get("cited_by_count", 0) >= 15000) and ank and " " in ank:
                    ieee_hits = self._live_check_ieee(aname)
                    if ieee_hits:
                        h0 = ieee_hits[0]
                        is_risky = ank in self.common_homonyms
                        if is_risky:
                            alerts.append(
                                f"IEEE目录同名待核：{aname}（IEEE {h0.get('ieee_year','')} {h0.get('ieee_region','')}：{h0.get('citation','')[:45]}）"
                            )
                        else:
                            yr_s = f"({h0['ieee_year']})" if h0.get("ieee_year") else ""
                            fellows.append((
                                aname,
                                f"IEEE Fellow{yr_s}",
                                au_aff or h0.get("ieee_region", ""),
                                "IEEE官方目录实查",
                            ))
                            seen_fellow.add(ank)
                        continue

            if matched_sc is None:
                continue

            disp = f"{matched_sc['name_en']}（{matched_sc['name_zh']}）" if (matched_sc["name_en"] and matched_sc["name_zh"]) else (matched_sc["name_en"] or matched_sc["name_zh"])
            aff_show = matched_sc.get("affiliation") or au_aff or "待补充"

            if matched_sc.get("is_academician") and matched_sc["id"] not in seen_acad:
                seen_acad.add(matched_sc["id"])
                acads.append((disp, "；".join(matched_sc["academician_titles"]), aff_show, verify_tag))

            if (not is_denied_fellow) and (matched_sc.get("is_ieee_fellow") or matched_sc.get("is_acm_fellow")) and matched_sc["id"] not in seen_fellow:
                seen_fellow.add(matched_sc["id"])
                flw_t = []
                if matched_sc.get("is_ieee_fellow"):
                    flw_t.append(f"IEEE Fellow({matched_sc['ieee_year']})" if matched_sc.get("ieee_year") else "IEEE Fellow")
                if matched_sc.get("is_acm_fellow"):
                    flw_t.append(f"ACM Fellow({matched_sc['acm_year']})" if matched_sc.get("acm_year") else "ACM Fellow")
                fellows.append((disp, "；".join(flw_t), aff_show, verify_tag))

            if matched_sc.get("is_major_awardee") and matched_sc.get("major_awards") and matched_sc["id"] not in seen_award:
                seen_award.add(matched_sc["id"])
                awardees.append((disp, "；".join(matched_sc["major_awards"]), aff_show, verify_tag))

        return {
            "academicians": acads,
            "fellows": fellows,
            "awardees": awardees,
            "homonym_alerts": alerts,
        }


def run_enrichment_and_audit(
    target: dict,
    records: List[dict],
    cache_dir: Path,
    extract_fulltext: bool = True,
    live_ieee_check: bool = True,
    s2_paper_ids: Optional[List[str]] = None,
    local_pdf_dir: Optional[Path] = None,
) -> Tuple[List[dict], dict]:
    """执行完整补全、自引判定、全文引文抽取与高层次学者核验，返回最终结构化记录与汇总统计。"""
    enrich_gs_only_records(records, cache_dir)
    batch_fetch_author_profiles(records, cache_dir)

    if extract_fulltext:
        extract_all_citation_contexts(records, target, cache_dir, s2_paper_ids=s2_paper_ids, local_pdf_dir=local_pdf_dir)
    else:
        for r in records:
            r.setdefault("citation_context", "")
            r.setdefault("context_status", "已跳过全文抽取")
            r.setdefault("sentiment", "待核实(未抽全文)")

    matcher = AuthorityMatcher(live_ieee_check=live_ieee_check, cache_dir=cache_dir)
    if live_ieee_check:
        matcher.prefetch_live_ieee(records, max_workers=6)

    unique_ext_acad: Dict[str, dict] = {}
    unique_ext_fellow: Dict[str, dict] = {}
    unique_ext_award: Dict[str, dict] = {}
    unique_ext_union: Dict[str, dict] = {}

    for r in tqdm(records, desc="Auditing self-citations & Fellow/Academician/Award matches"):
        sf_label, ov_str, sf_note = check_self_citation(r, target)
        r["self_or_external"] = sf_label
        r["overlap_authors"] = ov_str
        r["self_note"] = sf_note

        m = matcher.match_paper(r)
        r["academicians"] = m["academicians"]
        r["fellows"] = m["fellows"]
        r["major_awardees"] = m["awardees"]
        r["homonym_alerts"] = m["homonym_alerts"]

        r["has_academician"] = "是" if m["academicians"] else "否"
        r["academician_detail"] = "；".join(f"{n}（{t}｜{aff}）" for n, t, aff, _ in m["academicians"])
        r["has_fellow"] = "是" if m["fellows"] else "否"
        r["fellow_detail"] = "；".join(f"{n}（{t}｜{aff}）" for n, t, aff, _ in m["fellows"])
        r["has_major_award"] = "是" if m["awardees"] else "否"
        r["major_award_detail"] = "；".join(f"{n}（{t}｜{aff}）" for n, t, aff, _ in m["awardees"])
        r["verify_notes"] = "；".join(
            [x for x in [sf_note, "；".join(m["homonym_alerts"])] if x]
        )

        # 统计他引去重高层次学者（严格排除自引）
        if sf_label == "他引":
            for n, t, aff, vtag in m["academicians"]:
                entry = unique_ext_acad.setdefault(n, {"name": n, "titles": t, "affiliation": aff, "verify": vtag, "papers": []})
                entry["papers"].append(r["title"])
                u = unique_ext_union.setdefault(n, {"name": n, "major_awards": "", "acad_titles": "", "fellow_titles": "", "affiliation": aff, "verify": vtag, "papers": []})
                u["acad_titles"] = t
                if r["title"] not in u["papers"]:
                    u["papers"].append(r["title"])
            for n, t, aff, vtag in m["fellows"]:
                entry = unique_ext_fellow.setdefault(n, {"name": n, "titles": t, "affiliation": aff, "verify": vtag, "papers": []})
                entry["papers"].append(r["title"])
                u = unique_ext_union.setdefault(n, {"name": n, "major_awards": "", "acad_titles": "", "fellow_titles": "", "affiliation": aff, "verify": vtag, "papers": []})
                u["fellow_titles"] = t
                if r["title"] not in u["papers"]:
                    u["papers"].append(r["title"])
            for n, t, aff, vtag in m["awardees"]:
                entry = unique_ext_award.setdefault(n, {"name": n, "titles": t, "affiliation": aff, "verify": vtag, "papers": []})
                entry["papers"].append(r["title"])
                u = unique_ext_union.setdefault(n, {"name": n, "major_awards": "", "acad_titles": "", "fellow_titles": "", "affiliation": aff, "verify": vtag, "papers": []})
                u["major_awards"] = t
                if r["title"] not in u["papers"]:
                    u["papers"].append(r["title"])

    matcher.save_live_cache()

    # 排序：他引高层次学者论文优先 -> 年份倒序 -> 题名
    records.sort(key=lambda r: (
        0 if (r["self_or_external"] == "他引" and (r["academicians"] or r["fellows"] or r["major_awardees"])) else (1 if r["self_or_external"] == "他引" else 2),
        -(r.get("year") or 0),
        r["title"].lower(),
    ))

    summary = {
        "target_title": target.get("title", ""),
        "target_authors": target.get("authors", []),
        "target_year": target.get("year"),
        "target_doi": target.get("doi", ""),
        "target_arxiv": target.get("arxiv_id", ""),
        "total_citing": len(records),
        "external_citing": sum(1 for r in records if r["self_or_external"] == "他引"),
        "self_citing": sum(1 for r in records if r["self_or_external"] == "自引"),
        "fulltext_extracted": sum(1 for r in records if r.get("citation_context")),
        "homonym_alert_rows": sum(1 for r in records if r.get("homonym_alerts")),
        "ext_unique_academicians": len(unique_ext_acad),
        "ext_unique_fellows": len(unique_ext_fellow),
        "ext_unique_awardees": len(unique_ext_award),
        "ext_unique_union": len(unique_ext_union),
        "ext_high_tier_scholars": sorted(
            unique_ext_union.values(),
            key=lambda x: (0 if x.get("major_awards") else (1 if x["acad_titles"] else 2), x["name"].lower()),
        ),
    }
    return records, summary
