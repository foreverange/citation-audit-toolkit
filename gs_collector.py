#!/usr/bin/env python3
"""
Google Scholar 单篇论文施引采集模块 (gs_collector.py)

吸收并改进两套开源仓库的核心设计：
  - 学习 ChenLiu-1996/CitationMap：
      1. 使用可见本地浏览器（非无头 Chrome/Edge，经 remote-debugging-port 附着），
         不篡改反爬机制；遇到 /sorry 或人机验证时自动暂停，等待人工在浏览器窗口完成验证后再继续。
      2. 每页抓取结果通过临时文件 + os.replace 做原子断点缓存，中断重跑零重复请求。
      3. 跟踪真实「下一页」链接并维护 visited_urls 防止死循环。
  - 改进 thu-pacman/gscholar-citations-crawler：
      1. 不再逐条请求「引用弹窗 + BibTeX 页面」（原做法每 100 篇多发 200 次请求，极易封 IP），
         而是一次性从施引列表卡片解析题名、链接、PDF 链接、作者行、Google Scholar 作者 ID、
         期刊/年份、摘要片段与 data-cid，再交由 OpenAlex / Crossref / S2 / arXiv 零封禁补全完整作者与全部单位。
      2. 针对超过 950 次引用的论文自动按年份切片（as_ylo / as_yhi），突破 Google Scholar 单次 1,000 条展示上限。
      3. 同时兼容 4 种输入源：browser（可见浏览器）/ serpapi（官方代理 API）/ html（浏览器 Ctrl+S 离线页）/ bib（Zotero 导出的 .bib 或 .csv）。
"""

import atexit
import csv
import hashlib
import json
import os
import random
import re
import shutil
import socket
import subprocess
import tempfile
import time
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib.parse import parse_qs, urlencode, urljoin, urlparse

import requests
from bs4 import BeautifulSoup

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9,zh-CN;q=0.8",
}


def load_env_key(var_name: str) -> str:
    """安全读取环境变量或 ~/.env / ./.env 中的 API Key（绝不打印值）。"""
    val = os.environ.get(var_name, "").strip()
    if val:
        return val
    for env_path in (Path(".env"), Path.home() / ".env"):
        if env_path.is_file():
            for line in env_path.read_text(encoding="utf-8", errors="ignore").splitlines():
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                if k.strip() == var_name:
                    return v.strip().strip('"').strip("'")
    return ""


def norm_title_key(t: str) -> str:
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", (t or "").lower())


def parse_gs_results_html(html: str, base_url: str = "https://scholar.google.com/scholar") -> Tuple[List[dict], Optional[str], Optional[int]]:
    """
    解析一页 Google Scholar 施引结果 HTML（同时适用于可见浏览器抓取页与用户 Ctrl+S 保存的本地 HTML）。
    返回: (records, next_page_url, approx_total_count)
    """
    soup = BeautifulSoup(html, "html.parser")

    # 1. 解析页面顶部估计总条数（如 "About 423 results" / "约有 423 条结果"）
    approx_total = None
    ab = soup.select_one("#gs_ab_md")
    if ab:
        ab_txt = ab.get_text(" ", strip=True)
        m = re.search(r"([\d,]+)\s*(?:results|条结果|項結果)", ab_txt, re.I)
        if m:
            try:
                approx_total = int(m.group(1).replace(",", ""))
            except ValueError:
                pass

    # 2. 解析每条施引论文卡片
    records = []
    cards = soup.select("div.gs_r.gs_or.gs_scl")
    if not cards:
        cards = [d for d in soup.select("div.gs_r") if d.select_one("div.gs_ri")]

    for card in cards:
        ri = card.select_one("div.gs_ri")
        if not ri:
            continue
        h3 = ri.select_one("h3.gs_rt")
        if not h3:
            continue

        # 提取题名（去除 [PDF] / [HTML] / [CITATION] 标签前缀）
        title_link = h3.find("a", href=True)
        raw_title = h3.get_text(" ", strip=True)
        clean_title = re.sub(r"^\[[^\]]+\]\s*", "", raw_title).strip()
        if not clean_title:
            continue

        paper_url = title_link["href"].strip() if title_link else ""
        if paper_url.startswith("/"):
            paper_url = urljoin("https://scholar.google.com", paper_url)

        # 提取右侧公开 PDF/HTML 全文链接 (div.gs_ggs a)
        pdf_url = ""
        ggs = card.select_one("div.gs_ggs a[href]")
        if ggs:
            pdf_url = ggs["href"].strip()

        # 提取作者/期刊/年份行 (div.gs_a)
        gs_a = ri.select_one("div.gs_a")
        gs_a_text = gs_a.get_text(" ", strip=True) if gs_a else ""
        # 保留带 Google Scholar 主页的作者 ID
        gs_author_ids = []
        if gs_a:
            for a in gs_a.select("a[href*='user=']"):
                qs = parse_qs(urlparse(a["href"]).query)
                uid = qs.get("user", [""])[0]
                if uid:
                    gs_author_ids.append({"name": a.get_text(strip=True), "gs_user_id": uid})

        # Google Scholar div.gs_a 典型格式： "A Author, B Author… - Venue, 2025 - publisher"
        parts = [p.strip() for p in re.split(r"\s+-\s+|\s+–\s+", gs_a_text)]
        authors_raw = parts[0] if parts else ""
        authors_truncated = ("…" in authors_raw) or ("..." in authors_raw)
        authors_list = [
            re.sub(r"[…\.]+$", "", x).strip()
            for x in re.split(r"[,，]+", authors_raw)
            if re.sub(r"[…\.]+$", "", x).strip()
        ]
        venue_part = parts[1] if len(parts) >= 2 else ""
        publisher_part = parts[2] if len(parts) >= 3 else ""

        year = None
        ym = re.search(r"\b(19[5-9]\d|20[0-3]\d)\b", venue_part or gs_a_text)
        if ym:
            year = int(ym.group(1))
        venue_clean = re.sub(r",?\s*\b(19[5-9]\d|20[0-3]\d)\b", "", venue_part).strip(" ,;-")
        if not venue_clean and publisher_part:
            venue_clean = publisher_part

        # 提取页面摘要片段 (div.gs_rs)
        rs = ri.select_one("div.gs_rs")
        snippet = rs.get_text(" ", strip=True) if rs else ""

        # 提取当前文章自身的 cites 链接与 cluster ID
        cited_by_url = ""
        cited_by_count = None
        for a in ri.select("div.gs_fl a[href]"):
            href = a["href"]
            if "cites=" in href:
                cited_by_url = urljoin("https://scholar.google.com", href)
                cm = re.search(r"(\d+)", a.get_text())
                if cm:
                    cited_by_count = int(cm.group(1))
                break

        records.append({
            "title": clean_title,
            "year": year,
            "venue": venue_clean,
            "authors": authors_list,
            "authors_truncated": authors_truncated,
            "gs_author_ids": gs_author_ids,
            "paper_url": paper_url,
            "pdf_url": pdf_url,
            "gs_cid": card.get("data-cid", ""),
            "gs_snippet": snippet,
            "gs_cited_by_url": cited_by_url,
            "gs_cited_by_count": cited_by_count,
            "source_tag": "GoogleScholar",
        })

    # 3. 解析下一页链接（参考 CitationMap，同时兼容图标与文字按钮）
    next_url = None
    next_arrow = soup.select_one("#gs_n a[href] .gs_ico_nav_next")
    if next_arrow is not None:
        parent_a = next_arrow.find_parent("a", href=True)
        if parent_a:
            next_url = urljoin(base_url, parent_a["href"])
    if next_url is None:
        for a in soup.select("#gs_n a[href], #gs_nm a[href]"):
            txt = a.get_text(strip=True).lower()
            if txt in ("next", "下一页", "下一頁"):
                next_url = urljoin(base_url, a["href"])
                break

    return records, next_url, approx_total


# =====================================================================
# 模式 1：离线解析浏览器保存的 Google Scholar HTML 页面 (Ctrl+S)
# =====================================================================
def load_from_html_path(path_str: str) -> List[dict]:
    """加载单个 .html 文件或文件夹下全部 Google Scholar .html/.htm 页面并按题名去重。"""
    p = Path(path_str)
    files = sorted(p.glob("*.htm*")) if p.is_dir() else [p]
    merged: Dict[str, dict] = {}
    for fp in files:
        if not fp.is_file():
            continue
        html = fp.read_text(encoding="utf-8", errors="replace")
        recs, _, _ = parse_gs_results_html(html)
        for r in recs:
            k = norm_title_key(r["title"])
            if k and k not in merged:
                merged[k] = r
    print(f"[gs-html] Parsed {len(files)} HTML file(s) -> {len(merged)} unique citing papers.")
    return list(merged.values())


# =====================================================================
# 模式 2：离线解析 Zotero 导出的 BibTeX (.bib) 或 CSV (.csv)
# =====================================================================
def _parse_bibtex_entries(bib_text: str) -> List[dict]:
    """零外部依赖的 BibTeX 解析器，支持嵌套花括号与引号字段。"""
    entries = []
    # 按 @type{key, 切分
    starts = [m.start() for m in re.finditer(r"@\w+\s*\{", bib_text)]
    for i, st in enumerate(starts):
        chunk = bib_text[st : (starts[i + 1] if i + 1 < len(starts) else len(bib_text))]
        fields: Dict[str, str] = {}
        # 逐字段提取 key = {value} 或 "value" 或数字
        pos = chunk.find(",")
        if pos < 0:
            continue
        body = chunk[pos + 1 :]
        idx = 0
        n = len(body)
        while idx < n:
            m = re.match(r"\s*([A-Za-z0-9_\-]+)\s*=\s*", body[idx:])
            if not m:
                idx += 1
                continue
            fkey = m.group(1).lower()
            idx += m.end()
            if idx >= n:
                break
            ch = body[idx]
            if ch == "{":
                depth = 0
                start_v = idx + 1
                while idx < n:
                    if body[idx] == "{":
                        depth += 1
                    elif body[idx] == "}":
                        depth -= 1
                        if depth == 0:
                            break
                    idx += 1
                val = body[start_v:idx]
                idx += 1
            elif ch == '"':
                start_v = idx + 1
                idx += 1
                while idx < n and not (body[idx] == '"' and body[idx - 1] != "\\"):
                    idx += 1
                val = body[start_v:idx]
                idx += 1
            else:
                m_num = re.match(r"[^,\}\n]+", body[idx:])
                val = m_num.group(0) if m_num else ""
                idx += len(val)
            fields[fkey] = re.sub(r"\s+", " ", val.replace("{", "").replace("}", "")).strip()
        if fields.get("title"):
            entries.append(fields)
    return entries


def load_from_bib_or_csv(path_str: str) -> List[dict]:
    """导入 Zotero 导出的 .bib 或 .csv 施引列表。"""
    p = Path(path_str)
    records = []
    if p.suffix.lower() == ".bib":
        raw_entries = _parse_bibtex_entries(p.read_text(encoding="utf-8", errors="replace"))
        for e in raw_entries:
            au_raw = e.get("author", "")
            authors = []
            for a in re.split(r"\s+and\s+", au_raw, flags=re.I):
                a = a.strip()
                if "," in a:
                    last, first = [x.strip() for x in a.split(",", 1)]
                    a = f"{first} {last}".strip()
                if a:
                    authors.append(a)
            yr_str = e.get("year", "")
            yr = int(re.search(r"\d{4}", yr_str).group(0)) if re.search(r"\d{4}", yr_str) else None
            doi = e.get("doi", "").strip()
            url = e.get("url", "").strip() or (f"https://doi.org/{doi}" if doi else "")
            records.append({
                "title": e["title"],
                "year": yr,
                "venue": e.get("journal") or e.get("booktitle") or e.get("publisher") or "",
                "authors": authors,
                "authors_truncated": False,
                "gs_author_ids": [],
                "doi": doi,
                "paper_url": url,
                "pdf_url": "",
                "gs_snippet": e.get("abstract", ""),
                "source_tag": "Zotero/BibTeX",
            })
    elif p.suffix.lower() == ".csv":
        with open(p, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
                title = (row.get("Title") or row.get("引文名称") or row.get("title") or "").strip()
                if not title:
                    continue
                au_raw = row.get("Author") or row.get("Authors") or row.get("作者姓名") or row.get("author") or ""
                authors = []
                for a in re.split(r"[;；]+", au_raw):
                    a = a.strip()
                    if "," in a and len(a.split(",")) == 2:
                        last, first = [x.strip() for x in a.split(",", 1)]
                        a = f"{first} {last}".strip()
                    if a:
                        authors.append(a)
                yr_raw = str(row.get("Publication Year") or row.get("Year") or row.get("年份") or "")
                yr = int(re.search(r"\d{4}", yr_raw).group(0)) if re.search(r"\d{4}", yr_raw) else None
                doi = (row.get("DOI") or row.get("doi") or "").strip()
                url = (row.get("Url") or row.get("URL") or row.get("原文链接") or "").strip() or (f"https://doi.org/{doi}" if doi else "")
                records.append({
                    "title": title,
                    "year": yr,
                    "venue": (row.get("Publication Title") or row.get("Venue") or row.get("发表期刊/会议名称") or "").strip(),
                    "authors": authors,
                    "authors_truncated": False,
                    "gs_author_ids": [],
                    "doi": doi,
                    "paper_url": url,
                    "pdf_url": "",
                    "gs_snippet": (row.get("Abstract Note") or "").strip(),
                    "source_tag": "Zotero/CSV",
                })
    else:
        raise ValueError(f"Unsupported file format: {p.suffix} (use .bib or .csv)")
    print(f"[gs-bib/csv] Loaded {len(records)} citing papers from {p.name}.")
    return records


# =====================================================================
# 模式 3：官方 SerpApi Google Scholar API（零验证码、每页原子缓存）
# =====================================================================
def fetch_via_serpapi(
    cites_id: str,
    api_key: str,
    cache_dir: Path,
    year_from: Optional[int] = None,
    year_to: Optional[int] = None,
    max_pages: int = 50,
) -> List[dict]:
    """通过 SerpApi google_scholar 接口分页拉取单篇论文的全部施引列表。"""
    cache_dir.mkdir(parents=True, exist_ok=True)
    results: Dict[str, dict] = {}
    start = 0
    num = 20

    for page_idx in range(max_pages):
        params = {
            "engine": "google_scholar",
            "cites": cites_id,
            "num": num,
            "start": start,
            "hl": "en",
            "api_key": api_key,
        }
        if year_from:
            params["as_ylo"] = year_from
        if year_to:
            params["as_yhi"] = year_to

        cache_key = hashlib.sha256(
            json.dumps({k: v for k, v in params.items() if k != "api_key"}, sort_keys=True).encode()
        ).hexdigest()[:16]
        cfile = cache_dir / f"serpapi_{cites_id}_{start}_{cache_key}.json"

        if cfile.exists():
            data = json.loads(cfile.read_text(encoding="utf-8"))
        else:
            r = requests.get("https://serpapi.com/search.json", params=params, timeout=30)
            r.raise_for_status()
            data = r.json()
            if "error" in data:
                raise RuntimeError(f"SerpApi error: {data['error']}")
            tmp = cfile.with_suffix(".tmp")
            tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
            os.replace(tmp, cfile)

        organic = data.get("organic_results", [])
        if not organic:
            break
        for item in organic:
            title = (item.get("title") or "").strip()
            if not title:
                continue
            pub_info = item.get("publication_info", {})
            summary = pub_info.get("summary", "")
            authors = [a.get("name", "").strip() for a in pub_info.get("authors", []) if a.get("name")]
            if not authors and summary:
                au_part = summary.split(" - ")[0]
                authors = [re.sub(r"[…\.]+$", "", x).strip() for x in au_part.split(",") if x.strip()]
            ym = re.search(r"\b(19[5-9]\d|20[0-3]\d)\b", summary)
            yr = int(ym.group(1)) if ym else None
            parts = summary.split(" - ")
            venue = re.sub(r",?\s*\b(19[5-9]\d|20[0-3]\d)\b", "", parts[1]).strip(" ,;-") if len(parts) >= 2 else ""
            pdf_url = ""
            for res in item.get("resources", []):
                if res.get("link"):
                    pdf_url = res["link"]
                    break
            k = norm_title_key(title)
            if k not in results:
                results[k] = {
                    "title": title,
                    "year": yr,
                    "venue": venue,
                    "authors": authors,
                    "authors_truncated": ("…" in summary) or ("..." in summary),
                    "gs_author_ids": [
                        {"name": a.get("name", ""), "gs_user_id": a.get("author_id", "")}
                        for a in pub_info.get("authors", []) if a.get("author_id")
                    ],
                    "paper_url": item.get("link", ""),
                    "pdf_url": pdf_url,
                    "gs_cid": item.get("result_id", ""),
                    "gs_snippet": item.get("snippet", ""),
                    "source_tag": "GoogleScholar(SerpApi)",
                }
        print(f"  [serpapi] page {page_idx+1} (start={start}): +{len(organic)} items (unique={len(results)})")
        if "next" not in data.get("serpapi_pagination", {}):
            break
        start += num
        time.sleep(0.5)

    return list(results.values())


# =====================================================================
# 模式 3B：官方 SearchApi.io Google Scholar API（免手机验证、每页20条、原子缓存）
# =====================================================================
def fetch_via_searchapi(
    cites_id: str,
    api_key: str,
    cache_dir: Path,
    year_from: Optional[int] = None,
    year_to: Optional[int] = None,
    max_pages: int = 50,
) -> Tuple[List[dict], Optional[int]]:
    """
    通过 SearchApi.io google_scholar 接口分页拉取单篇论文的全部施引列表。
    返回: (records, gs_total_results)
    """
    cache_dir.mkdir(parents=True, exist_ok=True)
    results: Dict[str, dict] = {}
    gs_total: Optional[int] = None
    num = 20

    for page_num in range(1, max_pages + 1):
        params = {
            "engine": "google_scholar",
            "cites": str(cites_id),
            "num": num,
            "page": page_num,
            "hl": "en",
        }
        if year_from:
            params["as_ylo"] = year_from
        if year_to:
            params["as_yhi"] = year_to

        cache_key = hashlib.sha256(
            json.dumps(params, sort_keys=True).encode("utf-8")
        ).hexdigest()[:16]
        cfile = cache_dir / f"searchapi_{cites_id}_p{page_num:02d}_{cache_key}.json"

        if cfile.exists():
            data = json.loads(cfile.read_text(encoding="utf-8"))
        else:
            r = requests.get(
                "https://www.searchapi.io/api/v1/search",
                params=params,
                headers={"Authorization": f"Bearer {api_key}", "Accept": "application/json"},
                timeout=45,
            )
            r.raise_for_status()
            data = r.json()
            if "error" in data:
                raise RuntimeError(f"SearchApi error: {data['error']}")
            tmp = cfile.with_suffix(".tmp")
            tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
            os.replace(tmp, cfile)
            time.sleep(0.35)

        if gs_total is None:
            si = data.get("search_information") or {}
            tr = si.get("total_results")
            if isinstance(tr, int):
                gs_total = tr
            elif isinstance(tr, str) and re.search(r"\d+", tr):
                gs_total = int(re.sub(r"[^\d]", "", tr))

        organic = data.get("organic_results") or []
        if not organic:
            break

        for item in organic:
            title = (item.get("title") or "").strip()
            if not title:
                continue
            pub_str = (item.get("publication") or "").strip()
            # SearchApi 常见结构：authors 列表 [{name, id, link}] 或 publication 字符串 "A Author, B Author - Venue, 2025 - publisher"
            au_objs = item.get("authors") or []
            authors = [a.get("name", "").strip() for a in au_objs if isinstance(a, dict) and a.get("name")]
            gs_author_ids = [
                {"name": a.get("name", ""), "gs_user_id": a.get("id", "")}
                for a in au_objs if isinstance(a, dict) and a.get("id")
            ]
            # 同样检查 publication 里的完整作者段（有时部分作者无 GS 主页不在 authors 数组里！）
            pub_parts = [p.strip() for p in re.split(r"\s+-\s+|\s+–\s+", pub_str)] if pub_str else []
            pub_au_raw = pub_parts[0] if pub_parts else ""
            truncated = ("…" in pub_au_raw) or ("..." in pub_au_raw) or ("…" in pub_str)
            if pub_au_raw:
                parsed_pub_aus = [
                    re.sub(r"[…\.]+$", "", x).strip()
                    for x in re.split(r"[,，]+", pub_au_raw)
                    if re.sub(r"[…\.]+$", "", x).strip()
                ]
                if len(parsed_pub_aus) > len(authors):
                    authors = parsed_pub_aus

            ym = re.search(r"\b(19[5-9]\d|20[0-3]\d)\b", pub_str)
            yr = int(ym.group(1)) if ym else None
            venue = ""
            if len(pub_parts) >= 2:
                venue = re.sub(r",?\s*\b(19[5-9]\d|20[0-3]\d)\b", "", pub_parts[1]).strip(" ,;-")
            if not venue and len(pub_parts) >= 3:
                venue = pub_parts[2]

            res_obj = item.get("resource") or {}
            pdf_url = res_obj.get("link", "") if isinstance(res_obj, dict) else ""
            if not pdf_url and isinstance(item.get("resources"), list):
                for ro in item["resources"]:
                    if isinstance(ro, dict) and ro.get("link"):
                        pdf_url = ro["link"]
                        break

            inline = item.get("inline_links") or {}
            cited_by_obj = inline.get("cited_by") or {}

            k = norm_title_key(title)
            if k not in results:
                results[k] = {
                    "title": title,
                    "year": yr,
                    "venue": venue,
                    "authors": authors,
                    "authors_truncated": truncated,
                    "gs_author_ids": gs_author_ids,
                    "paper_url": (item.get("link") or "").strip(),
                    "pdf_url": pdf_url,
                    "gs_cid": (item.get("data_cid") or item.get("result_id") or "").strip(),
                    "gs_snippet": (item.get("snippet") or "").strip(),
                    "gs_publication_raw": pub_str,
                    "gs_cited_by_count": cited_by_obj.get("total") if isinstance(cited_by_obj, dict) else None,
                    "source_tag": "GoogleScholar(SearchApi)",
                }

        print(f"  [searchapi] cites={cites_id} page {page_num}: +{len(organic)} items (unique={len(results)}, gs_total={gs_total})")

        pag = data.get("pagination") or {}
        if not pag.get("next"):
            break

    return list(results.values()), gs_total


# =====================================================================
# 模式 4：可见本地浏览器采集（学习 CitationMap：人类在环手动验证 + 原子缓存）
# =====================================================================
def _is_captcha_or_block(html: str, current_url: str) -> str:
    """区分正常页 / 需要人工验证(captcha) / 临时访问阻断(block)。绝不尝试绕过。"""
    soup = BeautifulSoup(html, "html.parser")
    if soup.select_one(
        'form[action*="/sorry"], .g-recaptcha, .h-captcha, '
        'iframe[src*="recaptcha"], input[name="captcha"]'
    ):
        return "captcha"
    if urlparse(current_url).path.startswith("/sorry"):
        txt = soup.get_text(" ", strip=True).lower()
        if "automated queries" in txt and not soup.select_one("form, iframe"):
            return "block"
        return "captcha"
    for n in soup.select("script, style, .gs_ri"):
        n.decompose()
    txt = soup.get_text(" ", strip=True).lower()
    if any(m in txt for m in ("unusual traffic", "not a robot", "异常流量", "人机身份验证")):
        return "captcha"
    if "automated queries" in txt:
        return "block"
    return "ok"


def _launch_visible_browser():
    """
    参考 CitationMap 的 open_chrome() 设计：
    启动用户本机正常的可见 Chrome 或 Edge 进程，再通过 remote-debugging-port 连接 Selenium。
    仅用于加载页面与暂停等待用户手动完成验证，绝不启用无头或任何反检测绕过。
    """
    try:
        from selenium import webdriver
        from selenium.webdriver.chrome.service import Service as ChromeService
        from selenium.webdriver.edge.service import Service as EdgeService
        from selenium.webdriver.common.selenium_manager import SeleniumManager
    except ImportError as e:
        raise RuntimeError(
            "使用 --gs-mode browser 需要安装 selenium：pip install selenium\n"
            "如果不想安装浏览器驱动，推荐改用 --gs-mode html（浏览器 Ctrl+S 保存网页）或 --gs-mode serpapi。"
        ) from e

    # 优先查找本机已安装的 Chrome，其次 Windows 自带的 Edge
    candidates = [
        ("chrome", [
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        ]),
        ("edge", [
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        ]),
    ]
    chosen_kind, chosen_bin = None, None
    for kind, paths in candidates:
        for bp in paths:
            if os.path.exists(bp):
                chosen_kind, chosen_bin = kind, bp
                break
        if chosen_bin:
            break
    if not chosen_bin:
        raise RuntimeError("未找到本机 Chrome 或 Microsoft Edge，请改用 --gs-mode html / bib / serpapi。")

    profile = tempfile.mkdtemp(prefix="gs_audit_browser_")
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        port = s.getsockname()[1]

    proc = subprocess.Popen(
        [
            chosen_bin,
            f"--user-data-dir={profile}",
            "--remote-debugging-address=127.0.0.1",
            f"--remote-debugging-port={port}",
            "--no-first-run",
            "--no-default-browser-check",
            "about:blank",
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )

    # 等待远程调试端口就绪
    deadline = time.monotonic() + 20
    while time.monotonic() < deadline:
        if proc.poll() is not None:
            shutil.rmtree(profile, ignore_errors=True)
            raise RuntimeError("浏览器窗口提前关闭。")
        try:
            r = requests.get(f"http://127.0.0.1:{port}/json/version", timeout=1)
            if r.status_code == 200:
                break
        except Exception:
            time.sleep(0.25)

    if chosen_kind == "chrome":
        sm = SeleniumManager().binary_paths(["--browser", "chrome", "--browser-path", chosen_bin])
        opts = webdriver.ChromeOptions()
        opts.binary_location = chosen_bin
        opts.debugger_address = f"127.0.0.1:{port}"
        driver = webdriver.Chrome(service=ChromeService(sm["driver_path"]), options=opts)
    else:
        sm = SeleniumManager().binary_paths(["--browser", "edge", "--browser-path", chosen_bin])
        opts = webdriver.EdgeOptions()
        opts.binary_location = chosen_bin
        opts.debugger_address = f"127.0.0.1:{port}"
        driver = webdriver.Edge(service=EdgeService(sm["driver_path"]), options=opts)

    def _cleanup():
        try:
            driver.quit()
        except Exception:
            pass
        try:
            if proc.poll() is None:
                proc.terminate()
                proc.wait(timeout=5)
        except Exception:
            pass
        shutil.rmtree(profile, ignore_errors=True)

    atexit.register(_cleanup)
    return driver, _cleanup


def _load_gs_page_human_in_loop(driver, url: str) -> str:
    """加载一页 Google Scholar；若触发人机验证，暂停并等待用户在可见窗口手动完成后按回车继续。"""
    driver.get(url)
    time.sleep(1.5)
    while True:
        html = driver.page_source
        status = _is_captcha_or_block(html, driver.current_url)
        if status == "ok" and ("gs_res_ccl" in html or "gs_ri" in html):
            return html
        print("\n" + "=" * 64)
        if status == "captcha":
            print("[需要人工验证] Google Scholar 弹出了人机验证页面。")
            print("请在已打开的浏览器窗口中手动完成验证，待论文列表正常显示后，回到终端按回车继续。")
        elif status == "block":
            print("[访问受限] Google 暂时限制了当前网络请求。")
            print("你可以按 Ctrl+C 退出（已抓页面已安全缓存在本地，稍后重跑将从断点续传），")
            print("或在浏览器手动刷新恢复后按回车继续。")
        else:
            print(f"[等待页面就绪] 当前 URL: {driver.current_url}")
            print("请确认浏览器中论文列表已加载完成后按回车继续（或 Ctrl+C 退出）。")
        print("=" * 64)
        input(">>> 完成后按 Enter 继续: ")
        time.sleep(1.0)


def fetch_via_visible_browser(
    gs_cites_url: str,
    cache_dir: Path,
    year_from: Optional[int] = None,
    year_to: Optional[int] = None,
    delay_range: Tuple[float, float] = (3.0, 6.5),
    auto_split_over_950: bool = True,
) -> List[dict]:
    """
    通过可见浏览器逐页抓取单篇论文的 Google Scholar 施引列表（带原子缓存与超 950 引自动按年切片）。
    """
    cache_dir.mkdir(parents=True, exist_ok=True)
    # 若指定年份范围，附加上 as_ylo / as_yhi；同时请求 num=20（若 GS 接受则翻页减半）
    def build_url(base: str, ylo: Optional[int], yhi: Optional[int]) -> str:
        parsed = urlparse(base)
        qs = parse_qs(parsed.query)
        qs["hl"] = ["en"]
        qs["num"] = ["20"]
        if ylo is not None:
            qs["as_ylo"] = [str(ylo)]
        if yhi is not None:
            qs["as_yhi"] = [str(yhi)]
        return f"{parsed.scheme}://{parsed.netloc}{parsed.path}?{urlencode(qs, doseq=True)}"

    driver = None
    cleanup = None

    def ensure_driver():
        nonlocal driver, cleanup
        if driver is None:
            driver, cleanup = _launch_visible_browser()
        return driver

    def crawl_chain(start_url: str) -> Tuple[List[dict], Optional[int]]:
        chain_records = []
        visited = set()
        curr = start_url
        page_num = 1
        first_approx = None
        while curr:
            if curr in visited:
                print(f"  [WARN] Pagination loop detected at {curr}, stopping chain.")
                break
            visited.add(curr)
            ckey = hashlib.sha256(curr.encode("utf-8")).hexdigest()[:20]
            cfile = cache_dir / f"gspage_{ckey}.json"
            if cfile.exists():
                cached = json.loads(cfile.read_text(encoding="utf-8"))
                recs = cached["records"]
                nxt = cached["next_url"]
                if page_num == 1:
                    first_approx = cached.get("approx_total")
                print(f"  [cache] page {page_num}: reused {len(recs)} records.")
            else:
                drv = ensure_driver()
                if page_num > 1:
                    time.sleep(random.uniform(*delay_range))
                print(f"  [browser] page {page_num}: {curr}")
                html = _load_gs_page_human_in_loop(drv, curr)
                recs, nxt, approx = parse_gs_results_html(html, base_url=curr)
                if page_num == 1:
                    first_approx = approx
                tmp = cfile.with_suffix(".tmp")
                tmp.write_text(
                    json.dumps({"url": curr, "records": recs, "next_url": nxt, "approx_total": approx}, ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )
                os.replace(tmp, cfile)
                # 若首页就发现超过 950 条且未切片，立刻上抛给调用方按年份切片
                if page_num == 1 and auto_split_over_950 and year_from is None and year_to is None and (approx or 0) > 950:
                    return recs, approx
            chain_records.extend(recs)
            curr = nxt
            page_num += 1
        return chain_records, first_approx

    try:
        entry_url = build_url(gs_cites_url, year_from, year_to)
        all_recs, approx = crawl_chain(entry_url)
        # 突破 Google Scholar 1,000 条单次展示上限：超过 950 条自动按年份逐年抓取
        if auto_split_over_950 and year_from is None and year_to is None and (approx or 0) > 950:
            cur_year = int(time.strftime("%Y"))
            print(f"[INFO] 检测到约 {approx} 条引用（超过 Google Scholar 单次 1,000 条上限），自动按年份切片抓取...")
            merged: Dict[str, dict] = {norm_title_key(r["title"]): r for r in all_recs}
            # 从当年往前逐年抓取（最多回溯 12 年）
            for yr in range(cur_year, cur_year - 12, -1):
                print(f"  [slice] 抓取年份: {yr}")
                yr_recs, _ = crawl_chain(build_url(gs_cites_url, yr, yr))
                for r in yr_recs:
                    k = norm_title_key(r["title"])
                    if k and k not in merged:
                        merged[k] = r
                if not yr_recs and yr < cur_year - 3:
                    break
            return list(merged.values())

        dedup: Dict[str, dict] = {}
        for r in all_recs:
            k = norm_title_key(r["title"])
            if k and k not in dedup:
                dedup[k] = r
        return list(dedup.values())
    finally:
        if cleanup:
            cleanup()
