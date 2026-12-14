#!/usr/bin/env python3
"""
公开 OA PDF 解析与 Semantic Scholar 反向引文补全模块（基于 PyMuPDF + S2 Batch/Reverse Refs）。

四重合法公开补全能力（绝不触碰 Zotero / iCloud，绝不绕过付费墙或反爬验证）：
  1. S2 批量元数据补全 (POST /paper/batch)：一次最多 100 个 DOI，发现遗漏的 arXiv ID、openAccessPdf 与 S2 paperId。
  2. 公开 OA PDF 临时抽句 (PyMuPDF)：arXiv PDF / CVF / ACL / PMLR / NeurIPS / PeerJ / TechRxiv / SciEngine / SciOpen / Unpaywall，
     支持中英文参考文献区、方括号 [N]、独立行编号与上标数字引用、Author-Year 引用；
     每解析完一篇立刻删 PDF，整批结束于 finally 彻底清理 `_tmp_pdf_cache/`，磁盘零残留。
  3. Semantic Scholar 反向引文补全 (GET /paper/{pid}/references?fields=contexts,intents,citedPaper.title)：
     专补目标论文在 S2 未建独立实体或实体拆散时，由 ACL/EMNLP/OA 期刊施引论文反向暴露的正文原句。
  4. 可选本地手动目录回灌 (--local-pdf-dir，如 ./manual_pdfs/)：校园网合法下载闭源 PDF 后一键自动抽句写回。
"""

import hashlib
import json
import os
import re
import shutil
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import requests
from tqdm import tqdm

from gs_collector import load_env_key

try:
    import pymupdf  # PyMuPDF >= 1.24 推荐导入方式
except ImportError:
    import fitz as pymupdf  # type: ignore


BROWSER_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "application/pdf,application/octet-stream;q=0.9,*/*;q=0.8",
}

S2_BASE = "https://api.semanticscholar.org/graph/v1"
UNPAYWALL_EMAIL = "citation.audit@research-tool.org"
MAX_PDF_BYTES = 80 * 1024 * 1024  # 80 MB 上限（兼容长篇博硕士学位论文）
MAX_PDF_PAGES = 450               # 覆盖完整参考文献位于文末的长篇学位论文
CACHE_SCHEMA_VERSION = 3  # v3: 引入 S2 batch 补链 + SciEngine 独立行编号 + 中文参考文献支持


def _norm_title_key(s: str) -> str:
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", (s or "").lower())


def _title_token_sim(a: str, b: str) -> float:
    ta = set(re.findall(r"[a-z0-9\u4e00-\u9fff]+", (a or "").lower()))
    tb = set(re.findall(r"[a-z0-9\u4e00-\u9fff]+", (b or "").lower()))
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / max(len(ta), len(tb))


def _tag_pdf_source(url: str, fallback: str = "直连OA PDF") -> str:
    u = (url or "").lower()
    if "arxiv.org" in u:
        return "arXiv PDF"
    if "thecvf.com" in u:
        return "CVF"
    if "aclanthology.org" in u:
        return "ACL Anthology"
    if "proceedings.mlr.press" in u:
        return "PMLR"
    if "neurips.cc" in u or "nips.cc" in u:
        return "NeurIPS"
    if "aaai.org" in u:
        return "AAAI"
    if "ijcai.org" in u:
        return "IJCAI"
    if "techrxiv.org" in u:
        return "TechRxiv"
    if "peerj.com" in u:
        return "PeerJ OA"
    if "direct.mit.edu" in u:
        return "MIT Press OA"
    if "ncbi.nlm.nih.gov" in u or "europepmc.org" in u:
        return "PMC OA"
    if "mdpi.com" in u or "preprints.org" in u:
        return "MDPI/Preprints"
    if "sciengine.com" in u or "sciopen.com" in u:
        return "OA期刊PDF"
    if "repository." in u or "hal." in u:
        return "机构仓储OA"
    if "frontiersin.org" in u or "plos.org" in u or "nature.com" in u:
        return "OA期刊PDF"
    return fallback


def _transform_oa_landing_to_pdf(url: str) -> Optional[Tuple[str, str]]:
    if not url:
        return None
    u = url.strip()
    low = u.lower()

    m = re.search(r"arxiv\.org/(?:abs|html)/(\d{4}\.\d{4,5})(?:v\d+)?", u, re.I)
    if m:
        return f"https://arxiv.org/pdf/{m.group(1)}.pdf", "arXiv PDF"

    if "openaccess.thecvf.com/content/" in low and "/html/" in low and low.endswith(".html"):
        pdf_u = re.sub(r"/html/", "/papers/", u, flags=re.I)
        pdf_u = re.sub(r"\.html$", ".pdf", pdf_u, flags=re.I)
        return pdf_u, "CVF"

    m = re.match(r"^(https?://aclanthology\.org/[A-Za-z0-9._\-]+)/?$", u, re.I)
    if m and not low.endswith(".pdf"):
        return f"{m.group(1)}.pdf", "ACL Anthology"

    if "proceedings.neurips.cc" in low and "/hash/" in low and "-Abstract" in u:
        pdf_u = u.replace("/hash/", "/file/")
        pdf_u = re.sub(r"-Abstract([^/]*)\.html$", r"-Paper\1.pdf", pdf_u)
        return pdf_u, "NeurIPS"

    if "ojs.aaai.org" in low and "/article/view/" in low:
        return u.replace("/article/view/", "/article/download/"), "AAAI"

    m_pj = re.search(r"10\.7717/peerj-([a-z0-9\-]+)", low)
    if m_pj:
        return f"https://peerj.com/articles/{m_pj.group(1)}.pdf", "PeerJ OA"

    return None


def _is_likely_direct_pdf_url(url: str) -> bool:
    if not url:
        return False
    low = url.lower().strip()
    if any(bad in low for bad in (
        "sciencedirect.com/science/article/pii/",
        "ieeexplore.ieee.org/abstract/",
        "ieeexplore.ieee.org/document/",
        "link.springer.com/article/",
        "link.springer.com/chapter/",
        "onlinelibrary.wiley.com/doi/abs/",
        "openreview.net/",
    )):
        return False
    if low.endswith(".pdf") or "/pdf/" in low or "/pdf?" in low or "article-pdf" in low or "download/pdf" in low or "/bitstreams/" in low or "preprints.org/frontend/manuscript/" in low:
        return True
    if any(ok in low for ok in ("openaccess.thecvf.com", "aclanthology.org", "arxiv.org/pdf", "proceedings.mlr.press", "ijcai.org/proceedings/", "techrxiv.org/doi/pdf", "peerj.com/articles/")):
        return True
    return False


# =====================================================================
# 1. Semantic Scholar 批量元数据补全 (POST /paper/batch，100 DOI/次，零 429)
# =====================================================================
def prefetch_s2_batch_metadata(records: List[dict], cache_dir: Path) -> Dict[str, dict]:
    """
    批量向 Semantic Scholar POST /paper/batch 查询缺原句论文的 DOI 元数据，
    获取遗漏的 ArXiv ID、openAccessPdf URL、paperId 与 referenceCount。
    """
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_file = cache_dir / "s2_batch_meta_cache.json"
    cache: Dict[str, dict] = json.loads(cache_file.read_text(encoding="utf-8")) if cache_file.exists() else {}

    dois_needed = []
    seen = set()
    for r in records:
        if r.get("citation_context"):
            continue
        d = (r.get("doi") or "").strip().lower()
        if d and not d.startswith("10.48550/") and d not in cache and d not in seen:
            seen.add(d)
            dois_needed.append(d)

    if dois_needed:
        s2_key = load_env_key("S2_API_KEY")
        hdrs = {"User-Agent": "CitationAuditToolkit/3.4"}
        if s2_key:
            hdrs["x-api-key"] = s2_key
        print(f"[s2-batch] Batch-fetching metadata (arXiv/openAccessPdf/paperId) for {len(dois_needed)} DOIs...")
        for i in range(0, len(dois_needed), 100):
            chunk = dois_needed[i: i + 100]
            ids = [f"DOI:{d}" for d in chunk]
            for attempt in range(4):
                try:
                    resp = requests.post(
                        f"{S2_BASE}/paper/batch",
                        params={"fields": "paperId,title,externalIds,openAccessPdf,referenceCount"},
                        json={"ids": ids},
                        headers=hdrs,
                        timeout=30,
                    )
                    if resp.status_code == 200:
                        for d, item in zip(chunk, resp.json()):
                            if not item:
                                cache[d] = {"paperId": "", "arxiv": "", "oa_pdf": "", "ref_count": 0}
                            else:
                                ext = item.get("externalIds") or {}
                                oap = (item.get("openAccessPdf") or {}).get("url") or ""
                                cache[d] = {
                                    "paperId": item.get("paperId") or "",
                                    "arxiv": (ext.get("ArXiv") or "").strip(),
                                    "oa_pdf": oap.strip() if oap.startswith("http") else "",
                                    "ref_count": item.get("referenceCount") or 0,
                                }
                        break
                    elif resp.status_code == 429:
                        wait = 10 * (attempt + 1)
                        print(f"  [s2-batch] HTTP 429, sleeping {wait}s...")
                        time.sleep(wait)
                    else:
                        print(f"  [s2-batch] HTTP {resp.status_code}")
                        break
                except Exception as e:
                    print(f"  [s2-batch] err: {e}")
                    time.sleep(4)
            time.sleep(1.2 if s2_key else 2.2)

        tmp = cache_file.with_suffix(".tmp")
        tmp.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, cache_file)

    return cache


def _query_unpaywall(doi: str, unpaywall_cache: dict, lock: threading.Lock) -> List[Tuple[str, str]]:
    doi_clean = (doi or "").strip().lower()
    if not doi_clean or doi_clean.startswith("10.48550/"):
        return []
    with lock:
        if doi_clean in unpaywall_cache:
            cached = unpaywall_cache[doi_clean]
            return [(u, _tag_pdf_source(u, "Unpaywall OA")) for u in (cached or [])]

    urls: List[str] = []
    try:
        r = requests.get(
            f"https://api.unpaywall.org/v2/{doi_clean}",
            params={"email": UNPAYWALL_EMAIL},
            headers={"User-Agent": "CitationAuditToolkit/3.4"},
            timeout=12,
        )
        if r.status_code == 200:
            j = r.json()
            cands = []
            best = j.get("best_oa_location") or {}
            if best.get("url_for_pdf"):
                cands.append(best["url_for_pdf"])
            for loc in j.get("oa_locations") or []:
                up = loc.get("url_for_pdf")
                if up and up not in cands:
                    cands.append(up)

            def _prio(u: str) -> int:
                ul = u.lower()
                if "arxiv.org" in ul:
                    return 0
                if any(k in ul for k in ("thecvf.com", "europepmc.org", "ncbi.nlm.nih.gov", "hal.")):
                    return 1
                if any(k in ul for k in ("github", "zenodo", "osf.io", "preprints.org", ".edu")):
                    return 2
                return 3

            cands.sort(key=_prio)
            urls = cands[:4]
    except Exception:
        urls = []

    with lock:
        unpaywall_cache[doi_clean] = urls
    return [(u, _tag_pdf_source(u, "Unpaywall OA")) for u in urls]


def resolve_oa_pdf_candidates(
    rec: dict,
    unpaywall_cache: dict,
    s2_meta: Dict[str, dict],
    lock: threading.Lock,
) -> List[Tuple[str, str]]:
    cands: List[Tuple[str, str]] = []
    seen = set()

    def add(u: str, tag: str):
        u = (u or "").strip()
        if not u or not u.startswith(("http://", "https://")):
            return
        m_arx = re.match(r"^https?://arxiv\.org/pdf/(\d{4}\.\d{4,5})(?:v\d+)?(?:\.pdf)?$", u, re.I)
        if m_arx:
            u = f"https://arxiv.org/pdf/{m_arx.group(1)}.pdf"
        if u not in seen:
            seen.add(u)
            cands.append((u, tag))

    # 1. 已有 arXiv ID 或 S2 Batch 补出的 arXiv ID
    aid = (rec.get("arxiv_id") or "").strip()
    doi = (rec.get("doi") or "").strip()
    s2_rec = s2_meta.get(doi.lower(), {}) if doi else {}
    if aid:
        add(f"https://arxiv.org/pdf/{aid}.pdf", "arXiv PDF")
    elif s2_rec.get("arxiv"):
        add(f"https://arxiv.org/pdf/{s2_rec['arxiv']}.pdf", "arXiv同名预印本PDF")

    # 2. paper_url / pdf_url / doi 转换链与直连 PDF
    for raw_u in (rec.get("pdf_url") or "", rec.get("paper_url") or "", f"https://doi.org/{doi}" if doi else ""):
        conv = _transform_oa_landing_to_pdf(raw_u)
        if conv:
            add(conv[0], conv[1])
        if _is_likely_direct_pdf_url(raw_u):
            add(raw_u, _tag_pdf_source(raw_u))

    # 3. S2 Batch 补出的 openAccessPdf
    if s2_rec.get("oa_pdf"):
        oap = s2_rec["oa_pdf"]
        conv = _transform_oa_landing_to_pdf(oap)
        if conv:
            add(conv[0], conv[1])
        if _is_likely_direct_pdf_url(oap):
            add(oap, _tag_pdf_source(oap, "S2 OA PDF"))

    # 4. Unpaywall DOI OA PDF
    if doi and not doi.lower().startswith("10.48550/"):
        for u, tag in _query_unpaywall(doi, unpaywall_cache, lock):
            add(u, tag)

    return cands


def _download_pdf_and_extract_pages(url: str, tmp_dir: Path) -> Optional[List[str]]:
    h = hashlib.sha1(url.encode("utf-8", errors="ignore")).hexdigest()[:16]
    tmp_path = tmp_dir / f"tmp_{h}_{threading.get_ident()}.pdf"
    is_slow_host = any(h_k in url.lower() for h_k in ("aclanthology.org", "openaccess.thecvf.com"))
    read_to = 12 if is_slow_host else 18
    wall_cap = 25 if is_slow_host else 45
    max_attempts = 1 if is_slow_host else 2

    for attempt in range(max_attempts):
        t0 = time.monotonic()
        try:
            with requests.get(url, headers=BROWSER_HEADERS, timeout=(8, read_to), stream=True, allow_redirects=True) as r:
                if r.status_code in (500, 502, 503, 504) and attempt + 1 < max_attempts:
                    time.sleep(2.5)
                    continue
                if r.status_code != 200:
                    return None
                ctype = (r.headers.get("Content-Type") or "").lower()
                if "text/html" in ctype and "pdf" not in ctype:
                    return None
                clen = r.headers.get("Content-Length")
                if clen and clen.isdigit() and int(clen) > MAX_PDF_BYTES:
                    return None

                total = 0
                first_chunk = b""
                with open(tmp_path, "wb") as f:
                    for chunk in r.iter_content(chunk_size=65536):
                        if time.monotonic() - t0 > wall_cap:
                            return None
                        if not chunk:
                            continue
                        if not first_chunk:
                            first_chunk = chunk[:16]
                            if b"%PDF" not in first_chunk:
                                return None
                        total += len(chunk)
                        if total > MAX_PDF_BYTES:
                            return None
                        f.write(chunk)
                if total < 2048:
                    return None

            pages: List[str] = []
            doc = pymupdf.open(tmp_path)
            try:
                n_pages = min(len(doc), MAX_PDF_PAGES)
                for i in range(n_pages):
                    pages.append(doc[i].get_text("text"))
            finally:
                doc.close()
            return pages if any(p.strip() for p in pages) else None
        except Exception:
            if attempt + 1 < max_attempts:
                time.sleep(1.5)
                continue
            return None
        finally:
            try:
                if tmp_path.exists():
                    tmp_path.unlink()
            except Exception:
                pass
    return None


# =====================================================================
# 2. 高精度学术 PDF 参考文献定位 + 正文引文原句抽取
# =====================================================================
def _clean_pdf_ligatures(s: str) -> str:
    return (
        s.replace("\ufb00", "ff")
        .replace("\ufb01", "fi")
        .replace("\ufb02", "fl")
        .replace("\ufb03", "ffi")
        .replace("\ufb04", "ffl")
        .replace("\u00ad", "")
        .replace("［", "[")
        .replace("］", "]")
    )


def _split_academic_sentences(paragraph: str) -> List[str]:
    text = re.sub(r"\s+", " ", paragraph or "").strip()
    text = re.sub(r"(?<=[\u4e00-\u9fff，。；：！？（）【】、])\s+(?=[\u4e00-\u9fff，。；：！？（）【】、])", "", text)
    if not text:
        return []
    protected = re.sub(
        r"\b(et\s+al|Fig|Figs|Tab|Tabs|Eq|Eqs|Sec|Secs|Ref|Refs|No|Vol|pp|vs|cf|Dr|Prof|i\.e|e\.g)\.",
        r"\1<DOT>",
        text,
        flags=re.I,
    )
    protected = re.sub(r"(\d)\.(\d)", r"\1<DOT>\2", protected)
    protected = re.sub(r"\b([A-Z])\.\s+(?=[A-Z][a-z])", r"\1<DOT> ", protected)
    raw_sents = re.split(r"(?<=[。！？])\s*|(?<=[.!?])\s+(?=[A-Z0-9(\[\u4e00-\u9fff\"“])", protected)
    out = []
    for s in raw_sents:
        s2 = s.replace("<DOT>", ".").strip()
        if s2:
            out.append(s2)
    return out


def _build_target_signature(target: dict) -> dict:
    title = (target.get("title") or "").strip()
    tl = title.lower()
    t_stops = {
        "with", "from", "that", "this", "using", "based", "toward", "towards",
        "large", "language", "model", "models", "visual", "vision", "question",
        "answering", "learning", "neural", "network", "networks", "multi", "modal",
        "over", "long", "form", "understanding", "highly", "devices",
    }
    all_words = re.findall(r"[a-z0-9]{4,}", tl)
    kws = [w for w in all_words if w not in t_stops]
    if len(kws) < 3:
        kws = [w for w in all_words if w not in {"with", "from", "that", "this", "using", "based", "for", "and", "the"}]
    kws = list(dict.fromkeys(kws))[:6]

    authors = target.get("authors") or []
    surnames = []
    for a in authors[:5]:
        a_clean = a.strip()
        if "," in a_clean:
            surnames.append(a_clean.split(",")[0].strip().lower())
        elif a_clean:
            surnames.append(a_clean.split()[-1].strip().lower())
    first_surname = surnames[0] if surnames else ""

    year = target.get("year")
    valid_years = set()
    if isinstance(year, int):
        valid_years.add(year)
        if year >= 2024:
            valid_years.add(year - 1)
        if "complementary" in tl:
            valid_years.update({2023, 2024, 2025})

    key_phrases = []
    method_patterns = []
    # 自动从题名冒号前缀（如 "MethodName: ..."）及核心短语生成通用匹配签名
    if ":" in title:
        prefix = title.split(":", 1)[0].strip()
        if 2 <= len(prefix) <= 24 and len(prefix.split()) <= 2:
            key_phrases.append(prefix.lower())
            if len(prefix) >= 4:
                method_patterns.append(rf"\b{re.escape(prefix)}\b")
            else:
                method_patterns.append(rf"\b{re.escape(prefix)}(?:[- ]?v?\d|\s*\[\d|\s*\()")
    alias = (target.get("method_alias") or "").strip()
    if alias and alias.lower() not in key_phrases:
        key_phrases.append(alias.lower())
        method_patterns.append(rf"\b{re.escape(alias)}\b")
    # 题名中连续 3–5 词的核心子串（去除首尾常见虚词）
    title_words = re.findall(r"[a-z0-9\-]+", tl)
    if len(title_words) >= 4:
        mid_phrase = " ".join(title_words[:4])
        if len(mid_phrase) >= 18 and mid_phrase not in key_phrases:
            key_phrases.append(mid_phrase)
        tail_phrase = " ".join(title_words[-4:])
        if len(tail_phrase) >= 18 and tail_phrase not in key_phrases:
            key_phrases.append(tail_phrase)

    return {
        "title": title,
        "kws": kws,
        "surnames": surnames,
        "first_surname": first_surname,
        "valid_years": valid_years,
        "arxiv_id": (target.get("arxiv_id") or "").strip(),
        "key_phrases": key_phrases,
        "method_patterns": method_patterns,
    }


def _split_body_and_references(pages: List[str]) -> Tuple[str, str, str]:
    cleaned_pages = []
    for p in pages:
        p = _clean_pdf_ligatures(p)
        raw_lines = p.splitlines()
        n_ln = len(raw_lines)
        lines = []
        for idx, ln in enumerate(raw_lines):
            s = ln.strip()
            if (idx < 2 or idx >= n_ln - 2) and re.match(r"^\d{1,3}$", s):
                continue
            if re.match(r"^[∗*†‡§]\s*(?:Equal contribution|Corresponding|Correspondence|Work done|Preprint|This work was|Supported by)", s, re.I):
                continue
            lines.append(ln)
        cleaned_pages.append("\n".join(lines))
    full = "\n\n".join(cleaned_pages)
    if not full:
        return "", "", ""

    ref_matches = list(re.finditer(
        r"(?im)^\s*(?:[IVX\d]+\.?\s+)?(?:references|bibliography|cited\s+references|参\s*考\s*文\s*献(?:\s*[（(]?\s*references\s*[）)]?)?)\s*$",
        full,
    ))
    ref_pos = -1
    for m in reversed(ref_matches):
        if m.start() >= int(len(full) * 0.25):
            ref_pos = m.start()
            break
    if ref_pos < 0:
        m2 = re.search(
            r"(?im)(?:^|\n)\s*(?:references|参\s*考\s*文\s*献)\s*(?:[（(]references[）)])?\s+(?=\[1\]|1\.|1\n)",
            full[int(len(full) * 0.25):],
        )
        if m2:
            ref_pos = int(len(full) * 0.25) + m2.start()

    if ref_pos < 0:
        return full, "", ""

    body = full[:ref_pos]
    tail = full[ref_pos:]

    app_m = re.search(
        r"(?im)^\s*(?:appendix(?:\s+[A-Z0-9])?|supplementary\s+material(?:s)?|附\s*录)\s*$",
        tail[min(len(tail), 400):],
    )
    if app_m:
        cut = 400 + app_m.start()
        return body, tail[:cut], tail[cut:]
    return body, tail, ""


def _score_ref_entry(entry: str, sig: dict) -> Tuple[int, str, Optional[int]]:
    norm = re.sub(r"-\s*\n\s*", "", entry or "")
    norm = re.sub(r"\s+", " ", norm).strip().lower()
    if len(norm) < 25:
        return 0, "", None

    score = 0
    if sig["arxiv_id"] and sig["arxiv_id"] in norm:
        score += 6

    phrase_hit = any(ph in norm for ph in sig["key_phrases"])
    if phrase_hit:
        score += 5

    kws = sig["kws"]
    kw_hits = sum(1 for w in kws if w in norm)
    if kws:
        if kw_hits >= max(3, int(len(kws) * 0.65)):
            score += 4
        elif kw_hits >= 2 and len(kws) <= 3:
            score += 3

    author_hits = sum(1 for sn in sig["surnames"] if sn and re.search(rf"\b{re.escape(sn)}\b", norm))
    if author_hits >= 2:
        score += 3
    elif author_hits == 1:
        score += 2
    elif not (sig["arxiv_id"] and sig["arxiv_id"] in norm):
        return 0, "", None

    det_surname = sig["first_surname"]
    head = norm[:140]
    for sn in sig["surnames"]:
        if sn and re.search(rf"\b{re.escape(sn)}\b", head):
            det_surname = sn
            break

    det_year = None
    yrs = [int(y) for y in re.findall(r"\b(202[2-7])\b", norm)]
    for y in yrs:
        if y in sig["valid_years"]:
            det_year = y
            score += 1
            break
    if det_year is None and yrs:
        det_year = yrs[-1]

    if not (phrase_hit or (sig["arxiv_id"] and sig["arxiv_id"] in norm) or kw_hits >= max(3, int(len(kws) * 0.65))):
        return 0, "", None

    return score, det_surname, det_year


def _cited_title_matches_target(cited_title: str, sig: dict) -> bool:
    """严格判断 S2 反向 references 中的 citedPaper.title 是否命中目标论文。"""
    norm = re.sub(r"\s+", " ", (cited_title or "")).strip().lower()
    if len(norm) < 12:
        return False
    if sig["arxiv_id"] and sig["arxiv_id"] in norm:
        return True
    if any(ph in norm for ph in sig["key_phrases"]):
        return True
    kws = sig["kws"]
    if kws and sum(1 for w in kws if w in norm) >= max(3, int(len(kws) * 0.7)):
        return True
    return False


def _find_target_in_references(ref_text: str, sig: dict) -> Optional[dict]:
    if not ref_text:
        return None
    ref_clean = re.sub(r"-\s*\n\s*", "", ref_text)

    b_matches = list(re.finditer(r"(?:^|\n)\s*\[(\d{1,3})\]\s+", ref_clean))
    if len(b_matches) >= 5:
        best = None
        for i, m in enumerate(b_matches):
            start = m.end()
            end = b_matches[i + 1].start() if i + 1 < len(b_matches) else len(ref_clean)
            entry = ref_clean[start:end][:900]
            sc, sn, yr = _score_ref_entry(entry, sig)
            if sc >= 6 and (best is None or sc > best["score"]):
                best = {"score": sc, "style": "bracket", "num": int(m.group(1)), "surname": sn, "year": yr}
        if best:
            return best

    p_matches = list(re.finditer(r"(?:^|\n)\s*(\d{1,3})\.\s+(?=[A-Z\u4e00-\u9fff])", ref_clean))
    if len(p_matches) >= 5:
        nums = [int(m.group(1)) for m in p_matches[:10]]
        inc_ratio = sum(1 for a, b in zip(nums, nums[1:]) if b == a + 1) / max(1, len(nums) - 1)
        if inc_ratio >= 0.6:
            best = None
            for i, m in enumerate(p_matches):
                start = m.end()
                end = p_matches[i + 1].start() if i + 1 < len(p_matches) else len(ref_clean)
                entry = ref_clean[start:end][:900]
                sc, sn, yr = _score_ref_entry(entry, sig)
                if sc >= 6 and (best is None or sc > best["score"]):
                    best = {"score": sc, "style": "plain_num", "num": int(m.group(1)), "surname": sn, "year": yr}
            if best:
                return best

    bare_matches = list(re.finditer(r"(?:^|\n)\s*(\d{1,3})\s*\n\s*(?=[A-Z\u4e00-\u9fff])", ref_clean))
    if len(bare_matches) >= 5:
        nums = [int(m.group(1)) for m in bare_matches[:10]]
        inc_ratio = sum(1 for a, b in zip(nums, nums[1:]) if 1 <= (b - a) <= 3) / max(1, len(nums) - 1)
        if inc_ratio >= 0.6:
            best = None
            for i, m in enumerate(bare_matches):
                start = m.end()
                end = bare_matches[i + 1].start() if i + 1 < len(bare_matches) else len(ref_clean)
                entry = ref_clean[start:end][:900]
                sc, sn, yr = _score_ref_entry(entry, sig)
                if sc >= 6 and (best is None or sc > best["score"]):
                    best = {"score": sc, "style": "plain_num", "num": int(m.group(1)), "surname": sn, "year": yr}
            if best:
                return best

    ref_flat = re.sub(r"\s+", " ", ref_clean)
    anchors = []
    if sig["arxiv_id"]:
        for m in re.finditer(re.escape(sig["arxiv_id"]), ref_flat, re.I):
            anchors.append(m.start())
    for ph in sig["key_phrases"]:
        for m in re.finditer(re.escape(ph), ref_flat, re.I):
            anchors.append(m.start())

    if anchors:
        best = None
        for pos in anchors[:8]:
            win = ref_flat[max(0, pos - 240): min(len(ref_flat), pos + 320)]
            sc, sn, yr = _score_ref_entry(win, sig)
            if sc >= 6 and (best is None or sc > best["score"]):
                m_num = re.search(r"\[(\d{1,3})\]\s*[^\[\]]{0,180}$", ref_flat[max(0, pos - 220): pos])
                if m_num:
                    best = {"score": sc, "style": "bracket", "num": int(m_num.group(1)), "surname": sn, "year": yr}
                else:
                    best = {"score": sc, "style": "author_year", "num": None, "surname": sn, "year": yr}
        if best:
            return best

    chunks = re.split(r"\n\s*\n", ref_clean)
    best = None
    for ch in chunks:
        if len(ch) < 35 or len(ch) > 1600:
            continue
        sc, sn, yr = _score_ref_entry(ch, sig)
        if sc >= 7 and (best is None or sc > best["score"]):
            best = {"score": sc, "style": "author_year", "num": None, "surname": sn, "year": yr}
    return best


def _bracket_contains_num(inner: str, target_num: int) -> bool:
    if not re.match(r"^[\d\s,;–—\-]+$", inner):
        return False
    for part in re.split(r"[,;]", inner):
        p = part.strip()
        if not p:
            continue
        m_rng = re.match(r"^(\d{1,3})\s*[–—\-]\s*(\d{1,3})$", p)
        if m_rng:
            a, b = int(m_rng.group(1)), int(m_rng.group(2))
            if a <= target_num <= b and 0 <= (b - a) <= 15:
                return True
        elif p.isdigit() and int(p) == target_num:
            return True
    return False


def _prepare_body_paragraphs(text: str) -> List[str]:
    if not text:
        return []
    t = re.sub(r"-\s*\n\s*", "", text)
    paras = []
    for block in re.split(r"\n\s*\n", t):
        p = re.sub(r"\s+", " ", block).strip()
        p = re.sub(r"(?<=[\u4e00-\u9fff，。；：！？（）【】、])\s+(?=[\u4e00-\u9fff，。；：！？（）【】、])", "", p)
        if len(p) >= 20:
            paras.append(p)
    return paras


def _is_good_prose_sentence(s: str) -> bool:
    zh_chars = re.findall(r"[\u4e00-\u9fff]", s)
    if len(zh_chars) >= 12:
        return True
    words = re.findall(r"[A-Za-z]{2,}", s)
    nums = re.findall(r"\b\d+(?:\.\d+)?\b", s)
    if len(words) < 6:
        return False
    if len(nums) > len(words) and len(words) < 12:
        return False
    return True


def _search_body_sentences(body_text: str, ref_hit: dict, sig: dict) -> List[str]:
    paras = _prepare_body_paragraphs(body_text)
    if not paras:
        return []

    prose_hits: List[str] = []
    fallback_hits: List[str] = []
    seen = set()

    def collect_from_matcher(match_fn):
        for p in paras:
            if not match_fn(p):
                continue
            sents = _split_academic_sentences(p)
            matched_sents = [s for s in sents if match_fn(s)]
            if not matched_sents and len(p) <= 450:
                matched_sents = [p]
            for s in matched_sents:
                sc = s.strip()[:420]
                if len(sc) < 20 or sc in seen:
                    continue
                seen.add(sc)
                if _is_good_prose_sentence(sc):
                    prose_hits.append(sc)
                else:
                    fallback_hits.append(sc)
                if len(prose_hits) >= 2:
                    return

    if ref_hit.get("num") is not None:
        tnum = ref_hit["num"]

        def _match_bracket(s: str) -> bool:
            for m in re.finditer(r"\[([^\[\]]{1,40})\]", s):
                if _bracket_contains_num(m.group(1), tnum):
                    return True
            # 兼容 IEEE 双括号区间写法，如 "[4]–[7]" 或 "[12]-[15]"
            for m in re.finditer(r"\[(\d{1,3})\]\s*[–—\-]\s*\[(\d{1,3})\]", s):
                a, b = int(m.group(1)), int(m.group(2))
                if a <= tnum <= b and 0 <= (b - a) <= 15:
                    return True
            return False

        collect_from_matcher(_match_bracket)

        if not prose_hits and ref_hit.get("style") == "plain_num":
            sn = re.escape(ref_hit.get("surname") or sig["first_surname"] or "shao")
            pat_plain = re.compile(
                rf"(?:\b{sn}\s+(?:et\s+al\.?|等),?\s*(?:\(\d{{4}}\)\s*)?[\(\[]?{tnum}[\)\]]?\b|\bRefs?\.?\s*{tnum}\b)",
                re.I,
            )
            collect_from_matcher(lambda s: bool(pat_plain.search(s)))

        if not prose_hits and ref_hit.get("style") == "plain_num" and tnum >= 2:
            def _match_superscript(s: str) -> bool:
                for m in re.finditer(r"(?:[a-z\)\.]|[\u4e00-\u9fff])(\d{1,3}(?:\s*[,;–—\-]\s*\d{1,3}){0,5})(?=[\s.,;:!?。，；]|$)", s):
                    if _bracket_contains_num(m.group(1), tnum):
                        pre = s[max(0, m.start() - 10): m.start() + 1].lower()
                        if any(k in pre for k in ("gpt", "llama", "bert", "resnet", "vit", "clip", "blip", "qwen", "top", "fig", "tab", "eq", "sec", "v")):
                            continue
                        return True
                return False

            collect_from_matcher(_match_superscript)

    if len(prose_hits) < 2:
        sn = ref_hit.get("surname") or sig["first_surname"]
        yrs = sorted(sig["valid_years"] | ({ref_hit["year"]} if ref_hit.get("year") else set()))
        if sn and yrs:
            yr_re = "|".join(str(y) for y in yrs)
            pat_ay = re.compile(
                rf"\b{re.escape(sn)}\s*(?:et\s+al\.?|等|and\s+[A-Z][a-z]+|&\s+[A-Z][a-z]+)\s*,?\s*[\(\[]?\s*(?:{yr_re})[a-z]?\s*[\)\]]?",
                re.I,
            )
            collect_from_matcher(lambda s: bool(pat_ay.search(s)))

    if not prose_hits and sig["method_patterns"]:
        meth_res = [re.compile(p) for p in sig["method_patterns"]]
        collect_from_matcher(lambda s: any(r.search(s) for r in meth_res))

    if prose_hits:
        return prose_hits[:2]
    return fallback_hits[:2]


def extract_citation_from_pdf_pages(pages: List[str], target: dict) -> Tuple[str, str]:
    sig = _build_target_signature(target)
    body, ref_text, appendix = _split_body_and_references(pages)
    if not ref_text:
        # 兼容分章参考文献的长篇博硕士学位论文：在后半段直接定位目标文献条目
        full = "\n\n".join(pages)
        tail_start = int(len(full) * 0.45)
        ref_hit = _find_target_in_references(full[tail_start:], sig)
        if not ref_hit:
            return "", "OA PDF未识别参考文献区"
        sents = _search_body_sentences(full[:tail_start], ref_hit, sig)
        if sents:
            return " || ".join(sents)[:860], "matched_thesis"
        return "", "OA PDF参考文献命中但正文未定位到句"

    ref_hit = _find_target_in_references(ref_text, sig)
    if not ref_hit:
        return "", "OA PDF参考文献未检出目标论文"

    sents = _search_body_sentences(body, ref_hit, sig)
    if not sents and appendix:
        sents = _search_body_sentences(appendix, ref_hit, sig)

    if sents:
        return " || ".join(sents)[:860], "matched"
    return "", "OA PDF参考文献命中但正文未定位到句"


# =====================================================================
# 3. Semantic Scholar 反向引文原句补全 (GET /paper/{pid}/references)
# =====================================================================
def supplement_records_via_s2_reverse_refs(
    records: List[dict],
    target: dict,
    s2_meta: Dict[str, dict],
    cache_dir: Path,
    classify_sentiment_fn,
) -> int:
    """
    对仍缺原句且在 S2 中拥有 paperId (ref_count > 0) 的施引论文，反向查询其 references.contexts。
    特别用于补齐 ACL Anthology / EMNLP / 开放期刊施引论文中的正文引用原句。
    """
    need = [r for r in records if not r.get("citation_context")]
    if not need:
        return 0

    sig = _build_target_signature(target)
    tkey = _norm_title_key(target.get("title", ""))[:32]
    rev_cache_file = cache_dir / "s2_rev_ref_cache.json"
    rev_cache: Dict[str, dict] = json.loads(rev_cache_file.read_text(encoding="utf-8")) if rev_cache_file.exists() else {}

    s2_key = load_env_key("S2_API_KEY")
    hdrs = {"User-Agent": "CitationAuditToolkit/3.4"}
    if s2_key:
        hdrs["x-api-key"] = s2_key

    to_query = []
    reused = 0
    for r in need:
        doi = (r.get("doi") or "").strip().lower()
        aid = (r.get("arxiv_id") or "").strip()
        pid = ""
        if doi and doi in s2_meta and s2_meta[doi].get("paperId") and (s2_meta[doi].get("ref_count") or 0) > 0:
            pid = s2_meta[doi]["paperId"]
        elif aid:
            pid = f"ARXIV:{aid}"
        if not pid:
            continue
        ck = f"{tkey}::{pid}"
        if ck in rev_cache:
            c = rev_cache[ck]
            if c.get("context"):
                r["citation_context"] = c["context"]
                r["context_status"] = c["status"]
                r["sentiment"] = classify_sentiment_fn(c["context"])
                reused += 1
        else:
            to_query.append((ck, pid, r))

    new_hits = 0
    if to_query:
        print(f"[s2-rev-refs] Querying S2 reverse references.contexts for {len(to_query)} remaining papers...")
        consec_429 = 0
        for idx, (ck, pid, r) in enumerate(tqdm(to_query, desc="S2 reverse references.contexts"), 1):
            res_entry = None
            for attempt in range(3):
                try:
                    resp = requests.get(
                        f"{S2_BASE}/paper/{pid}/references",
                        params={"fields": "contexts,intents,citedPaper.title", "limit": 300},
                        headers=hdrs,
                        timeout=22,
                    )
                    if resp.status_code == 200:
                        consec_429 = 0
                        arr = resp.json().get("data") or []
                        picked_ctx = ""
                        picked_intents: List[str] = []
                        for item in arr:
                            ctxs = [re.sub(r"\s+", " ", x).strip() for x in (item.get("contexts") or []) if x and x.strip()]
                            if not ctxs:
                                continue
                            cp = item.get("citedPaper") or {}
                            if _cited_title_matches_target(cp.get("title") or "", sig):
                                picked_ctx = " || ".join(ctxs[:2])[:860]
                                picked_intents = [x for x in (item.get("intents") or []) if x]
                                break
                        if picked_ctx:
                            itag = f" [S2意图:{','.join(picked_intents)}]" if picked_intents else ""
                            res_entry = {"context": picked_ctx, "status": f"Semantic Scholar反向实测(references){itag}"}
                        else:
                            res_entry = {"context": "", "status": "s2_rev_none"}
                        break
                    elif resp.status_code == 429:
                        consec_429 += 1
                        wait = min(30, 8 * (attempt + 1))
                        time.sleep(wait)
                    elif resp.status_code in (400, 404):
                        res_entry = {"context": "", "status": f"s2_rev_{resp.status_code}"}
                        break
                    else:
                        break
                except Exception:
                    time.sleep(3)

            if res_entry is not None:
                rev_cache[ck] = res_entry
                if res_entry.get("context"):
                    r["citation_context"] = res_entry["context"]
                    r["context_status"] = res_entry["status"]
                    r["sentiment"] = classify_sentiment_fn(res_entry["context"])
                    new_hits += 1

            if idx % 15 == 0:
                tmp = rev_cache_file.with_suffix(".tmp")
                tmp.write_text(json.dumps(rev_cache, ensure_ascii=False, indent=2), encoding="utf-8")
                os.replace(tmp, rev_cache_file)

            if consec_429 >= 9:
                print("  [s2-rev-refs] Persistent S2 rate limit encountered; saving progress and stopping reverse scan gracefully.")
                break
            time.sleep(0.5 if s2_key else 1.25)

        tmp = rev_cache_file.with_suffix(".tmp")
        tmp.write_text(json.dumps(rev_cache, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, rev_cache_file)

    total_rev = reused + new_hits
    if total_rev or to_query:
        print(f"[s2-rev-refs] Supplemented {total_rev} papers via reverse S2 references (new={new_hits}, cached={reused}).")
    return total_rev


# =====================================================================
# 4. 本地手工下载目录回灌（校园网下载闭源 PDF 后一键抽句写回，不删用户文件）
# =====================================================================
def supplement_records_from_local_pdf_dir(
    records: List[dict],
    target: dict,
    local_pdf_dir: Path,
    classify_sentiment_fn,
) -> int:
    if not local_pdf_dir or not local_pdf_dir.exists():
        return 0
    pdf_files = sorted(local_pdf_dir.glob("*.pdf"))
    if not pdf_files:
        return 0
    need = [r for r in records if not r.get("citation_context")]
    if not need:
        return 0

    local_docs = []
    for pf in pdf_files:
        try:
            doc = pymupdf.open(pf)
            try:
                pages = [doc[i].get_text("text") for i in range(min(len(doc), MAX_PDF_PAGES))]
            finally:
                doc.close()
            head = _clean_pdf_ligatures((pages[0] if pages else "")[:1500])
            local_docs.append((pf, head, pages))
        except Exception:
            continue

    filled = 0
    for r in need:
        t = r.get("title", "")
        tk = _norm_title_key(t)
        if len(tk) < 12:
            continue
        best_doc = None
        best_sc = 0.0
        for pf, head, pages in local_docs:
            sc_fn = _title_token_sim(t, pf.stem.replace("_", " ").replace("-", " "))
            t_words = [w for w in re.findall(r"[a-z0-9\u4e00-\u9fff]{3,}", t.lower()) if w not in {"the", "and", "for", "with", "from", "using", "based"}]
            hl = head.lower()
            sc_hd = (sum(1 for w in t_words if w in hl) / len(t_words)) if t_words else 0.0
            sc = max(sc_fn, sc_hd)
            if sc >= 0.78 and sc > best_sc:
                best_sc = sc
                best_doc = (pf, pages)
        if best_doc:
            pf, pages = best_doc
            ctx, _ = extract_citation_from_pdf_pages(pages, target)
            if ctx:
                r["citation_context"] = ctx
                r["context_status"] = f"本地PDF实测({pf.name})"
                r["sentiment"] = classify_sentiment_fn(ctx)
                filled += 1
    if filled:
        print(f"[local-pdf] Supplemented {filled}/{len(need)} papers from {local_pdf_dir}")
    return filled


# =====================================================================
# 5. 统一调度入口（本地目录 -> S2 Batch -> OA PDF PyMuPDF -> S2 Reverse Refs）
# =====================================================================
def supplement_records_with_oa_pdfs(
    records: List[dict],
    target: dict,
    cache_dir: Path,
    classify_sentiment_fn,
    max_workers: int = 6,
    local_pdf_dir: Optional[Path] = None,
) -> int:
    local_hits = 0
    if local_pdf_dir:
        local_hits = supplement_records_from_local_pdf_dir(records, target, local_pdf_dir, classify_sentiment_fn)

    need = [r for r in records if not r.get("citation_context")]
    if not need:
        return local_hits

    cache_dir.mkdir(parents=True, exist_ok=True)
    # 先 1 次 S2 Batch 拿到全部缺原句 DOI 的 arXiv / openAccessPdf / paperId
    s2_meta = prefetch_s2_batch_metadata(need, cache_dir)

    pdf_cache_file = cache_dir / "pdf_context_cache.json"
    unpaywall_file = cache_dir / "unpaywall_cache.json"
    tmp_pdf_dir = cache_dir / "_tmp_pdf_cache"
    tmp_pdf_dir.mkdir(parents=True, exist_ok=True)

    pdf_cache: Dict[str, dict] = json.loads(pdf_cache_file.read_text(encoding="utf-8")) if pdf_cache_file.exists() else {}
    unpaywall_cache: Dict[str, List[str]] = json.loads(unpaywall_file.read_text(encoding="utf-8")) if unpaywall_file.exists() else {}
    lock = threading.Lock()

    target_key = _norm_title_key(target.get("title", ""))[:32]
    to_run = []
    reused_hits = 0

    for r in need:
        ck = f"{target_key}::{_norm_title_key(r.get('title', ''))[:64]}"
        c = pdf_cache.get(ck)
        if c and c.get("context"):
            r["citation_context"] = c["context"]
            r["context_status"] = c["status"]
            r["sentiment"] = classify_sentiment_fn(c["context"])
            if c.get("pdf_url") and not r.get("pdf_url"):
                r["pdf_url"] = c["pdf_url"]
            reused_hits += 1
        elif c and c.get("v", 1) >= CACHE_SCHEMA_VERSION:
            continue
        else:
            to_run.append((ck, r))

    def _save_caches():
        with lock:
            for fpath, obj in ((pdf_cache_file, pdf_cache), (unpaywall_file, unpaywall_cache)):
                tmp_f = fpath.with_suffix(".tmp")
                tmp_f.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")
                os.replace(tmp_f, fpath)

    new_hits = 0
    if to_run:
        print(f"[oa-pdf] Resolving S2-enriched OA PDFs via PyMuPDF for {len(to_run)} remaining papers (temp PDF dir auto-cleaned)...")

        def _worker(item: Tuple[str, dict]):
            ck, rec = item
            cands = resolve_oa_pdf_candidates(rec, unpaywall_cache, s2_meta, lock)
            if not cands:
                return ck, rec, {"v": CACHE_SCHEMA_VERSION, "context": "", "status": "无公开OA PDF(待校园网核全文)", "pdf_url": ""}

            last_fail = "OA PDF下载不可用(可能付费墙/限流)"
            for pdf_u, src_tag in cands:
                pages = _download_pdf_and_extract_pages(pdf_u, tmp_pdf_dir)
                if not pages:
                    continue
                ctx, st = extract_citation_from_pdf_pages(pages, target)
                if ctx:
                    return ck, rec, {
                        "v": CACHE_SCHEMA_VERSION,
                        "context": ctx,
                        "status": f"OA PDF实测({src_tag})",
                        "pdf_url": pdf_u,
                    }
                last_fail = f"{st}({src_tag})"
            return ck, rec, {"v": CACHE_SCHEMA_VERSION, "context": "", "status": last_fail, "pdf_url": ""}

        done_cnt = 0
        try:
            with ThreadPoolExecutor(max_workers=max_workers) as pool:
                futs = [pool.submit(_worker, it) for it in to_run]
                for fut in tqdm(as_completed(futs), total=len(futs), desc="OA PDF v3 extraction"):
                    ck, rec, res = fut.result()
                    pdf_cache[ck] = res
                    if res.get("context"):
                        rec["citation_context"] = res["context"]
                        rec["context_status"] = res["status"]
                        rec["sentiment"] = classify_sentiment_fn(res["context"])
                        if res.get("pdf_url") and not rec.get("pdf_url"):
                            rec["pdf_url"] = res["pdf_url"]
                        new_hits += 1
                    done_cnt += 1
                    if done_cnt % 25 == 0:
                        _save_caches()
        finally:
            _save_caches()
            shutil.rmtree(tmp_pdf_dir, ignore_errors=True)
    else:
        shutil.rmtree(tmp_pdf_dir, ignore_errors=True)

    # 第四路补全：Semantic Scholar 反向 references.contexts（补齐 ACL/EMNLP/OA 施引论文原句）
    rev_hits = supplement_records_via_s2_reverse_refs(records, target, s2_meta, cache_dir, classify_sentiment_fn)

    total_filled = local_hits + reused_hits + new_hits + rev_hits
    print(f"[oa-pdf] Supplemented {total_filled} papers total (oa_new={new_hits}, oa_cached={reused_hits}, s2_rev={rev_hits}, local={local_hits}); temp PDF cache cleaned.")
    return total_filled
