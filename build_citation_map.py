#!/usr/bin/env python3
"""
学术引用地理分布与影响力可视化面板生成器 (build_citation_map.py)

支持直接读取本工具产出的单篇 `*_citations.json` 或多篇汇总 `*_audited.json`，
自动解析施引机构所属国家/地区与经纬度坐标，生成单文件交互式 HTML 学术引用地图与多维影响力看板：
  1. 全球施引地理地图（国家/地区热力着色 + 核心高校/实验室定位气泡 + 仅看高层次学者切换 + 一键导出高清 PNG）
  2. 多维统计面板（年度施引趋势、Top 施引机构、Top 施引期刊/会议、引文情感倾向分布）
  3. 高层次施引学者卡片墙（国际顶级奖项 / 中外院士 / IEEE & ACM Fellow + 原文实测引句 + 一键跳转 Google Scholar / Wikipedia）
  4. 可选 `--png` 导出 300 DPI 静态四联统计图（可直接插入 PPT 或基金申请书）

用法：
  python build_citation_map.py --input examples/sample_citations.json --out examples/sample_citation_map.html
  python build_citation_map.py --input outputs/demo/demo_citations.json --out outputs/demo/demo_map.html --png
"""

import argparse
import json
import re
from collections import Counter, defaultdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple


# 常见世界高校/科研机构精确坐标库: 关键词 -> (规范显示名, ISO-3, 国家中文名, 纬度, 经度)
INSTITUTION_GEO: List[Tuple[str, str, str, str, float, float]] = [
    ("massachusetts institute of technology", "MIT", "USA", "美国", 42.3601, -71.0942),
    ("stanford university", "Stanford University", "USA", "美国", 37.4275, -122.1697),
    ("harvard university", "Harvard University", "USA", "美国", 42.3770, -71.1167),
    ("carnegie mellon", "Carnegie Mellon University", "USA", "美国", 40.4433, -79.9436),
    ("university of california, berkeley", "UC Berkeley", "USA", "美国", 37.8719, -122.2585),
    ("uc berkeley", "UC Berkeley", "USA", "美国", 37.8719, -122.2585),
    ("new york university", "New York University", "USA", "美国", 40.7295, -73.9965),
    ("columbia university", "Columbia University", "USA", "美国", 40.8075, -73.9626),
    ("princeton university", "Princeton University", "USA", "美国", 40.3431, -74.6551),
    ("cornell university", "Cornell University", "USA", "美国", 42.4534, -76.4735),
    ("university of washington", "University of Washington", "USA", "美国", 47.6553, -122.3035),
    ("university of california, los angeles", "UCLA", "USA", "美国", 34.0689, -118.4452),
    ("university of california, san diego", "UC San Diego", "USA", "美国", 32.8801, -117.2340),
    ("uc san diego", "UC San Diego", "USA", "美国", 32.8801, -117.2340),
    ("university of michigan", "University of Michigan", "USA", "美国", 42.2780, -83.7382),
    ("university of illinois", "UIUC", "USA", "美国", 40.1020, -88.2272),
    ("georgia institute of technology", "Georgia Tech", "USA", "美国", 33.7756, -84.3963),
    ("university of texas at austin", "UT Austin", "USA", "美国", 30.2849, -97.7341),
    ("university of pennsylvania", "University of Pennsylvania", "USA", "美国", 39.9522, -75.1932),
    ("johns hopkins", "Johns Hopkins University", "USA", "美国", 39.3299, -76.6205),
    ("california institute of technology", "Caltech", "USA", "美国", 34.1377, -118.1253),
    ("university of southern california", "USC", "USA", "美国", 34.0224, -118.2851),
    ("brown university", "Brown University", "USA", "美国", 41.8268, -71.4025),
    ("university of minnesota", "University of Minnesota", "USA", "美国", 44.9740, -93.2277),
    ("google research", "Google Research", "USA", "美国", 37.4220, -122.0841),
    ("meta ai", "Meta AI", "USA", "美国", 37.4848, -122.1484),
    ("microsoft research", "Microsoft Research", "USA", "美国", 47.6423, -122.1369),
    ("nvidia", "NVIDIA Research", "USA", "美国", 37.3708, -121.9675),
    ("openai", "OpenAI", "USA", "美国", 37.7620, -122.4148),
    ("university of oxford", "University of Oxford", "GBR", "英国", 51.7548, -1.2544),
    ("university of cambridge", "University of Cambridge", "GBR", "英国", 52.2043, 0.1149),
    ("deepmind", "Google DeepMind", "GBR", "英国", 51.5326, -0.1256),
    ("imperial college", "Imperial College London", "GBR", "英国", 51.4988, -0.1749),
    ("university college london", "UCL", "GBR", "英国", 51.5246, -0.1340),
    ("university of edinburgh", "University of Edinburgh", "GBR", "英国", 55.9445, -3.1892),
    ("university of toronto", "University of Toronto", "CAN", "加拿大", 43.6629, -79.3957),
    ("mcgill university", "McGill University", "CAN", "加拿大", 45.5048, -73.5772),
    ("universite de montreal", "Universite de Montreal / Mila", "CAN", "加拿大", 45.5017, -73.6150),
    ("mila", "Mila Quebec AI Institute", "CAN", "加拿大", 45.5307, -73.6134),
    ("university of waterloo", "University of Waterloo", "CAN", "加拿大", 43.4723, -80.5449),
    ("university of british columbia", "UBC", "CAN", "加拿大", 49.2606, -123.2460),
    ("eth zurich", "ETH Zurich", "CHE", "瑞士", 47.3763, 8.5480),
    ("epfl", "EPFL", "CHE", "瑞士", 46.5191, 6.5668),
    ("max planck", "Max Planck Institute", "DEU", "德国", 48.5364, 9.0576),
    ("technical university of munich", "TU Munich", "DEU", "德国", 48.1497, 11.5679),
    ("inria", "Inria", "FRA", "法国", 48.8364, 2.1046),
    ("sorbonne", "Sorbonne University", "FRA", "法国", 48.8473, 2.3574),
    ("university of amsterdam", "University of Amsterdam", "NLD", "荷兰", 52.3558, 4.9557),
    ("delft university", "TU Delft", "NLD", "荷兰", 51.9988, 4.3739),
    ("tsinghua university", "Tsinghua University", "CHN", "中国", 40.0000, 116.3267),
    ("peking university", "Peking University", "CHN", "中国", 39.9869, 116.3059),
    ("zhejiang university", "Zhejiang University", "CHN", "中国", 30.3025, 120.0865),
    ("fudan university", "Fudan University", "CHN", "中国", 31.2989, 121.5015),
    ("shanghai jiao tong", "Shanghai Jiao Tong Univ.", "CHN", "中国", 31.0258, 121.4369),
    ("chinese academy of sciences", "Chinese Academy of Sciences", "CHN", "中国", 39.9820, 116.3320),
    ("university of science and technology of china", "USTC", "CHN", "中国", 31.8428, 117.2692),
    ("nanjing university", "Nanjing University", "CHN", "中国", 32.1145, 118.9585),
    ("wuhan university", "Wuhan University", "CHN", "中国", 30.5363, 114.3643),
    ("harbin institute of technology", "HIT", "CHN", "中国", 45.7432, 126.6326),
    ("sun yat-sen university", "Sun Yat-sen University", "CHN", "中国", 23.0965, 113.2989),
    ("chinese university of hong kong", "CUHK", "CHN", "中国", 22.4196, 114.2068),
    ("hong kong university of science and technology", "HKUST", "CHN", "中国", 22.3364, 114.2655),
    ("university of hong kong", "HKU", "CHN", "中国", 22.2830, 114.1371),
    ("national university of singapore", "NUS", "SGP", "新加坡", 1.2966, 103.7764),
    ("nanyang technological university", "NTU Singapore", "SGP", "新加坡", 1.3483, 103.6831),
    ("university of tokyo", "University of Tokyo", "JPN", "日本", 35.7126, 139.7620),
    ("kyoto university", "Kyoto University", "JPN", "日本", 35.0262, 135.7808),
    ("riken", "RIKEN", "JPN", "日本", 35.7795, 139.6134),
    ("tohoku university", "Tohoku University", "JPN", "日本", 38.2546, 140.8744),
    ("kaist", "KAIST", "KOR", "韩国", 36.3721, 127.3604),
    ("seoul national university", "Seoul National University", "KOR", "韩国", 37.4599, 126.9519),
    ("korea university", "Korea University", "KOR", "韩国", 37.5894, 127.0323),
    ("university of adelaide", "University of Adelaide", "AUS", "澳大利亚", -34.9206, 138.6062),
    ("university of sydney", "University of Sydney", "AUS", "澳大利亚", -33.8886, 151.1873),
    ("australian national university", "ANU", "AUS", "澳大利亚", -35.2777, 149.1185),
    ("university of melbourne", "University of Melbourne", "AUS", "澳大利亚", -37.7983, 144.9610),
    ("university of new south wales", "UNSW Sydney", "AUS", "澳大利亚", -33.9173, 151.2313),
    ("monash university", "Monash University", "AUS", "澳大利亚", -37.9105, 145.1362),
    ("kaust", "KAUST", "SAU", "沙特阿拉伯", 22.3095, 39.1047),
    ("mbzuai", "MBZUAI", "ARE", "阿联酋", 24.4326, 54.6177),
    ("indian institute of technology", "IIT", "IND", "印度", 28.5450, 77.1926),
    ("technion", "Technion", "ISR", "以色列", 32.7775, 35.0217),
    ("hebrew university", "Hebrew University", "ISR", "以色列", 31.7767, 35.1977),
]

# 国家关键词回退映射: (匹配关键词列表, ISO-3, 国家中文名, 纬度, 经度)
COUNTRY_FALLBACK: List[Tuple[List[str], str, str, float, float]] = [
    (["united states", "usa", "u.s.a", "california", "massachusetts", "new york", "texas", "illinois", "michigan", "virginia", "pennsylvania", "maryland", "georgia", "washington", "seattle", "boston", "palo alto", "mountain view"], "USA", "美国", 39.8, -98.5),
    (["china", "beijing", "shanghai", "hangzhou", "shenzhen", "guangzhou", "nanjing", "wuhan", "chengdu", "xi'an", "xian", "hefei", "hong kong", "macau", "taiwan", "taipei", "中国", "北京", "上海", "杭州", "南京", "武汉", "深圳", "香港"], "CHN", "中国", 35.8, 104.2),
    (["united kingdom", "uk", "england", "scotland", "london", "oxford", "cambridge", "edinburgh", "manchester", "warwick"], "GBR", "英国", 54.0, -2.5),
    (["germany", "deutschland", "munich", "berlin", "heidelberg", "aachen", "tubingen", "stuttgart", "bonn", "hamburg"], "DEU", "德国", 51.2, 10.4),
    (["france", "paris", "lyon", "grenoble", "toulouse", "cnrs", "saclay"], "FRA", "法国", 46.6, 2.2),
    (["canada", "toronto", "montreal", "vancouver", "waterloo", "alberta", "ottawa", "quebec"], "CAN", "加拿大", 56.1, -106.3),
    (["australia", "sydney", "melbourne", "adelaide", "brisbane", "canberra", "perth", "deakin"], "AUS", "澳大利亚", -25.3, 133.8),
    (["japan", "tokyo", "kyoto", "osaka", "sendai", "tsukuba", "nagoya", "日本"], "JPN", "日本", 36.2, 138.3),
    (["south korea", "republic of korea", "korea", "seoul", "daejeon", "busan", "postech", "yonsei", "sungkyunkwan"], "KOR", "韩国", 36.5, 127.8),
    (["singapore", "新加坡"], "SGP", "新加坡", 1.35, 103.82),
    (["switzerland", "zurich", "lausanne", "geneva", "lugano", "idsia"], "CHE", "瑞士", 46.8, 8.2),
    (["netherlands", "amsterdam", "delft", "eindhoven", "utrecht", "leiden"], "NLD", "荷兰", 52.1, 5.3),
    (["italy", "rome", "milan", "bologna", "pisa", "turin", "florence", "politecnico"], "ITA", "意大利", 41.9, 12.6),
    (["spain", "madrid", "barcelona", "valencia", "granada"], "ESP", "西班牙", 40.5, -3.7),
    (["sweden", "stockholm", "kth", "uppsala", "chalmers", "lund"], "SWE", "瑞典", 60.1, 18.6),
    (["finland", "helsinki", "aalto", "oulu", "tampere"], "FIN", "芬兰", 61.9, 25.7),
    (["norway", "oslo", "ntnu"], "NOR", "挪威", 60.5, 8.5),
    (["denmark", "copenhagen", "aarhus", "dtu"], "DNK", "丹麦", 56.3, 9.5),
    (["belgium", "leuven", "ghent", "brussels"], "BEL", "比利时", 50.5, 4.5),
    (["austria", "vienna", "graz", "linz"], "AUT", "奥地利", 47.5, 14.5),
    (["poland", "warsaw", "krakow"], "POL", "波兰", 51.9, 19.1),
    (["ireland", "dublin", "trinity college"], "IRL", "爱尔兰", 53.4, -8.2),
    (["portugal", "lisbon", "porto"], "PRT", "葡萄牙", 39.4, -8.2),
    (["greece", "athens", "thessaloniki", "ntua"], "GRC", "希腊", 39.1, 21.8),
    (["turkey", "turkiye", "istanbul", "ankara", "marmara", "metu", "koc university"], "TUR", "土耳其", 38.9, 35.2),
    (["israel", "tel aviv", "jerusalem", "haifa", "weizmann"], "ISR", "以色列", 31.0, 34.9),
    (["india", "bangalore", "bengaluru", "delhi", "mumbai", "hyderabad", "madras", "chennai", "iiit"], "IND", "印度", 20.6, 78.9),
    (["brazil", "sao paulo", "rio de janeiro", "campinas"], "BRA", "巴西", -14.2, -51.9),
    (["saudi arabia", "riyadh", "jeddah", "thuwal"], "SAU", "沙特阿拉伯", 23.9, 45.1),
    (["united arab emirates", "abu dhabi", "dubai", "uae"], "ARE", "阿联酋", 23.4, 53.8),
    (["qatar", "doha", "hbku"], "QAT", "卡塔尔", 25.3, 51.2),
    (["malaysia", "kuala lumpur", "malaya"], "MYS", "马来西亚", 4.2, 101.9),
    (["vietnam", "hanoi", "ho chi minh"], "VNM", "越南", 14.1, 108.3),
    (["thailand", "bangkok", "chulalongkorn"], "THA", "泰国", 15.9, 100.9),
    (["indonesia", "jakarta", "bandung"], "IDN", "印度尼西亚", -0.8, 113.9),
    (["pakistan", "islamabad", "lahore"], "PAK", "巴基斯坦", 30.4, 69.3),
    (["egypt", "cairo", "alexandria"], "EGY", "埃及", 26.8, 30.8),
    (["south africa", "cape town", "johannesburg"], "ZAF", "南非", -30.6, 22.9),
    (["new zealand", "auckland", "wellington", "otago"], "NZL", "新西兰", -40.9, 174.9),
    (["russia", "moscow", "saint petersburg", "skoltech"], "RUS", "俄罗斯", 61.5, 105.3),
    (["mexico", "mexico city", "unam"], "MEX", "墨西哥", 23.6, -102.5),
]


def resolve_affiliation_geo(aff: str) -> Optional[Tuple[str, str, str, float, float]]:
    """将单条机构字符串解析为 (规范机构名, ISO-3, 国家中文名, lat, lon)。"""
    s = (aff or "").strip()
    if not s:
        return None
    low = s.lower()
    for kw, label, iso3, cty, lat, lon in INSTITUTION_GEO:
        if kw in low:
            return (label, iso3, cty, lat, lon)
    for kws, iso3, cty, lat, lon in COUNTRY_FALLBACK:
        for kw in kws:
            if (len(kw) <= 3 and re.search(rf"\b{re.escape(kw)}\b", low)) or (len(kw) > 3 and kw in low):
                short_name = s.split(",")[0].strip()[:48]
                return (short_name, iso3, cty, lat, lon)
    return None


def load_records_from_json(path: Path) -> Tuple[str, List[dict]]:
    """兼容单篇 `*_citations.json` 与多篇 `*_audited.json`。"""
    raw = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(raw, dict) and "papers" in raw:
        all_recs = []
        titles = []
        for p in raw["papers"]:
            pkey = (p.get("config") or {}).get("short_label") or (p.get("config") or {}).get("key") or "Paper"
            titles.append(pkey)
            for r in p.get("records") or []:
                rc = dict(r)
                rc["_target_label"] = pkey
                all_recs.append(rc)
        return " + ".join(titles), all_recs
    if isinstance(raw, dict) and "records" in raw:
        title = (raw.get("summary") or {}).get("target_title") or path.stem
        recs = []
        for r in raw["records"]:
            rc = dict(r)
            rc["_target_label"] = title[:42]
            recs.append(rc)
        return title, recs
    raise ValueError(f"Unsupported JSON format in {path}")


def aggregate_analytics(records: List[dict], external_only: bool = True) -> dict:
    """汇总国家热力、机构坐标气泡、年度趋势、期刊分布、情感占比与高层次学者证据卡片。"""
    country_all = Counter()
    country_vip = Counter()
    country_zh_map: Dict[str, str] = {}
    inst_stats: Dict[str, dict] = {}
    year_ext = Counter()
    year_self = Counter()
    venue_cnt = Counter()
    sent_cnt = Counter()
    vip_cards = []

    total_all = len(records)
    total_ext = 0
    total_ft = 0
    total_pos = 0
    unique_vips = set()

    for r in records:
        is_self = (r.get("self_or_external") == "自引")
        yr = r.get("year")
        if isinstance(yr, int) and 2015 <= yr <= 2030:
            if is_self:
                year_self[yr] += 1
            else:
                year_ext[yr] += 1
        if is_self and external_only:
            continue

        total_ext += 1
        ctx = (r.get("citation_context") or "").strip()
        if ctx:
            total_ft += 1
            sent = r.get("sentiment") or "中性"
            sent_cnt[sent] += 1
            if sent == "正面":
                total_pos += 1
        else:
            sent_cnt["待核实/无公开全文"] += 1

        ven = (r.get("venue") or "").strip()
        if ven and len(ven) >= 3 and "..." not in ven and "…" not in ven and not ven.startswith("http"):
            venue_cnt[ven[:48]] += 1

        is_vip = (
            r.get("has_academician") == "是"
            or r.get("has_fellow") == "是"
            or r.get("has_major_award") == "是"
        )

        # 解析所有机构 -> 国家去重计数（一篇论文在同一国家只记 1 次）与机构去重计数
        seen_iso = set()
        seen_inst = set()
        for aff in (r.get("affiliations") or []):
            g = resolve_affiliation_geo(aff)
            if not g:
                continue
            inst_name, iso3, cty_zh, lat, lon = g
            country_zh_map[iso3] = cty_zh
            if iso3 not in seen_iso:
                seen_iso.add(iso3)
                country_all[iso3] += 1
                if is_vip:
                    country_vip[iso3] += 1
            if inst_name not in seen_inst:
                seen_inst.add(inst_name)
                if inst_name not in inst_stats:
                    inst_stats[inst_name] = {
                        "name": inst_name, "iso3": iso3, "country": cty_zh,
                        "lat": lat, "lon": lon, "count": 0, "vip_count": 0, "sample_titles": [],
                    }
                inst_stats[inst_name]["count"] += 1
                if is_vip:
                    inst_stats[inst_name]["vip_count"] += 1
                if len(inst_stats[inst_name]["sample_titles"]) < 4:
                    inst_stats[inst_name]["sample_titles"].append((r.get("title") or "")[:70])

        if is_vip:
            names = []
            # 优先使用结构化列表（准确去重）；若无则从明细串仅提取含「｜」的学者名段
            for lst_key in ("major_awardees", "academicians", "fellows"):
                for item in (r.get(lst_key) or []):
                    nm = (item.get("name") if isinstance(item, dict) else str(item)).strip()
                    if nm and nm not in names:
                        names.append(nm)
                        unique_vips.add(nm)
            if not names:
                for fld in ("major_award_detail", "academician_detail", "fellow_detail"):
                    val = (r.get(fld) or "").strip()
                    if not val:
                        continue
                    for seg in re.split(r"\s*[;；]\s*(?=[^;；]*｜)", val):
                        if "｜" in seg:
                            nm = seg.split("｜", 1)[0].strip()
                            if nm and nm not in names:
                                names.append(nm)
                                unique_vips.add(nm)
            vip_cards.append({
                "scholars": " / ".join(names[:4]) or ", ".join((r.get("authors") or [])[:3]),
                "major_award": r.get("major_award_detail") or "",
                "academician": r.get("academician_detail") or "",
                "fellow": r.get("fellow_detail") or "",
                "title": r.get("title") or "",
                "year": r.get("year") or "",
                "venue": r.get("venue") or "",
                "target": r.get("_target_label") or "",
                "sentiment": r.get("sentiment") or ("待核实" if not ctx else "中性"),
                "context": ctx[:460],
                "url": r.get("paper_url") or r.get("pdf_url") or "",
                "affiliations": "；".join((r.get("affiliations") or [])[:3]),
            })

    # 按分量排序 VIP 卡片（顶奖 -> 院士 -> Fellow -> 正面优先）
    vip_cards.sort(key=lambda x: (
        0 if x["major_award"] else (1 if x["academician"] else 2),
        0 if x["sentiment"] == "正面" else 1,
        -(int(x["year"]) if str(x["year"]).isdigit() else 0),
    ))

    countries = [
        {"iso3": iso3, "country": country_zh_map.get(iso3, iso3), "all": cnt, "vip": country_vip.get(iso3, 0)}
        for iso3, cnt in country_all.most_common()
    ]
    inst_list = sorted(inst_stats.values(), key=lambda x: (-x["count"], -x["vip_count"], x["name"]))
    years = sorted(set(year_ext.keys()) | set(year_self.keys()))

    return {
        "kpi": {
            "total_all": total_all,
            "total_ext": total_ext,
            "total_self": total_all - total_ext,
            "total_ft": total_ft,
            "total_pos": total_pos,
            "countries_reached": len(countries),
            "institutions_mapped": len(inst_list),
            "unique_vips": len(unique_vips),
            "vip_papers": len(vip_cards),
        },
        "countries": countries,
        "institutions": inst_list[:120],
        "years": [{"year": y, "ext": year_ext.get(y, 0), "self": year_self.get(y, 0)} for y in years],
        "venues": [{"venue": k, "count": v} for k, v in venue_cnt.most_common(15)],
        "sentiments": [{"label": k, "count": v} for k, v in sent_cnt.most_common()],
        "vip_cards": vip_cards[:200],
    }


def render_citation_map_html(title: str, analytics: dict, out_html: Path):
    payload = json.dumps({"title": title, "data": analytics}, ensure_ascii=False).replace("</", "<\\/")
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>学术引用地理分布与影响力看板 — {title}</title>
<script src="https://cdn.plot.ly/plotly-2.35.2.min.js" defer></script>
<style>
  :root {{ --bg:#f4f7fb; --card:#ffffff; --ink:#0f172a; --muted:#5b6472; --line:#dce4ef; --navy:#132f57; --blue:#2563eb; --teal:#0d9488; --gold:#b45309; --green:#15803d; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; font-family:"Microsoft YaHei","PingFang SC",-apple-system,sans-serif; background:var(--bg); color:var(--ink); }}
  .wrap {{ max-width:1440px; margin:0 auto; padding:20px 24px 48px; }}
  .hero {{ background:linear-gradient(135deg,#0f2647,#1e4d8c); color:#fff; border-radius:14px; padding:22px 26px; margin-bottom:16px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px; }}
  .hero h1 {{ margin:0 0 4px; font-size:21px; }}
  .hero p {{ margin:0; font-size:13px; color:#dbeafe; }}
  .kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(160px,1fr)); gap:12px; margin-bottom:16px; }}
  .kpi {{ background:var(--card); border:1px solid var(--line); border-radius:10px; padding:12px 15px; }}
  .kpi .v {{ font-size:23px; font-weight:700; color:var(--navy); }}
  .kpi .l {{ font-size:12px; color:var(--muted); margin-top:2px; }}
  .tabs {{ display:flex; gap:8px; margin-bottom:14px; flex-wrap:wrap; }}
  .tab {{ padding:8px 16px; border-radius:9px; border:1px solid #cbd5e1; background:#fff; cursor:pointer; font-size:13px; font-weight:600; color:#334155; }}
  .tab.active {{ background:var(--navy); color:#fff; border-color:var(--navy); }}
  .panel {{ display:none; }}
  .panel.active {{ display:block; }}
  .card {{ background:var(--card); border:1px solid var(--line); border-radius:12px; padding:16px 18px; margin-bottom:16px; }}
  .card h2 {{ margin:0 0 10px; font-size:16px; color:var(--navy); display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; }}
  .ctrl {{ display:flex; gap:8px; align-items:center; font-size:12px; font-weight:400; }}
  .ctrl button {{ padding:5px 11px; border-radius:6px; border:1px solid #cbd5e1; background:#fff; cursor:pointer; font-size:12px; }}
  .ctrl button.on {{ background:var(--blue); color:#fff; border-color:var(--blue); }}
  #mapBox {{ width:100%; height:520px; }}
  .grid2 {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(460px,1fr)); gap:16px; }}
  .bar-row {{ display:grid; grid-template-columns:190px 1fr 56px; gap:10px; align-items:center; margin:6px 0; font-size:12.5px; }}
  .bar-lbl {{ white-space:nowrap; overflow:hidden; text-overflow:ellipsis; color:#1e293b; }}
  .bar-trk {{ background:#eef2f7; height:12px; border-radius:999px; overflow:hidden; }}
  .bar-fill {{ height:100%; background:linear-gradient(90deg,#2563eb,#0d9488); border-radius:999px; }}
  .bar-num {{ text-align:right; font-weight:700; color:var(--navy); }}
  .cards {{ display:grid; grid-template-columns:repeat(auto-fill,minmax(420px,1fr)); gap:12px; }}
  .vc {{ border:1px solid var(--line); border-radius:10px; padding:13px 15px; background:#fff; }}
  .vc .hd {{ display:flex; justify-content:space-between; gap:8px; align-items:flex-start; margin-bottom:6px; }}
  .vc .snm {{ font-weight:700; color:var(--navy); font-size:14px; }}
  .tag {{ display:inline-block; padding:2px 7px; border-radius:5px; font-size:11px; margin:2px 4px 2px 0; }}
  .t-aw {{ background:#fef3c7; color:#92400e; }}
  .t-ac {{ background:#dcfce7; color:#166534; }}
  .t-fl {{ background:#dbeafe; color:#1e40af; }}
  .t-pos {{ background:#dcfce7; color:#15803d; font-weight:700; }}
  .t-neu {{ background:#f1f5f9; color:#475569; }}
  .quote {{ background:#f8fafc; border-left:3px solid #2563eb; padding:8px 10px; font-size:12.5px; color:#334155; line-height:1.55; margin:8px 0; border-radius:0 6px 6px 0; }}
  .foot {{ font-size:11.5px; color:var(--muted); display:flex; justify-content:space-between; gap:8px; flex-wrap:wrap; }}
  .foot a {{ color:#2563eb; text-decoration:none; margin-left:8px; }}
  .foot a:hover {{ text-decoration:underline; }}
  .fallback-note {{ font-size:12px; color:var(--muted); margin-top:6px; }}
</style>
</head>
<body>
<div class="wrap">
  <div class="hero">
    <div>
      <h1>学术引用地理分布与影响力看板</h1>
      <p id="subTitle"></p>
    </div>
    <div style="font-size:12px;color:#bfdbfe">支持世界热力地图缩放 / 机构气泡定位 / 仅看院士与Fellow切换 / 高清 PNG 导出</div>
  </div>
  <div class="kpis" id="kpis"></div>
  <div class="tabs">
    <button class="tab active" data-t="map">全球施引地图 (Citation Map)</button>
    <button class="tab" data-t="charts">趋势、机构与期刊统计</button>
    <button class="tab" data-t="vips">高层次施引学者证据墙</button>
  </div>

  <div class="panel active" id="p-map">
    <div class="card">
      <h2>
        <span>全球施引国家热力与核心机构定位</span>
        <span class="ctrl">
          <button id="modeAll" class="on">全部他引</button>
          <button id="modeVip">仅院士/Fellow/国际大奖</button>
          <button id="btnPng">导出地图 PNG</button>
        </span>
      </h2>
      <div id="mapBox"></div>
      <div class="fallback-note" id="mapNote">提示：鼠标悬停国家/圆点可查看机构施引量与代表论文；右上角工具栏可直接缩放或保存高清截图（离线无外网时自动退化为下方国家/机构排行条形图）。</div>
    </div>
    <div class="grid2">
      <div class="card"><h2>Top 15 施引国家 / 地区</h2><div id="ctyBars"></div></div>
      <div class="card"><h2>Top 15 核心施引高校 / 科研机构</h2><div id="instBars"></div></div>
    </div>
  </div>

  <div class="panel" id="p-charts">
    <div class="grid2">
      <div class="card"><h2>年度施引趋势（他引 vs 自引）</h2><div id="yearBars"></div></div>
      <div class="card"><h2>实测引文情感倾向分布</h2><div id="sentBars"></div></div>
    </div>
    <div class="card"><h2>Top 15 施引期刊 / 会议</h2><div id="venueBars"></div></div>
  </div>

  <div class="panel" id="p-vips">
    <div class="card">
      <h2>
        <span>高层次施引学者证据卡片</span>
        <span class="ctrl">
          <input id="vipQ" type="text" placeholder="搜索学者 / 单位 / 论文 / 评语..." style="padding:5px 10px;border:1px solid #cbd5e1;border-radius:6px;width:240px;">
          <button id="vipPosOnly">仅看正面评价</button>
        </span>
      </h2>
      <div class="cards" id="vipGrid"></div>
    </div>
  </div>
</div>
<script id="cmap-data" type="application/json">{payload}</script>
<script>
const P = JSON.parse(document.getElementById("cmap-data").textContent);
const D = P.data, K = D.kpi;
document.getElementById("subTitle").textContent = "目标成果：" + P.title;

function esc(s){{ return String(s||"").replace(/[&<>"']/g,c=>({{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}}[c])); }}

const kpiList = [
  ["他引总篇数", K.total_ext + " / " + K.total_all],
  ["覆盖国家 / 地区", K.countries_reached],
  ["已定位施引机构", K.institutions_mapped],
  ["高层次他引学者", K.unique_vips + " 人 (" + K.vip_papers + " 篇)"],
  ["已抽取实测原句", K.total_ft + " (" + (K.total_ext ? Math.round(100*K.total_ft/K.total_ext) : 0) + "%)"],
  ["实测正面评价", K.total_pos + " 篇"],
];
document.getElementById("kpis").innerHTML = kpiList.map(([l,v])=>`<div class="kpi"><div class="v">${{esc(v)}}</div><div class="l">${{esc(l)}}</div></div>`).join("");

function renderBars(elId, items, labelFn, valFn, colorCss){{
  const el = document.getElementById(elId);
  if(!items.length){{ el.innerHTML = '<div style="color:#64748b;font-size:13px">暂无数据</div>'; return; }}
  const mx = Math.max(...items.map(valFn), 1);
  el.innerHTML = items.map(it=>{{
    const v = valFn(it), pct = Math.max(4, Math.round(100*v/mx));
    return `<div class="bar-row"><div class="bar-lbl" title="${{esc(labelFn(it))}}">${{esc(labelFn(it))}}</div><div class="bar-trk"><div class="bar-fill" style="width:${{pct}}%;${{colorCss||''}}"></div></div><div class="bar-num">${{v}}</div></div>`;
  }}).join("");
}}

renderBars("ctyBars", D.countries.slice(0,15), x=>`${{x.country}} (${{x.iso3}})`, x=>x.all);
renderBars("instBars", D.institutions.slice(0,15), x=>`${{x.name}} · ${{x.country}}`, x=>x.count, "background:linear-gradient(90deg,#0d9488,#0284c7)");
renderBars("yearBars", D.years, x=>`${{x.year}} 年（自引 ${{x.self}}）`, x=>x.ext, "background:linear-gradient(90deg,#1d4ed8,#3b82f6)");
renderBars("sentBars", D.sentiments, x=>x.label, x=>x.count, "background:linear-gradient(90deg,#15803d,#22c55e)");
renderBars("venueBars", D.venues, x=>x.venue, x=>x.count, "background:linear-gradient(90deg,#6d28d9,#2563eb)");

let mapMode = "all";
function drawMap(){{
  const box = document.getElementById("mapBox");
  if(typeof Plotly === "undefined"){{
    box.innerHTML = '<div style="padding:36px;text-align:center;color:#475569;background:#f8fafc;border-radius:10px">当前处于纯离线环境，未能加载 Plotly 地图脚本；下方国家与机构分布统计仍可正常查阅。联网打开即可交互缩放全球引用地图。</div>';
    return;
  }}
  const ctys = D.countries.filter(c => (mapMode === "vip" ? c.vip : c.all) > 0);
  const insts = D.institutions.filter(i => (mapMode === "vip" ? i.vip_count : i.count) > 0);
  const choropleth = {{
    type: "choropleth",
    locationmode: "ISO-3",
    locations: ctys.map(c=>c.iso3),
    z: ctys.map(c=>mapMode === "vip" ? c.vip : c.all),
    text: ctys.map(c=>`${{c.country}} (${{c.iso3}})<br>全部他引: ${{c.all}} 篇<br>高层次学者他引: ${{c.vip}} 篇`),
    hoverinfo: "text",
    colorscale: [[0,"#e0f2fe"],[0.35,"#7dd3fc"],[0.7,"#2563eb"],[1,"#1e3a8a"]],
    colorbar: {{ title: mapMode === "vip" ? "高层次施引" : "他引篇数", thickness: 14, len: 0.75 }},
    marker: {{ line: {{ color: "#ffffff", width: 0.7 }} }},
  }};
  const scatter = {{
    type: "scattergeo",
    mode: "markers",
    lat: insts.map(i=>i.lat),
    lon: insts.map(i=>i.lon),
    text: insts.map(i=>`<b>${{i.name}}</b> (${{i.country}})<br>他引: ${{i.count}} 篇 | 高层次学者: ${{i.vip_count}} 篇<br>${{i.sample_titles.slice(0,2).join('<br>')}}`),
    hoverinfo: "text",
    marker: {{
      size: insts.map(i => Math.min(26, 6 + Math.sqrt(mapMode === "vip" ? i.vip_count : i.count) * 4.5)),
      color: mapMode === "vip" ? "#d97706" : "#ef4444",
      opacity: 0.82,
      line: {{ color: "#ffffff", width: 1.2 }},
    }},
  }};
  const layout = {{
    margin: {{ t: 10, b: 10, l: 10, r: 10 }},
    geo: {{
      projection: {{ type: "natural earth" }},
      showframe: false,
      showcoastlines: true,
      coastlinecolor: "#cbd5e1",
      showland: true,
      landcolor: "#f8fafc",
      showocean: true,
      oceancolor: "#eef6ff",
      showcountries: true,
      countrycolor: "#e2e8f0",
    }},
  }};
  Plotly.newPlot(box, [choropleth, scatter], layout, {{ responsive: true, displaylogo: false }});
}}

document.getElementById("modeAll").onclick = () => {{ mapMode="all"; modeAll.classList.add("on"); modeVip.classList.remove("on"); drawMap(); }};
document.getElementById("modeVip").onclick = () => {{ mapMode="vip"; modeVip.classList.add("on"); modeAll.classList.remove("on"); drawMap(); }};
document.getElementById("btnPng").onclick = () => {{
  if(typeof Plotly !== "undefined") Plotly.downloadImage("mapBox", {{ format:"png", width:1600, height:900, scale:2, filename:"citation_world_map" }});
}};

let posOnly = false;
function renderVips(){{
  const q = document.getElementById("vipQ").value.trim().toLowerCase();
  const list = D.vip_cards.filter(c => {{
    if(posOnly && c.sentiment !== "正面") return false;
    if(q && !(c.scholars+" "+c.title+" "+c.affiliations+" "+c.context+" "+c.major_award+" "+c.academician+" "+c.fellow).toLowerCase().includes(q)) return false;
    return true;
  }});
  document.getElementById("vipGrid").innerHTML = list.map(c => {{
    const firstScholar = (c.scholars||"").split(" / ")[0];
    const badges = [];
    if(c.major_award) badges.push(`<span class="tag t-aw">${{esc(c.major_award)}}</span>`);
    if(c.academician) badges.push(`<span class="tag t-ac">${{esc(c.academician)}}</span>`);
    if(c.fellow) badges.push(`<span class="tag t-fl">${{esc(c.fellow)}}</span>`);
    const sCls = c.sentiment === "正面" ? "t-pos" : "t-neu";
    return `<div class="vc">
      <div class="hd"><div class="snm">${{esc(c.scholars)}}</div><span class="tag ${{sCls}}">${{esc(c.sentiment)}}</span></div>
      <div>${{badges.join("")}}</div>
      <div style="font-size:12.5px;margin-top:6px;font-weight:600;color:#1e293b">${{esc(c.title)}}</div>
      <div style="font-size:11.5px;color:#64748b;margin-top:2px">${{esc(c.venue)}} (${{esc(c.year)}}) · ${{esc(c.affiliations)}}</div>
      ${{c.context ? `<div class="quote">${{esc(c.context)}}</div>` : ""}}
      <div class="foot">
        <span>施引目标：${{esc(c.target)}}</span>
        <span>
          <a target="_blank" rel="noopener" href="https://scholar.google.com/citations?view_op=search_authors&mauthors=${{encodeURIComponent(firstScholar)}}">Google Scholar</a>
          <a target="_blank" rel="noopener" href="https://en.wikipedia.org/wiki/Special:Search?search=${{encodeURIComponent(firstScholar)}}">Wikipedia</a>
          ${{c.url ? `<a target="_blank" rel="noopener" href="${{esc(c.url)}}">原文</a>` : ""}}
        </span>
      </div>
    </div>`;
  }}).join("") || '<div style="color:#64748b;font-size:13px">当前筛选条件下无匹配卡片。</div>';
}}

document.getElementById("vipQ").addEventListener("input", renderVips);
document.getElementById("vipPosOnly").onclick = e => {{
  posOnly = !posOnly;
  e.target.classList.toggle("on", posOnly);
  renderVips();
}};

document.querySelectorAll(".tab").forEach(btn => {{
  btn.onclick = () => {{
    document.querySelectorAll(".tab").forEach(b=>b.classList.remove("active"));
    document.querySelectorAll(".panel").forEach(p=>p.classList.remove("active"));
    btn.classList.add("active");
    document.getElementById("p-" + btn.dataset.t).classList.add("active");
    if(btn.dataset.t === "map" && typeof Plotly !== "undefined") Plotly.Plots.resize("mapBox");
  }};
}});

window.addEventListener("load", () => {{ drawMap(); renderVips(); }});
</script>
</body>
</html>"""
    out_html.write_text(html, encoding="utf-8")


def export_static_png(title: str, analytics: dict, out_png: Path):
    """可选导出 300 DPI 四联静态统计图（适合直接插入 PPT / 基金申请书）。"""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False

    fig, axes = plt.subplots(2, 2, figsize=(13.5, 7.6), dpi=220)
    fig.patch.set_facecolor("#FFFFFF")
    fig.suptitle(f"Academic Citation Impact Overview — {title[:96]}", fontsize=12.5, fontweight="bold", color="#132F57", y=0.97)

    # 1. Top 10 Countries
    ax = axes[0, 0]
    ctys = analytics["countries"][:10][::-1]
    if ctys:
        ax.barh([f"{c['country']} ({c['iso3']})" for c in ctys], [c["all"] for c in ctys], color="#2563EB", height=0.65)
    ax.set_title("Top 10 Citing Countries / Regions", fontsize=10.5, fontweight="bold", color="#1E3A5F")
    ax.spines[["top", "right"]].set_visible(False)

    # 2. Top 10 Institutions
    ax = axes[0, 1]
    insts = analytics["institutions"][:10][::-1]
    if insts:
        ax.barh([i["name"][:28] for i in insts], [i["count"] for i in insts], color="#0D9488", height=0.65)
    ax.set_title("Top 10 Citing Institutions", fontsize=10.5, fontweight="bold", color="#1E3A5F")
    ax.spines[["top", "right"]].set_visible(False)

    # 3. Yearly Citations
    ax = axes[1, 0]
    yrs = analytics["years"]
    if yrs:
        xs = [str(y["year"]) for y in yrs]
        ax.bar(xs, [y["ext"] for y in yrs], label="External", color="#1D4ED8", width=0.55)
        ax.bar(xs, [y["self"] for y in yrs], bottom=[y["ext"] for y in yrs], label="Self", color="#94A3B8", width=0.55)
        ax.legend(frameon=False, fontsize=9)
    ax.set_title("Citations by Year (External vs Self)", fontsize=10.5, fontweight="bold", color="#1E3A5F")
    ax.spines[["top", "right"]].set_visible(False)

    # 4. Sentiment Breakdown
    ax = axes[1, 1]
    sents = analytics["sentiments"][:6][::-1]
    if sents:
        cols = ["#15803D" if s["label"] == "正面" else ("#2563EB" if s["label"] == "中性" else "#94A3B8") for s in sents]
        ax.barh([s["label"] for s in sents], [s["count"] for s in sents], color=cols, height=0.55)
    ax.set_title("Extracted Citation Sentiment Distribution", fontsize=10.5, fontweight="bold", color="#1E3A5F")
    ax.spines[["top", "right"]].set_visible(False)

    plt.tight_layout(rect=[0, 0, 1, 0.93])
    fig.savefig(out_png, dpi=220)
    plt.close(fig)


def main():
    ap = argparse.ArgumentParser(description="生成交互式学术引用地理分布地图与多维影响力看板")
    ap.add_argument("--input", required=True, help="输入的 *_citations.json 或 *_audited.json 路径")
    ap.add_argument("--out", default="", help="输出 HTML 路径（默认与输入同目录 *_citation_map.html）")
    ap.add_argument("--include-self", action="store_true", help="是否在地图统计中包含自引（默认仅统计他引）")
    ap.add_argument("--png", action="store_true", help="同时导出静态高清四联统计图 PNG（适合插入 PPT）")
    args = ap.parse_args()

    in_path = Path(args.input)
    out_html = Path(args.out) if args.out else in_path.with_name(in_path.stem + "_citation_map.html")
    title, records = load_records_from_json(in_path)
    analytics = aggregate_analytics(records, external_only=not args.include_self)
    out_html.parent.mkdir(parents=True, exist_ok=True)
    render_citation_map_html(title, analytics, out_html)
    print(f"Saved Citation Map HTML: {out_html} ({out_html.stat().st_size / 1024:.1f} KB)")
    print(f"  Countries={analytics['kpi']['countries_reached']} | Institutions={analytics['kpi']['institutions_mapped']} | VIPs={analytics['kpi']['unique_vips']}")

    if args.png:
        out_png = out_html.with_suffix(".png")
        export_static_png(title, analytics, out_png)
        print(f"Saved Static Impact PNG: {out_png} ({out_png.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
