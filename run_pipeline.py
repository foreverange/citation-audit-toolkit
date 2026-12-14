#!/usr/bin/env python3
"""
单篇论文全量施引核查与高层次学者识别总入口 (run_pipeline.py)

用法示例：
  1) 仅用开放学术数据源（OpenAlex + arXiv 全文 + 官方 IEEE 目录反查），无需 Google Scholar 即可立刻运行：
     python run_pipeline.py --arxiv 1706.03762 --name attention_demo

  2) 融合 Google Scholar（SearchApi.io 官方代理，推荐免验证码）：
     python run_pipeline.py --doi 10.xxxx/example.doi --gs-mode searchapi --gs-cites YOUR_CLUSTER_ID --name my_paper

  3) 融合 Google Scholar（可见浏览器人工过验证 + 断点缓存）+ OpenAlex 补全全作者与全部单位：
     python run_pipeline.py --title "Your Paper Title" \
       --doi 10.xxxx/example.doi --gs-mode browser \
       --gs-url "https://scholar.google.com/scholar?cites=YOUR_CLUSTER_ID" --name my_paper

  4) 融合 SerpApi 官方接口（免验证码）：
     python run_pipeline.py --arxiv 1706.03762 --gs-mode serpapi --gs-cites YOUR_CLUSTER_ID --name my_paper

  5) 融合用户本地浏览器 Ctrl+S 保存的 Google Scholar HTML 文件夹，或 Zotero 导出的 .bib/.csv：
     python run_pipeline.py --arxiv 1706.03762 --gs-mode html --gs-input ./gs_html_folder --name my_paper
     python run_pipeline.py --arxiv 1706.03762 --gs-mode bib  --gs-input ./zotero_export.bib --name my_paper
"""

import argparse
import os
import re
import sys
from pathlib import Path

from build_roster import ROSTER_JSON, export_roster_outputs, merge_rosters
from enrich_and_audit import (
    fetch_openalex_citations,
    merge_gs_and_open_records,
    resolve_target_paper,
    run_enrichment_and_audit,
)
from export_report import export_all_formats
from gs_collector import (
    fetch_via_searchapi,
    fetch_via_serpapi,
    fetch_via_visible_browser,
    load_env_key,
    load_from_bib_or_csv,
    load_from_html_path,
)

BASE_DIR = Path(__file__).resolve().parent


def safe_slug(s: str) -> str:
    s = re.sub(r"[^a-zA-Z0-9\u4e00-\u9fff_\-]+", "_", (s or "paper").strip())
    return s[:48].strip("_") or "paper"


def main():
    ap = argparse.ArgumentParser(description="单篇论文施引全量采集、补全与院士/IEEE/ACM Fellow 核查工具")
    # 目标论文标识
    ap.add_argument("--title", type=str, default="", help="目标论文英文或中文题名")
    ap.add_argument("--doi", type=str, default="", help="目标论文 DOI（如 10.1109/CVPR.2023.00001）")
    ap.add_argument("--arxiv", type=str, default="", help="目标论文 arXiv ID（如 1706.03762）")
    ap.add_argument("--openalex-id", type=str, default="", help="目标论文 OpenAlex Work ID（多个版本用逗号分隔，如 W1,W2）")
    ap.add_argument("--authors", type=str, default="", help="可选：手动补充目标论文作者（逗号分隔），确保自引判定不漏")

    # Google Scholar 采集模式
    ap.add_argument(
        "--gs-mode",
        choices=["none", "browser", "serpapi", "searchapi", "html", "bib"],
        default="none",
        help="Google Scholar 输入模式：none(仅OpenAlex) / browser(可见浏览器手动过验证) / serpapi / searchapi / html / bib",
    )
    ap.add_argument("--gs-url", type=str, default="", help="browser 模式：该论文在 Google Scholar 的 '被引用次数(cites=...)' 链接")
    ap.add_argument("--gs-cites", type=str, default="", help="serpapi/searchapi 模式：Google Scholar cites cluster ID")
    ap.add_argument("--gs-input", type=str, default="", help="html/bib 模式：本地 HTML 文件夹/文件路径或 Zotero .bib/.csv 路径")
    ap.add_argument("--serpapi-key", type=str, default="", help="SerpApi Key（默认读取 SERPAPI_KEY）")
    ap.add_argument("--searchapi-key", type=str, default="", help="SearchApi Key（默认读取 SEARCHAPI_KEY）")
    ap.add_argument("--year-from", type=int, default=None, help="可选：Google Scholar 筛选起始年份")
    ap.add_argument("--year-to", type=int, default=None, help="可选：Google Scholar 筛选截止年份")

    # 核验与输出选项
    ap.add_argument("--name", type=str, default="", help="输出文件前缀名（默认自动取论文简称）")
    ap.add_argument("--out-dir", type=str, default="", help="输出目录（默认 citation_toolkit/outputs/<name>）")
    ap.add_argument("--skip-openalex", action="store_true", help="跳过 OpenAlex 施引拉取（仅用 Google Scholar 输入）")
    ap.add_argument("--skip-fulltext", action="store_true", help="跳过 arXiv HTML 全文引文句抽取（提速）")
    ap.add_argument("--no-live-ieee", action="store_true", help="关闭高影响作者的官方 IEEE Fellows Directory 实时反查")
    args = ap.parse_args()

    if not any([args.title, args.doi, args.arxiv, args.openalex_id]):
        ap.error("请至少提供 --title / --doi / --arxiv / --openalex-id 之一以定位目标论文。")

    # 0. 确保本地权威名单库存在
    if not ROSTER_JSON.exists():
        print("[init] 未检测到本地权威名单库，首次运行自动构建...")
        roster, overrides = merge_rosters(refresh=False)
        export_roster_outputs(roster, overrides)

    # 1. 解析目标论文
    manual_aus = [a.strip() for a in args.authors.split(",") if a.strip()] if args.authors else []
    extra_oa_ids = [x.strip() for x in args.openalex_id.split(",") if x.strip()]
    target = resolve_target_paper(
        title=args.title,
        doi=args.doi,
        arxiv_id=args.arxiv,
        openalex_id=extra_oa_ids[0] if extra_oa_ids else "",
        manual_authors=manual_aus,
    )
    print("\n=== Target Paper ===")
    print("  Title  :", target.get("title"))
    print("  Year   :", target.get("year"))
    print("  DOI    :", target.get("doi") or "—")
    print("  arXiv  :", target.get("arxiv_id") or "—")
    print("  OA ID  :", target.get("openalex_id") or "—")
    print("  Authors:", ", ".join(target.get("authors") or []))

    slug = safe_slug(args.name or target.get("arxiv_id") or target.get("title", "paper")[:32])
    out_dir = Path(args.out_dir) if args.out_dir else (BASE_DIR / "outputs" / slug)
    cache_dir = out_dir / "_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)

    # 2. Google Scholar 采集（如指定）
    gs_records = []
    if args.gs_mode == "browser":
        if not args.gs_url:
            ap.error("--gs-mode browser 需要通过 --gs-url 传入该论文的 Google Scholar 'Cited by (cites=...)' 链接。")
        gs_records = fetch_via_visible_browser(
            args.gs_url,
            cache_dir=cache_dir / "gs_browser",
            year_from=args.year_from,
            year_to=args.year_to,
        )
    elif args.gs_mode == "serpapi":
        key = args.serpapi_key or load_env_key("SERPAPI_KEY")
        if not key or not args.gs_cites:
            ap.error("--gs-mode serpapi 需要提供 --gs-cites 与 --serpapi-key（或 ~/.env 中的 SERPAPI_KEY）。")
        gs_records = fetch_via_serpapi(
            args.gs_cites,
            api_key=key,
            cache_dir=cache_dir / "gs_serpapi",
            year_from=args.year_from,
            year_to=args.year_to,
        )
    elif args.gs_mode == "searchapi":
        key = args.searchapi_key or load_env_key("SEARCHAPI_KEY")
        if not key or not args.gs_cites:
            ap.error("--gs-mode searchapi 需要提供 --gs-cites 与 --searchapi-key（或 ~/.env 中的 SEARCHAPI_KEY）。")
        gs_records, _ = fetch_via_searchapi(
            args.gs_cites,
            api_key=key,
            cache_dir=cache_dir / "gs_searchapi",
            year_from=args.year_from,
            year_to=args.year_to,
        )
    elif args.gs_mode == "html":
        if not args.gs_input:
            ap.error("--gs-mode html 需要通过 --gs-input 指定本地 HTML 文件或文件夹路径。")
        gs_records = load_from_html_path(args.gs_input)
    elif args.gs_mode == "bib":
        if not args.gs_input:
            ap.error("--gs-mode bib 需要通过 --gs-input 指定 Zotero 导出的 .bib 或 .csv 文件路径。")
        gs_records = load_from_bib_or_csv(args.gs_input)

    # 3. OpenAlex 施引拉取（与 Google Scholar 互补融合）
    oa_records = []
    if not args.skip_openalex:
        oa_ids = list(dict.fromkeys(([target["openalex_id"]] if target.get("openalex_id") else []) + extra_oa_ids))
        if oa_ids:
            print(f"\n[openalex] Fetching citing works for {', '.join(oa_ids)}...")
            oa_records = fetch_openalex_citations(oa_ids, cache_file=cache_dir / "openalex_citations.json")
            print(f"[openalex] Retrieved {len(oa_records)} unique citing papers.")
        else:
            print("[WARN] 目标论文未在 OpenAlex 定位到 Work ID，将仅依赖 Google Scholar 输入。")

    records = merge_gs_and_open_records(gs_records, oa_records)
    print(f"\n[merge] Combined unique citing papers: {len(records)} (GS={len(gs_records)}, OpenAlex={len(oa_records)})")
    if not records:
        print("[EXIT] 未获取到任何施引论文，请检查论文标识或网络。")
        sys.exit(0)

    # 4. 补全作者/单位、自引判定、全文引文原句抽取、院士与 Fellow 消歧核验
    records, summary = run_enrichment_and_audit(
        target=target,
        records=records,
        cache_dir=cache_dir,
        extract_fulltext=not args.skip_fulltext,
        live_ieee_check=not args.no_live_ieee,
    )

    # 5. 导出 Excel + CSV + JSON + HTML
    paths = export_all_formats(records, summary, out_dir=out_dir, prefix=slug)
    print("\n=== Pipeline Summary ===")
    print(f"  施引总数       : {summary['total_citing']} (他引 {summary['external_citing']} / 自引 {summary['self_citing']})")
    print(f"  实测正文引文   : {summary['fulltext_extracted']} 篇")
    print(f"  他引中外院士   : {summary['ext_unique_academicians']} 人")
    print(f"  他引 Fellow    : {summary['ext_unique_fellows']} 人")
    print(f"  他引高层次并集 : {summary['ext_unique_union']} 人")
    print(f"  同名待核提示行 : {summary['homonym_alert_rows']} 篇")
    print("  输出文件:")
    for k, v in paths.items():
        print(f"    {k:5s}: {v}")


if __name__ == "__main__":
    main()
