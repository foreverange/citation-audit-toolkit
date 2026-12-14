#!/usr/bin/env python3
"""
导出单篇论文施引核查结果：规范化 Excel (.xlsx)、CSV、JSON 与离线交互式 HTML 查阅页。
"""

import csv
import json
import re
import time
from pathlib import Path
from typing import List

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

_ILLEGAL_XL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]")


def _xl_clean(val) -> str:
    return _ILLEGAL_XL_RE.sub("", str(val or ""))


DETAIL_HEADERS = [
    "序号",
    "引文名称",
    "发表年份",
    "发表期刊/会议名称",
    "作者姓名",
    "作者单位(列出所有单位)",
    "他引/自引",
    "重叠作者(自引依据)",
    "是否有院士",
    "院士明细(姓名｜头衔｜现单位)",
    "是否有IEEE/ACM Fellow",
    "Fellow明细(姓名｜头衔｜现单位)",
    "是否有顶级国际奖项",
    "顶级国际奖项明细(姓名｜奖项｜现单位)",
    "引文信息(实测原句)",
    "引文获取状态",
    "是否正面",
    "原文链接",
    "PDF链接",
    "数据来源",
    "复核与同名提示",
]


def _record_to_row(idx: int, r: dict) -> List[str]:
    return [_xl_clean(x) for x in [
        str(idx),
        r.get("title", ""),
        str(r.get("year") or ""),
        r.get("venue", ""),
        ", ".join(r.get("authors") or []),
        "；".join(r.get("affiliations") or []),
        r.get("self_or_external", ""),
        r.get("overlap_authors", ""),
        r.get("has_academician", "否"),
        r.get("academician_detail", ""),
        r.get("has_fellow", "否"),
        r.get("fellow_detail", ""),
        r.get("has_major_award", "否"),
        r.get("major_award_detail", ""),
        r.get("citation_context", ""),
        r.get("context_status", ""),
        r.get("sentiment", ""),
        r.get("paper_url", ""),
        r.get("pdf_url", ""),
        " + ".join(r.get("source_tags") or []),
        r.get("verify_notes", ""),
    ]]


def export_all_formats(records: List[dict], summary: dict, out_dir: Path, prefix: str) -> dict:
    """生成 .xlsx、.csv、.json 与离线 .html 查阅视图。"""
    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = out_dir / f"{prefix}_citations.xlsx"
    csv_path = out_dir / f"{prefix}_citations.csv"
    json_path = out_dir / f"{prefix}_citations.json"
    html_path = out_dir / f"{prefix}_viewer.html"

    # 1. JSON
    json_path.write_text(
        json.dumps({"summary": summary, "records": records}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    # 2. CSV
    rows_flat = [_record_to_row(i, r) for i, r in enumerate(records, 1)]
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(DETAIL_HEADERS)
        w.writerows(rows_flat)

    # 3. Excel (.xlsx)
    wb = openpyxl.Workbook()
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(name="Microsoft YaHei", size=10.5, bold=True, color="FFFFFF")
    body_font = Font(name="Microsoft YaHei", size=10)
    self_fill = PatternFill("solid", fgColor="F3F4F6")
    hi_fill = PatternFill("solid", fgColor="EBF8EE")
    warn_fill = PatternFill("solid", fgColor="FFF8DB")

    def style_ws(ws, widths: List[int]):
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 24
        for idx, width in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = width

    # Sheet 1: 核查汇总
    ws1 = wb.active
    ws1.title = "核查汇总"
    ws1.append(["项目", "结果"])
    meta_rows = [
        ("目标论文", summary.get("target_title", "")),
        ("目标论文作者", ", ".join(summary.get("target_authors") or [])),
        ("发表年份 / DOI / arXiv", f"{summary.get('target_year') or ''} | {summary.get('target_doi') or '—'} | {summary.get('target_arxiv') or '—'}"),
        ("生成时间", time.strftime("%Y-%m-%d %H:%M:%S")),
        ("施引论文总数（去重）", summary["total_citing"]),
        ("其中：他引篇数", summary["external_citing"]),
        ("其中：自引篇数（任一作者重叠即自引）", summary["self_citing"]),
        ("已抽取实测正文引文篇数", summary["fulltext_extracted"]),
        ("他引去重中外院士人数", summary["ext_unique_academicians"]),
        ("他引去重 IEEE/ACM Fellow 人数", summary["ext_unique_fellows"]),
        ("他引去重国际顶级奖项得主人数", summary.get("ext_unique_awardees", 0)),
        ("他引去重高层次学者并集人数", summary["ext_unique_union"]),
        ("含同名待核提示篇数", summary["homonym_alert_rows"]),
    ]
    for mr in meta_rows:
        ws1.append(list(mr))
    style_ws(ws1, [34, 84])
    for row in ws1.iter_rows(min_row=2):
        for cell in row:
            cell.font = body_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    # Sheet 2: 他引院士与Fellow名单（含国际顶级奖项）
    ws2 = wb.create_sheet("他引院士与Fellow名单")
    ws2.append(["序号", "学者姓名", "国际顶级奖项", "院士头衔", "IEEE/ACM Fellow头衔", "现工作单位", "核验方式", "施引篇数", "代表施引论文"])
    for idx, sc in enumerate(summary.get("ext_high_tier_scholars") or [], 1):
        ws2.append([
            idx,
            sc["name"],
            sc.get("major_awards", ""),
            sc["acad_titles"],
            sc["fellow_titles"],
            sc["affiliation"],
            sc["verify"],
            len(sc["papers"]),
            " ； ".join(sc["papers"][:3]),
        ])
    style_ws(ws2, [8, 24, 40, 34, 28, 36, 18, 10, 62])
    for row in ws2.iter_rows(min_row=2):
        for cell in row:
            cell.font = body_font
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    # Sheet 3: 全部施引明细
    ws3 = wb.create_sheet("全部施引明细")
    ws3.append(DETAIL_HEADERS)
    for row_vals, rec in zip(rows_flat, records):
        ws3.append(row_vals)
        cur_row = ws3.max_row
        fill = None
        if rec.get("self_or_external") == "自引":
            fill = self_fill
        elif rec.get("academicians") or rec.get("fellows") or rec.get("major_awardees"):
            fill = hi_fill
        elif rec.get("homonym_alerts"):
            fill = warn_fill
        for cell in ws3[cur_row]:
            cell.font = body_font
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                cell.fill = fill
    style_ws(ws3, [7, 42, 9, 24, 34, 40, 10, 18, 10, 34, 12, 34, 12, 38, 48, 22, 16, 30, 30, 18, 34])
    wb.save(xlsx_path)

    # 4. 离线交互式 HTML 查阅视图
    _write_offline_html(records, summary, rows_flat, html_path)

    return {
        "xlsx": str(xlsx_path),
        "csv": str(csv_path),
        "json": str(json_path),
        "html": str(html_path),
    }


def _write_offline_html(records: List[dict], summary: dict, rows_flat: List[List[str]], html_path: Path):
    payload = {
        "summary": summary,
        "headers": DETAIL_HEADERS,
        "rows": [
            {
                "vals": vals,
                "is_self": r.get("self_or_external") == "自引",
                "has_acad": bool(r.get("academicians")),
                "has_fellow": bool(r.get("fellows")),
                "has_alert": bool(r.get("homonym_alerts")),
                "has_ctx": bool(r.get("citation_context")),
            }
            for vals, r in zip(rows_flat, records)
        ],
    }
    json_str = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")

    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{summary.get('target_title', '单篇论文施引核查')} — 施引核查视图</title>
<style>
  :root {{ --bg:#f6f8fa; --card:#fff; --border:#d8dee4; --text:#1f2328; --muted:#59636e; --primary:#0969da; --ok:#1a7f37; --ok-bg:#dafbe1; --warn:#9a6700; --warn-bg:#fff8c5; --err:#cf222e; --err-bg:#ffebe9; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; font-family:"Microsoft YaHei","PingFang SC",-apple-system,sans-serif; background:var(--bg); color:var(--text); font-size:13.5px; line-height:1.5; }}
  header {{ background:#fff; border-bottom:1px solid var(--border); padding:14px 22px; position:sticky; top:0; z-index:20; }}
  h1 {{ margin:0 0 4px; font-size:17px; }}
  .meta {{ font-size:12px; color:var(--muted); }}
  main {{ max-width:1680px; margin:0 auto; padding:18px 22px 44px; }}
  .kpi-grid {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(170px,1fr)); gap:10px; margin-bottom:16px; }}
  .kpi {{ background:var(--card); border:1px solid var(--border); border-radius:8px; padding:12px 14px; border-left:4px solid var(--primary); }}
  .kpi.ok {{ border-left-color:var(--ok); }}
  .kpi.warn {{ border-left-color:#d4a72c; }}
  .kpi .lbl {{ font-size:12px; color:var(--muted); }}
  .kpi .val {{ font-size:22px; font-weight:700; margin-top:2px; }}
  .card {{ background:var(--card); border:1px solid var(--border); border-radius:8px; padding:15px 18px; margin-bottom:16px; }}
  .card h2 {{ margin:0 0 10px; font-size:15px; }}
  .toolbar {{ display:flex; flex-wrap:wrap; gap:8px; align-items:center; margin-bottom:10px; }}
  .search-box {{ padding:7px 11px; border:1px solid var(--border); border-radius:6px; width:340px; max-width:100%; font-size:13px; }}
  .chip {{ border:1px solid var(--border); background:#fff; padding:5px 10px; border-radius:16px; font-size:12px; cursor:pointer; }}
  .chip.active {{ background:var(--primary); color:#fff; border-color:var(--primary); }}
  .btn {{ padding:6px 12px; border:1px solid var(--border); background:#fff; border-radius:6px; font-size:12.5px; cursor:pointer; font-weight:600; }}
  .btn-primary {{ background:var(--primary); color:#fff; border-color:var(--primary); }}
  .table-wrap {{ overflow:auto; max-height:72vh; border:1px solid var(--border); border-radius:6px; }}
  table {{ width:100%; border-collapse:collapse; font-size:12.5px; background:#fff; }}
  thead th {{ background:#f6f8fa; position:sticky; top:0; z-index:2; text-align:left; padding:8px 10px; border-bottom:1px solid var(--border); white-space:nowrap; }}
  tbody td {{ padding:7px 10px; border-bottom:1px solid #eaeef2; vertical-align:top; max-width:340px; word-break:break-word; }}
  tr.row-hi {{ background:#f2fbf4; }}
  tr.row-self {{ background:#f6f8fa; color:#57606a; }}
  tr.row-warn {{ background:#fffdf0; }}
  .badge {{ display:inline-block; padding:1px 6px; border-radius:4px; font-size:11px; font-weight:600; }}
  .badge.ok {{ background:var(--ok-bg); color:var(--ok); }}
  .badge.warn {{ background:var(--warn-bg); color:var(--warn); }}
  .badge.err {{ background:var(--err-bg); color:var(--err); }}
  a {{ color:var(--primary); text-decoration:none; }}
  a:hover {{ text-decoration:underline; }}
</style>
</head>
<body>
<header>
  <h1 id="title"></h1>
  <div class="meta" id="meta"></div>
</header>
<main>
  <div class="kpi-grid" id="kpis"></div>
  <div class="card">
    <h2>他引院士与 IEEE/ACM Fellow 汇总名单（已自动排除自引）</h2>
    <div class="table-wrap" style="max-height:360px;">
      <table>
        <thead><tr><th>#</th><th>学者姓名</th><th>院士头衔</th><th>IEEE/ACM Fellow</th><th>现工作单位</th><th>核验方式</th><th>施引篇数</th><th>代表施引论文</th></tr></thead>
        <tbody id="scholar-body"></tbody>
      </table>
    </div>
  </div>
  <div class="card">
    <h2>全部施引论文明细（<span id="match-count"></span>）</h2>
    <div class="toolbar">
      <input id="q-input" class="search-box" placeholder="搜索题名、作者、单位、院士/Fellow、引文原句...">
      <span id="chips" style="display:contents;"></span>
      <button class="btn btn-primary" onclick="exportFilteredCSV()">导出当前 CSV</button>
    </div>
    <div class="table-wrap">
      <table>
        <thead id="detail-head"></thead>
        <tbody id="detail-body"></tbody>
      </table>
    </div>
  </div>
</main>
<script>
const DATA = {json_str};
let state = {{ q: "", filter: "all" }};
let composing = false;
let currentFiltered = [];

function esc(s) {{
  return String(s ?? "").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
}}
function fmt(v) {{
  const s = String(v ?? "");
  if (/^https?:\\/\\/\\S+$/i.test(s.trim())) {{
    const u = s.trim();
    return `<a href="${{esc(u)}}" target="_blank" rel="noopener">${{esc(u)}}</a>`;
  }}
  return esc(s);
}}

function init() {{
  const s = DATA.summary;
  document.getElementById("title").textContent = "施引核查视图：" + (s.target_title || "");
  document.getElementById("meta").textContent =
    `目标作者：${{(s.target_authors || []).join(", ")}} | 年份：${{s.target_year || "—"}} | DOI：${{s.target_doi || "—"}} | arXiv：${{s.target_arxiv || "—"}}`;

  document.getElementById("kpis").innerHTML = `
    <div class="kpi"><div class="lbl">施引论文总数</div><div class="val">${{s.total_citing}}</div></div>
    <div class="kpi ok"><div class="lbl">他引 / 自引</div><div class="val">${{s.external_citing}} / ${{s.self_citing}}</div></div>
    <div class="kpi ok"><div class="lbl">他引中外院士</div><div class="val">${{s.ext_unique_academicians}}</div></div>
    <div class="kpi ok"><div class="lbl">他引 IEEE/ACM Fellow</div><div class="val">${{s.ext_unique_fellows}}</div></div>
    <div class="kpi ok"><div class="lbl">他引高层次并集</div><div class="val">${{s.ext_unique_union}}</div></div>
    <div class="kpi"><div class="lbl">实测抽取原文引句</div><div class="val">${{s.fulltext_extracted}}</div></div>
    <div class="kpi warn"><div class="lbl">同名待核提示行</div><div class="val">${{s.homonym_alert_rows}}</div></div>
  `;

  const scs = s.ext_high_tier_scholars || [];
  document.getElementById("scholar-body").innerHTML = scs.length
    ? scs.map((x, i) => `<tr>
        <td>${{i+1}}</td><td><strong>${{esc(x.name)}}</strong></td><td>${{esc(x.acad_titles)}}</td>
        <td>${{esc(x.fellow_titles)}}</td><td>${{esc(x.affiliation)}}</td>
        <td><span class="badge ok">${{esc(x.verify)}}</span></td><td>${{x.papers.length}}</td>
        <td>${{esc(x.papers.slice(0,3).join(" ； "))}}</td>
      </tr>`).join("")
    : '<tr><td colspan="8" style="text-align:center;color:#666;padding:18px;">暂无已核实他引院士或 Fellow</td></tr>';

  document.getElementById("detail-head").innerHTML =
    "<tr>" + DATA.headers.map(h => `<th>${{esc(h)}}</th>`).join("") + "</tr>";

  const inp = document.getElementById("q-input");
  inp.addEventListener("compositionstart", () => composing = true);
  inp.addEventListener("compositionend", e => {{ composing = false; state.q = e.target.value; renderTable(); }});
  inp.addEventListener("input", e => {{ if (!composing) {{ state.q = e.target.value; renderTable(); }} }});
  renderTable();
}}

function setFilter(f) {{
  state.filter = f;
  renderTable();
}}

function renderTable() {{
  const chipDefs = [
    ["all", `全部 (${{DATA.rows.length}})`],
    ["ext_hi", "他引院士/Fellow"],
    ["acad", "含院士"],
    ["fellow", "含Fellow"],
    ["ext", "仅他引"],
    ["self", "仅自引"],
    ["ctx", "已抽实测引文"],
    ["alert", "同名待核"],
  ];
  document.getElementById("chips").innerHTML = chipDefs.map(([k, lbl]) =>
    `<button class="chip ${{state.filter===k?'active':''}}" onclick="setFilter('${{k}}')">${{lbl}}</button>`
  ).join("");

  const q = state.q.trim().toLowerCase();
  currentFiltered = DATA.rows.filter(r => {{
    if (state.filter === "ext_hi" && (r.is_self || (!r.has_acad && !r.has_fellow))) return false;
    if (state.filter === "acad" && !r.has_acad) return false;
    if (state.filter === "fellow" && !r.has_fellow) return false;
    if (state.filter === "ext" && r.is_self) return false;
    if (state.filter === "self" && !r.is_self) return false;
    if (state.filter === "ctx" && !r.has_ctx) return false;
    if (state.filter === "alert" && !r.has_alert) return false;
    if (q && !r.vals.join(" ").toLowerCase().includes(q)) return false;
    return true;
  }});

  document.getElementById("match-count").textContent = `${{currentFiltered.length}} / ${{DATA.rows.length}} 篇`;
  document.getElementById("detail-body").innerHTML = currentFiltered.length
    ? currentFiltered.map(r => {{
        const cls = r.is_self ? "row-self" : ((r.has_acad || r.has_fellow) ? "row-hi" : (r.has_alert ? "row-warn" : ""));
        return `<tr class="${{cls}}">${{r.vals.map(v => `<td>${{fmt(v)}}</td>`).join("")}}</tr>`;
      }}).join("")
    : `<tr><td colspan="${{DATA.headers.length}}" style="text-align:center;color:#666;padding:24px;">无匹配记录</td></tr>`;
}}

function exportFilteredCSV() {{
  const escCsv = v => '"' + String(v ?? "").replace(/"/g, '""') + '"';
  const lines = [DATA.headers.map(escCsv).join(",")];
  for (const r of currentFiltered) lines.push(r.vals.map(escCsv).join(","));
  const blob = new Blob(["\\uFEFF" + lines.join("\\n")], {{ type: "text/csv;charset=utf-8;" }});
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "citations_filtered.csv";
  a.click();
}}

init();
</script>
</body>
</html>"""
    html_path.write_text(html_doc, encoding="utf-8")
