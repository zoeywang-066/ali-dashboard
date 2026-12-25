#!/usr/bin/env python3
"""
阿里投放数据 Dashboard Generator
用法: python3 generate_dashboard.py
更新数据后重新运行即可刷新看板
"""

import html as html_lib
import html.parser as html_parser
import json
import re
import subprocess
import sys
from datetime import datetime, timedelta
from collections import defaultdict
from pathlib import Path

DOWNLOADS    = Path.home() / "Downloads"
REPO_DIR     = Path.home() / "ali-dashboard"
OUTPUT_FILE  = str(REPO_DIR / "index.html")
XLSX_FILE    = DOWNLOADS / "aliexpress_moloco_compaign_data.xlsx"
CSV_FILE     = DOWNLOADS / "aliexpress_moloco_compaign_data.csv"
NUMBERS_FILE = DOWNLOADS / "阿里投放数据.numbers"
SUPPLEMENTAL_XLSX_GLOB = "AE合作Moloco分campaign明细-*.xlsx"
SHEET_NAME   = "最新"
REPLACEMENT_SHEET_NAME = "代替"
HISTORY_FILE = REPO_DIR / "data" / "ae_history_20251001_20260111.csv"
HISTORY_START = "20251001"
HISTORY_END   = "20260111"
FORECAST_DIR = Path.home() / "ali-analysis" / "roi-forecast"
FORECAST_RUNNER = FORECAST_DIR / "run_daily.sh"
FORECAST_PAGE = FORECAST_DIR / "web" / "index.html"
REBATE_SNAPSHOT_FILE = REPO_DIR / "data" / "rebate_monitor_snapshot.json"
REBATE_MONITOR_PAUSED = False
ROI_FORECAST_PAUSED = False


def refresh_forecast():
    """用最新客户数据重跑预测；失败时保留上一版预测，不中断主看板。"""
    if ROI_FORECAST_PAUSED:
        print("  (ROI / DAC 预测已暂停：沿用现有预测快照)")
        return
    if "--skip-forecast" in sys.argv:
        print("  (--skip-forecast：沿用现有预测快照)")
        return
    if not FORECAST_RUNNER.exists():
        print(f"  [警告] 未找到预测更新脚本，沿用现有快照: {FORECAST_RUNNER}")
        return

    print("  正在用最新客户数据校正 ROI / DAC 预测...")
    result = subprocess.run(
        [str(FORECAST_RUNNER)],
        cwd=str(FORECAST_DIR),
        text=True,
        capture_output=True,
    )
    if result.returncode == 0:
        print("  ✓ ROI / DAC 预测已自动校正")
        return

    details = (result.stderr or result.stdout or "未知错误").strip().splitlines()
    tail = " | ".join(details[-3:]) if details else "未知错误"
    print(f"  [警告] 预测刷新失败，主看板将沿用上一版预测: {tail}")


def load_forecast_srcdoc():
    """读取自包含预测页，并调整为适合嵌入主看板的样式。"""
    if not FORECAST_PAGE.exists():
        page = """<!doctype html><html lang="zh-CN"><meta charset="utf-8">
<style>body{font:14px -apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;color:#64748b;padding:32px}</style>
<body>预测数据尚未生成，请先运行看板更新。</body></html>"""
    else:
        page = FORECAST_PAGE.read_text(encoding="utf-8")
        embedded_style = """
<style id="embedded-dashboard-style">
  :root{--blue:#4c46d8;--ink:#19273d;--muted:#586b82;--border:#dfe5ef}
  html,body{background:#f4f6fa!important;min-height:0}
  .filterbar{padding:0;border:0;background:none}
  .kpis{gap:0;background:white;border:1px solid var(--border);border-radius:8px;padding:15px 0}
  .kpi{border:0;min-height:0;padding:0 16px;border-radius:0}
  .kpi+.kpi{border-left:1px solid var(--border)}
  .kpi-note{margin-top:3px}
  .table-head{align-items:center;padding:10px 14px}
  .table-head h3{margin-right:auto}
  .table-head input{border-radius:6px;padding:6px 9px;font-size:12px;border:1px solid #cfd8e6}
  .download{border:1px solid var(--border);width:32px;height:32px;border-radius:6px;cursor:pointer;background:white}
  .download:before{display:block;content:"";background:var(--blue);width:16px;height:16px;margin:auto;mask:url(https://cdn.jsdelivr.net/npm/lucide-static@0.468.0/icons/download.svg) center/contain no-repeat}
  .download:disabled{opacity:.4}
  .table-scroll{max-height:370px}
  .table-scroll table{font-size:13px;border-collapse:separate;border-spacing:0}
  .table-scroll :is(th,td){padding:9px 10px}
  .table-scroll :is(th,td):nth-child(4){max-width:230px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .table-scroll :is(th,td):nth-child(2){position:sticky;left:0;background:#f5f7ff;font-weight:600}
  .table-scroll :is(th,td):nth-child(3):not(.num){position:sticky;left:58px;background:#f5f7ff}
  .table-scroll :is(th,td):nth-child(2){min-width:58px}
  #countryTable td:nth-child(6),#campaignTable td:nth-child(7),#dacTable td:nth-child(9){color:var(--blue);font-weight:600}
  .no-matches{text-align:center;padding:24px;color:var(--muted)}
  .section-title h2{font-size:16px}
  .chart{min-height:0}
  .section{margin-top:20px}
  .topbar{display:none!important}
  .page{width:100%!important;max-width:none!important;padding:0 0 48px!important}
</style>
"""
        page = page.replace("</head>", embedded_style + "</head>", 1)
    return html_lib.escape(page, quote=True)

# ─── 数据过滤 ────────────────────────────────────────────────────────────────
def is_other_channel(name):
    """剔除其他渠道（criteo）和脏数据行。保留 copy of * 等仍属 Moloco 数据的项。"""
    if not name:
        return True
    if name in ("campaign_name", "campaign_namedsp"):
        return True
    if "criteo" in name.lower():
        return True
    return False

# ─── 分类 & 名称 ─────────────────────────────────────────────────────────────
COUNTRY_ALIASES = {
    "AUS": "AU",
}

def normalize_country_label(label):
    s = str(label or "").strip().upper()
    if not s:
        return s
    parts = []
    for raw_part in s.split("/"):
        part = re.sub(r"^\d+\s*[-_]\s*", "", raw_part.strip())
        if part:
            parts.append(COUNTRY_ALIASES.get(part, part))
    deduped = []
    for p in parts:
        if p not in deduped:
            deduped.append(p)
    return "/".join(deduped)

def classify(name, geo=None):
    if not name: return ("country", "未知")
    if re.search(r'\bJBP\b|JBP品牌', name, re.IGNORECASE):
        return ("project", "JBP")
    if "EU10"    in name: return ("project", "EU10")
    if "海托"    in name: return ("project", "海托")
    if "欧洲本地" in name: return ("project", "欧洲本地")
    if re.search(r'Synapse[_\s]+全托', name, re.IGNORECASE):
        return ("project", "Synapse_全托")
    # A purchase objective immediately after "app" does not identify a country.
    if re.search(r'android[_\s]app[_\s]purchase(?:[_\s]|$)', name, re.IGNORECASE):
        return ("country", "多国未拆分")
    m = re.search(r'[Aa]ndroid[_\s][Aa]pp[_\s]([A-Z]{1,5}(?:/[A-Z]{1,5})?)', name, re.IGNORECASE)
    if m: return ("country", normalize_country_label(m.group(1)))
    m = re.search(r'全托[_\s]([A-Z]{1,5})(?:[_\s]|$)', name, re.IGNORECASE)
    if m: return ("country", normalize_country_label(m.group(1)))
    if geo:
        g = normalize_country_label(geo)
        if g and g not in ("-", "NAN", "NONE", "未匹配"):
            return ("country", g)
    return ("country", "OTHER")

def extract_country(name, geo=None):
    """Extract the actual delivery country without project-level grouping."""
    campaign_name = str(name or "")
    m = re.search(
        r'(?:android|ios)[_\s]+app[_\s]+'
        r'(?:(?:EU10|others)[_\s]+)?'
        r'([A-Z]{2,5}(?:/[A-Z]{2,5})?)(?:[_\s]|$)',
        campaign_name,
        re.IGNORECASE,
    )
    if m:
        return normalize_country_label(m.group(1))
    m = re.search(r'全托[_\s]([A-Z]{1,5})(?:[_\s]|$)', campaign_name, re.IGNORECASE)
    if m:
        return normalize_country_label(m.group(1))
    if geo:
        country = normalize_country_label(geo)
        if country and country not in ("-", "NAN", "NONE", "未匹配"):
            return country
    return "OTHER"

def short_name(name):
    for pfx in ("AliExpress_moloco_rmkt_rta_", "AliExpress_moloco_rmkt_null_"):
        if name.startswith(pfx): name = name[len(pfx):]
    for sfx in ("_RE_null",):
        if name.endswith(sfx): name = name[:-len(sfx)]
    name = re.sub(r'^[Aa]ndroid[_][Aa]pp[_]', '', name)
    return name.strip("_")

# ─── 读取 ────────────────────────────────────────────────────────────────────
def load_data():
    # 优先读取 xlsx，其次 csv，最后回落到 Numbers
    if XLSX_FILE.exists():
        primary_path = XLSX_FILE
        records = _load_xlsx(XLSX_FILE)
    elif CSV_FILE.exists():
        primary_path = CSV_FILE
        records = _load_csv(CSV_FILE)
    elif NUMBERS_FILE.exists():
        primary_path = NUMBERS_FILE
        records = _load_numbers(NUMBERS_FILE)
    else:
        print(f"错误：找不到数据文件\n  {XLSX_FILE}\n  {CSV_FILE}\n  {NUMBERS_FILE}")
        sys.exit(1)

    sources = [(primary_path.stat().st_mtime, primary_path.name, records)]
    supplemental_files = sorted(DOWNLOADS.glob(SUPPLEMENTAL_XLSX_GLOB))
    for supplemental_path in supplemental_files:
        supplemental_records = _load_xlsx(supplemental_path)
        sources.append((supplemental_path.stat().st_mtime, supplemental_path.name, supplemental_records))

    # A newly downloaded master workbook supersedes older rolling detail files.
    records = []
    for _, source_name, source_records in sorted(sources, key=lambda source: (source[0], source[1])):
        before_merge = len(records)
        records = _merge_records(records, source_records)
        source_dates = sorted({r["ds"] for r in source_records})
        print(
            f"  按更新时间合并: {source_name} · "
            f"{source_dates[0] if source_dates else '?'}~"
            f"{source_dates[-1] if source_dates else '?'} · "
            f"{before_merge}+{len(source_records)}→{len(records)} 行"
        )

    current_count = len(records)
    if HISTORY_FILE.exists():
        history_records = _load_history_csv(HISTORY_FILE, HISTORY_START, HISTORY_END)
        records = _merge_records(history_records, records)
        print(f"  合并历史 AE数据: +{len(history_records)} 行历史, 当前下载 {current_count} 行, 合并后 {len(records)} 行")
    else:
        print(f"  未找到历史 AE数据文件，跳过: {HISTORY_FILE}")

    records = _apply_moloco_local_spend(records)

    before = len(records)
    excluded = {r["name"] for r in records if is_other_channel(r["name"])}
    records = [r for r in records if not is_other_channel(r["name"])]
    if excluded:
        print(f"  过滤其他渠道(criteo)+脏数据: -{before - len(records)} 行 ({len(excluded)} 个 campaign)")
    return records

# 已知表头关键词集合（用于数据行污染检测）
HEADER_KEYWORDS = {
    "ds", "统计时间", "campaign_name", "campaign_namedsp", "campaign_id",
    "花费", "cost", "costdsp", "costdsp返点后", "24h_dac", "session_dac", "session_dau", "dac成本",
    "24h-gmv", "24h-gmvroi", "24h_gmvroi", "24hgmvroi", "24hdac成本", "sess-gmvroi",
}

def _norm_col(name):
    return re.sub(r"[\s_\-]+", "", str(name or "").strip().lower())

def _find_col(cm, candidates):
    """按原始表头或规范化表头查列，兼容空格/下划线/连字符变化。"""
    if not candidates:
        return None
    norm_map = {_norm_col(k): v for k, v in cm.items()}
    for cand in candidates:
        if cand in cm:
            return cm[cand]
        idx = norm_map.get(_norm_col(cand))
        if idx is not None:
            return idx
    return None

def _to_float(v):
    try:
        if v is None:
            return None
        s = str(v).strip().replace(",", "")
        if s in ("", "-", "nan", "NaN", "None", "NONE"):
            return None
        return float(s)
    except Exception:
        return None

def _merge_records(*record_sets):
    """Merge sources while preserving multi-country detail rows within each source."""
    merged = []

    def identity(record):
        cid = str(record.get("cid") or "").strip()
        name = str(record.get("name") or "").strip()
        return (record.get("ds"), f"cid:{cid}" if cid else f"name:{name}")

    for records in record_sets:
        incoming = list(records)
        incoming_keys = {identity(record) for record in incoming}
        if incoming_keys:
            merged = [record for record in merged if identity(record) not in incoming_keys]
        merged.extend(incoming)
    return merged

def _resolve_gmv_roi_cols(raw, h_i, end_i, cm, spend_i):
    """每个数据段独立识别 GMV/ROI 列，防止同一 sheet 中表头位置变化或错位。"""
    gmv_names = [
        "24h成交额",
        "24h_gmv", "24h-gmv", "24hgmv", "gmv24", "gmv_24h",
        "24h-gmvroi", "24h_gmvroi", "24h GMV",
    ]
    roi_names = [
        "24h成交额ROI",
        "24h-gmvroi", "24h_gmvroi", "24h_roi", "24hroi", "roi24",
        "sess-gmvroi", "sess_gmvroi", "session_gmvroi", "商业roi",
    ]
    gmv_candidates = []
    roi_candidates = []
    for name in gmv_names:
        idx = _find_col(cm, [name])
        if idx is not None and (name, idx) not in gmv_candidates:
            gmv_candidates.append((name, idx))
    for name in roi_names:
        idx = _find_col(cm, [name])
        if idx is not None and (name, idx) not in roi_candidates:
            roi_candidates.append((name, idx))

    def _tf_local(v):
        try:
            if v is None:
                return None
            s = str(v).strip().replace(",", "")
            if s in ("", "-", "nan", "None"):
                return None
            return float(s)
        except Exception:
            return None

    def _cell(row, idx):
        if idx is None or idx >= len(row):
            return None
        return _tf_local(row.iloc[idx])

    best = None
    sample_end = min(end_i, h_i + 101)
    for gmv_name, gmv_i in gmv_candidates:
        for roi_name, roi_i in roi_candidates:
            if gmv_i == roi_i:
                continue
            errors = []
            for row_i in range(h_i + 1, sample_end):
                row = raw.iloc[row_i]
                ds_raw = str(row.iloc[0]).strip().split(".")[0]
                if not ds_raw.isdigit() or len(ds_raw) != 8:
                    continue
                spend = _cell(row, spend_i)
                gmv = _cell(row, gmv_i)
                roi = _cell(row, roi_i)
                if not spend or spend <= 0 or gmv is None or roi is None or roi <= 0:
                    continue
                calc_roi = gmv / spend
                if calc_roi <= 0:
                    continue
                errors.append(abs(calc_roi - roi) / max(abs(roi), 0.01))
            if len(errors) < 3:
                continue
            errors.sort()
            median_err = errors[len(errors) // 2]
            score = (median_err, -len(errors))
            if best is None or score < best["score"]:
                best = {
                    "gmv_i": gmv_i, "roi_i": roi_i,
                    "gmv_name": gmv_name, "roi_name": roi_name,
                    "score": score, "median_err": median_err,
                    "n": len(errors),
                }

    if best and best["median_err"] <= 0.08:
        return best["gmv_i"], best["roi_i"], best

    gmv_i = _find_col(cm, ["24h成交额", "24h_gmv", "24h-gmv", "24hgmv", "gmv24"])
    roi_i = _find_col(cm, ["24h成交额ROI", "24h-gmvroi", "24h_gmvroi", "24h_roi", "sess-gmvroi"])
    return gmv_i, roi_i, None

def _load_xlsx_sheet(path, sheet_name):
    import pandas as pd
    print(f"读取 xlsx: {path.name}  sheet={sheet_name}")
    raw = pd.read_excel(path, sheet_name=sheet_name, dtype=str, header=None)

    # 找出所有 header 行（首列值为 'ds'）
    header_idxs = [i for i, row in raw.iterrows()
                   if str(row.iloc[0]).strip().lower() == "ds"]
    if not header_idxs:
        print("  ❌ 警告：未找到任何 header 行（首列='ds'）")
        return []

    print(f"  检测到 {len(header_idxs)} 个数据段")

    REQUIRED_FIELDS = {
        "spend(花费/costdsp)":         ["花费", "cost", "costdsp", "spend"],
        "campaign_name":               ["campaign_name", "campaign_namedsp"],
        "campaign_id":                 ["campaign_id"],
    }
    OPTIONAL_FIELDS = {
        "dau(session_dau)":            ["session_dau", "会员DAU", "site_mbr_uv"],
        "dac(24h_dac/session_dac)":    ["24h_dac", "session_dac", "dac", "DAC"],
        "dac_cost":                    ["dac成本", "DAC成本", "24hdac成本", "24h_dac成本"],
        "roi(24h/sess gmvroi)":        ["24h成交额ROI", "24h-gmvroi", "24h_gmvroi", "24hgmvroi", "sess-gmvroi"],
        "gmv(24h_gmv/shifted)":        ["24h成交额", "24h_gmv", "24h-gmv", "24hgmv", "24h-gmvroi", "24h_gmvroi"],
    }

    all_records = []
    seen_rows = set()
    duplicate_count = 0
    warnings = []
    sec_stats = []  # [(sec_i, h_i, parsed, contaminated, missing)]

    for sec_i, h_i in enumerate(header_idxs):
        end_i = header_idxs[sec_i + 1] if sec_i + 1 < len(header_idxs) else len(raw)
        cols  = [str(v).strip() for v in raw.iloc[h_i].tolist()]
        cm    = {c: ci for ci, c in enumerate(cols) if c not in ("nan", "None", "")}

        # ★ 校验1：必需字段
        missing_required = [lbl for lbl, cands in REQUIRED_FIELDS.items()
                            if not any(c in cm for c in cands)]
        if missing_required:
            warnings.append(f"  ⚠️  段#{sec_i+1} (行{h_i+1}) 缺少必需字段: {', '.join(missing_required)}")

        # ★ 校验2：可选字段（仅提示，不阻塞）
        missing_optional = [lbl for lbl, cands in OPTIONAL_FIELDS.items()
                            if not any(c in cm for c in cands)]
        if missing_optional and sec_i < 3:  # 只对前 3 段报告可选字段缺失，避免噪音
            warnings.append(f"  ℹ️  段#{sec_i+1} (行{h_i+1}) 缺少可选字段: {', '.join(missing_optional)}")

        # 花费列：花费 > costdsp
        spend_i    = _find_col(cm, ["花费", "cost", "costdsp", "spend"])
        rebate_spend_i = _find_col(cm, ["costdsp返点后", "返点后costdsp", "返点后花费", "rebate_cost", "cost_after_rebate"])
        gmv_i, roi_i, metric_resolution = _resolve_gmv_roi_cols(raw, h_i, end_i, cm, spend_i)
        if metric_resolution:
            warnings.append(
                f"  ℹ️  段#{sec_i+1} (行{h_i+1}) 指标映射: "
                f"GMV={metric_resolution['gmv_name']} · ROI={metric_resolution['roi_name']}"
            )
        # DAC列：优先 24h_dac（新格式），其次 session_dac
        dac_i      = _find_col(cm, ["24h_dac", "session_dac", "dac"])
        # dac成本：新格式直接提供
        dac_cost_i = _find_col(cm, ["dac成本", "24hdac成本", "24h_dac成本"])
        dau_i      = _find_col(cm, ["session_dau", "session dau", "dau", "会员DAU", "site_mbr_uv"])
        name_i     = _find_col(cm, ["campaign_name", "campaign_namedsp"])
        cid_i      = _find_col(cm, ["campaign_id"])
        geo_i      = _find_col(cm, ["geo type", "geo_type", "country", "country_code", "国家DSP"])

        def _gv(row, idx):
            if idx is None: return None
            v = str(row.iloc[idx]).strip()
            return None if v in ("nan", "None", "", "-") else v

        def _tf(v):
            try: return float(str(v).replace(",", "")) if v is not None else None
            except: return None

        sec_parsed = 0
        sec_contaminated = 0
        for row_i in range(h_i + 1, end_i):
            row = raw.iloc[row_i]
            try:
                ds_raw = str(row.iloc[0]).strip().split(".")[0]
                if not ds_raw.isdigit() or len(ds_raw) != 8:
                    continue

                signature = (tuple(cols), tuple(str(value).strip() for value in row.tolist()))
                if signature in seen_rows:
                    duplicate_count += 1
                    continue
                seen_rows.add(signature)

                # ★ 校验3：字段污染检测
                # 检查 name 字段是否是表头关键词（说明这行是混入的字段行）
                name_val = _gv(row, name_i)
                if name_val and name_val.lower() in HEADER_KEYWORDS:
                    sec_contaminated += 1
                    warnings.append(
                        f"  ⚠️  段#{sec_i+1} 行{row_i+1}: name='{name_val}' 疑似表头污染，已剔除"
                    )
                    continue

                # 检查 spend 列是否是字符串关键词（说明列对错了或行错位）
                spend_raw = _gv(row, spend_i)
                if spend_raw and spend_raw.lower() in HEADER_KEYWORDS:
                    sec_contaminated += 1
                    warnings.append(
                        f"  ⚠️  段#{sec_i+1} 行{row_i+1}: spend='{spend_raw}' 列错位/污染，已剔除"
                    )
                    continue

                name  = name_val or ""
                cid   = _gv(row, cid_i) or ""
                geo   = _gv(row, geo_i) or ""
                spend = _tf(spend_raw) or 0.0
                is_replacement = sheet_name == REPLACEMENT_SHEET_NAME
                rebate_spend = (
                    spend if is_replacement
                    else (_tf(_gv(row, rebate_spend_i)) if rebate_spend_i is not None else None)
                )
                source_roi = _tf(_gv(row, roi_i))
                gmv   = _tf(_gv(row, gmv_i))   # 24h_gmv 金额，用于所有层级聚合 ROI = Σgmv/Σcostdsp
                rebate_roi = (gmv / rebate_spend) if (gmv is not None and rebate_spend and rebate_spend > 0) else None
                roi = (gmv / spend) if (gmv is not None and spend > 0) else source_roi
                dac   = _tf(_gv(row, dac_i)) or 0.0
                dau   = _tf(_gv(row, dau_i)) or 0.0
                # dac成本：新格式直接读取；旧格式留 None（由 build_dac_data 按汇总计算）
                dac_cost = _tf(_gv(row, dac_cost_i)) if dac_cost_i is not None else None
                all_records.append({
                    "ds": ds_raw, "name": name, "cid": cid,
                    "spend": spend, "roi": roi, "source_roi": source_roi, "gmv": gmv, "dac": dac, "dac_cost": dac_cost,
                    "dau": dau, "geo": geo, "rebate_spend": rebate_spend, "rebate_roi": rebate_roi,
                    "roi_spend": spend, "source_sheet": sheet_name,
                })
                sec_parsed += 1
            except Exception as e:
                warnings.append(f"  ⚠️  段#{sec_i+1} 行{row_i+1} 解析异常: {e}")
                continue

        sec_stats.append((sec_i + 1, h_i + 1, sec_parsed, sec_contaminated, len(missing_required)))

    # ★ 打印校验报告
    if warnings:
        print("─── 数据校验警告 ───")
        # 限制告警条数，避免刷屏
        for w in warnings[:30]:
            print(w)
        if len(warnings) > 30:
            print(f"  ... 还有 {len(warnings) - 30} 条警告未显示")
        print("──────────────────")

    # 段级行数统计（若段间差异大可能是数据问题）
    if sec_stats:
        parsed_counts = [s[2] for s in sec_stats]
        total_contaminated = sum(s[3] for s in sec_stats)
        sections_with_issues = sum(1 for s in sec_stats if s[3] > 0 or s[4] > 0)
        if total_contaminated > 0 or sections_with_issues > 0:
            print(f"  校验汇总: {sections_with_issues}/{len(sec_stats)} 段有问题, "
                  f"共剔除 {total_contaminated} 行污染数据")
        # 异常段（行数远低于中位数）告警
        if len(parsed_counts) >= 3:
            sorted_counts = sorted(parsed_counts)
            median = sorted_counts[len(sorted_counts) // 2]
            outliers = [s for s in sec_stats if median > 0 and s[2] < median * 0.3 and s[2] > 0]
            if outliers:
                detail = ", ".join(f"段#{s[0]}={s[2]}行" for s in outliers)
                print(f"  ⚠️  段行数偏低(中位数={median}): {detail}")

    if duplicate_count:
        print(f"  剔除 {duplicate_count} 行完全重复数据（保留不同国家明细）")
    print(f"加载 {len(all_records)} 行数据")
    return all_records

def _load_xlsx(path):
    import pandas as pd

    sheet_names = pd.ExcelFile(path).sheet_names
    if SHEET_NAME in sheet_names:
        current_sheet = SHEET_NAME
    elif "Moloco分campaign明细" in sheet_names:
        current_sheet = "Moloco分campaign明细"
        print(f"  当前数据 sheet: {current_sheet}（兼容新下载表名称）")
    else:
        current_sheet = sheet_names[0]
        print(f"  [警告] 未找到 {SHEET_NAME}，改用首个 sheet: {current_sheet}")

    current_records = _load_xlsx_sheet(path, current_sheet)
    if REPLACEMENT_SHEET_NAME not in sheet_names:
        return current_records

    replacement_records = _load_xlsx_sheet(path, REPLACEMENT_SHEET_NAME)
    if not replacement_records:
        return current_records

    def identity(record):
        ds = str(record.get("ds") or "")
        cid = str(record.get("cid") or "").strip()
        name = str(record.get("name") or "").strip()
        return (ds, f"cid:{cid}" if cid else f"name:{name}")

    replacement_keys = {identity(record) for record in replacement_records}
    merged = [record for record in current_records if identity(record) not in replacement_keys]
    merged.extend(replacement_records)
    replacement_dates = sorted({record.get("ds") for record in replacement_records if record.get("ds")})
    print(
        f"  代替 sheet 覆盖: {len(replacement_records)} 行 · "
        f"日期 {', '.join(replacement_dates)} · 合并后 {len(merged)} 行"
    )
    return merged


def _apply_moloco_local_spend(records, source_path=None):
    """Use Moloco local-date spend for normal metrics and sheet cost for rebate monitoring."""
    sheet_rows = [
        r for r in records
        if r.get("source_sheet") and r.get("source_sheet") != "moloco_local_date"
    ]
    if not sheet_rows:
        return records

    if source_path is None:
        candidates = sorted(
            Path("/private/tmp").glob("ali_roi_forecast_d1_*.csv"),
            key=lambda path: path.stat().st_mtime,
            reverse=True,
        )
        if not candidates:
            raise FileNotFoundError("未找到 Moloco local-date 实际消耗文件，已停止生成，避免发布错误消耗")
        source_path = candidates[0]
    else:
        source_path = Path(source_path)

    import csv

    lookup = defaultdict(lambda: {"spend": 0.0, "name": "", "geo": ""})
    with source_path.open("r", encoding="utf-8-sig", newline="") as handle:
        nonblank_lines = (line for line in handle if line.strip())
        for row in csv.DictReader(nonblank_lines):
            ds = str(row.get("date_local") or "").replace("-", "")
            cid = str(row.get("campaign_id") or "").strip()
            spend = _to_float(row.get("spend_usd"))
            if len(ds) == 8 and cid and spend is not None:
                item = lookup[(ds, cid)]
                item["spend"] += spend
                item["name"] = str(row.get("campaign_name") or item["name"])
                item["geo"] = str(row.get("country") or item["geo"])

    latest_client = max((str(row.get("ds") or "") for row in sheet_rows), default="")
    latest_spend = max((date for date, _ in lookup), default="")
    if latest_client > latest_spend:
        raise ValueError(
            f"Moloco local-date 消耗仅至 {latest_spend or '无数据'}，"
            f"客户数据已至 {latest_client}；已停止生成，请先刷新实际消耗"
        )

    # The downloaded sheet can split one campaign into several conversion-country rows.
    # Preserve every row's GMV/DAC, but assign Moloco spend once per local-date campaign.
    rows_by_key = defaultdict(list)
    for record in sheet_rows:
        sheet_cost = float(record.get("spend") or 0)
        rebate_cost = _to_float(record.get("rebate_spend"))
        if rebate_cost is None:
            rebate_cost = sheet_cost
        record["rebate_spend"] = rebate_cost
        gmv = record.get("gmv")
        record["rebate_roi"] = (
            gmv / rebate_cost if gmv is not None and rebate_cost > 0 else None
        )
        key = (str(record.get("ds") or ""), str(record.get("cid") or "").strip())
        if key[0] and key[1]:
            rows_by_key[key].append(record)

    matched = 0
    unmatched = 0
    for key, group in rows_by_key.items():
        item = lookup.get(key)
        if item is not None:
            for record in group:
                if not record.get("name"):
                    record["name"] = item["name"]
        primary = max(group, key=lambda row: float(row.get("rebate_spend") or 0))
        group_gmv = sum(float(row.get("gmv") or 0) for row in group)
        for record in group:
            record["spend"] = 0.0
            record["roi_spend"] = 0.0
            record["roi"] = None
        if item is None:
            unmatched += 1
            continue
        raw_spend = item["spend"]
        primary["spend"] = raw_spend
        primary["roi_spend"] = raw_spend
        primary["roi"] = group_gmv / raw_spend if raw_spend > 0 else None
        matched += 1

    sheet_dates = {str(record.get("ds") or "") for record in sheet_rows}
    existing_keys = set(rows_by_key)
    moloco_only = 0
    for (ds, cid), item in lookup.items():
        if (
            ds not in sheet_dates
            or (ds, cid) in existing_keys
            or item["spend"] <= 0
            or "rmkt" not in item["name"].lower()
        ):
            continue
        records.append({
            "ds": ds, "name": item["name"], "cid": cid,
            "spend": item["spend"], "roi_spend": item["spend"],
            "roi": 0.0, "source_roi": None, "gmv": 0.0,
            "dac": 0.0, "dac_cost": None, "dau": 0.0, "geo": item["geo"],
            "rebate_spend": None, "rebate_roi": None, "source_sheet": "moloco_local_date",
        })
        moloco_only += 1

    print(
        f"  普通看板消耗口径: {matched}/{len(rows_by_key)} 个日期×campaign使用Moloco local date实际消耗 · "
        f"{unmatched} 个未匹配 · 新增 {moloco_only} 个仅Moloco有消耗的RE记录 · "
        f"返点后监测保留sheet cost · {source_path.name}"
    )
    return records

def _load_csv(path):
    import pandas as pd
    print(f"读取 CSV: {path.name}")
    df = pd.read_csv(path, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return _df_to_records(df)

def _load_numbers(path):
    try:
        import numbers_parser
    except ImportError:
        print("pip3 install numbers-parser --break-system-packages")
        sys.exit(1)
    print(f"读取 Numbers: {path.name}")
    doc   = numbers_parser.Document(str(path))
    table = doc.sheets[0].tables[0]
    header = [table.cell(1, c).value for c in range(table.num_cols)]
    col    = {v: i for i, v in enumerate(header) if v}
    records = []
    for r in range(2, table.num_rows):
        ds_val = table.cell(r, col.get("ds", 0)).value
        if not ds_val or not isinstance(ds_val, (int, float)): continue
        ds      = str(int(ds_val))
        name    = table.cell(r, col.get("campaign_name", 2)).value or ""
        cid     = table.cell(r, col.get("campaign_id",   1)).value or ""
        spend_v = table.cell(r, col.get("花费",          5)).value
        rebate_spend_v = table.cell(r, col.get("costdsp返点后")).value if "costdsp返点后" in col else None
        if "sess-gmvroi" in col and "24h-gmvroi" in col:
            gmv_v = table.cell(r, col.get("24h-gmvroi")).value
            roi_v = table.cell(r, col.get("sess-gmvroi")).value
        else:
            gmv_v = table.cell(r, col.get("24h_gmv",    19)).value
            roi_v = table.cell(r, col.get("24h-gmvroi", 20)).value
        spend = float(spend_v) if isinstance(spend_v, (int, float)) else 0.0
        rebate_spend = float(rebate_spend_v) if isinstance(rebate_spend_v, (int, float)) else None
        gmv   = float(gmv_v)   if isinstance(gmv_v,   (int, float)) else None
        source_roi = float(roi_v) if isinstance(roi_v, (int, float)) else None
        rebate_roi = (gmv / rebate_spend) if (gmv is not None and rebate_spend and rebate_spend > 0) else None
        roi   = (gmv / spend) if (gmv is not None and spend > 0) else source_roi
        dau_v = table.cell(r, col.get("session_dau", col.get("dau", 10))).value if ("session_dau" in col or "dau" in col) else 0
        dau   = float(dau_v)   if isinstance(dau_v,   (int, float)) else 0.0
        records.append({"ds": ds, "name": name, "cid": cid, "spend": spend, "roi": roi, "source_roi": source_roi, "gmv": gmv, "dac": 0, "dac_cost": None, "dau": dau, "geo": "", "rebate_spend": rebate_spend, "rebate_roi": rebate_roi})
    print(f"加载 {len(records)} 行数据")
    return records

def _load_history_csv(path, start_ds, end_ds):
    import pandas as pd
    print(f"读取历史 AE数据: {path.name}  {start_ds}~{end_ds}")
    df = pd.read_csv(path, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return _df_to_records(df, start_ds=start_ds, end_ds=end_ds)

def _resolve_df_gmv_roi_cols(df, cm, ds_i, spend_i):
    """单表 CSV/历史数据的 GMV/ROI 字段识别，兼容 ROI 列为空或 GMV/ROI 错位。"""
    gmv_names = [
        "24h_gmv", "24h-gmv", "24hgmv", "gmv24", "gmv_24h",
        "24h-gmvroi", "24h_gmvroi",
    ]
    roi_names = [
        "24h-gmvroi", "24h_gmvroi", "24h_roi", "24hroi", "roi24",
        "sess-gmvroi", "sess_gmvroi", "session_gmvroi", "商业roi",
    ]
    gmv_candidates = []
    roi_candidates = []
    for name in gmv_names:
        idx = _find_col(cm, [name])
        if idx is not None and (name, idx) not in gmv_candidates:
            gmv_candidates.append((name, idx))
    for name in roi_names:
        idx = _find_col(cm, [name])
        if idx is not None and (name, idx) not in roi_candidates:
            roi_candidates.append((name, idx))

    best = None
    sample_end = min(len(df), 200)
    for gmv_name, gmv_i in gmv_candidates:
        for roi_name, roi_i in roi_candidates:
            if gmv_i == roi_i:
                continue
            errors = []
            for row_i in range(sample_end):
                row = df.iloc[row_i]
                ds_raw = str(row.iloc[ds_i]).strip().split(".")[0] if ds_i is not None else ""
                if not ds_raw.isdigit() or len(ds_raw) != 8:
                    continue
                spend = _to_float(row.iloc[spend_i]) if spend_i is not None else None
                gmv = _to_float(row.iloc[gmv_i]) if gmv_i is not None else None
                roi = _to_float(row.iloc[roi_i]) if roi_i is not None else None
                if not spend or spend <= 0 or gmv is None or roi is None or roi <= 0:
                    continue
                errors.append(abs((gmv / spend) - roi) / max(abs(roi), 0.01))
            if len(errors) < 3:
                continue
            errors.sort()
            median_err = errors[len(errors) // 2]
            score = (median_err, -len(errors))
            if best is None or score < best["score"]:
                best = {"gmv_i": gmv_i, "roi_i": roi_i, "score": score, "median_err": median_err}

    if best and best["median_err"] <= 0.08:
        return best["gmv_i"], best["roi_i"]

    gmv_i = _find_col(cm, ["24h_gmv", "24h-gmv", "24hgmv", "gmv24", "gmv_24h"])
    if gmv_i is None:
        gmv_i = _find_col(cm, ["24h-gmvroi", "24h_gmvroi"])
    roi_i = _find_col(cm, ["24h-gmvroi", "24h_gmvroi", "24h_roi", "sess-gmvroi", "商业roi"])
    if roi_i == gmv_i:
        roi_i = _find_col(cm, ["sess-gmvroi", "sess_gmvroi", "session_gmvroi", "商业roi"])
    return gmv_i, roi_i

def _df_to_records(df, start_ds=None, end_ds=None):
    """CSV / Numbers 备用加载路径（xlsx 走 _load_xlsx 逐 section 解析）"""
    records = []
    cm = {str(c).strip(): i for i, c in enumerate(df.columns)}
    ds_i        = _find_col(cm, ["ds", "统计时间", "date", "local date", "local_date"])
    name_i      = _find_col(cm, ["campaign_name", "campaign_namedsp", "campaign name"])
    cid_i       = _find_col(cm, ["campaign_id", "campaignid", "campaign id"])
    spend_i     = _find_col(cm, ["花费", "spend", "costdsp", "cost"])
    rebate_spend_i = _find_col(cm, ["costdsp返点后", "返点后costdsp", "返点后花费", "rebate_cost", "cost_after_rebate"])
    dau_i       = _find_col(cm, ["session_dau", "session dau", "dau"])
    dac_i       = _find_col(cm, ["24h_dac", "session_dac", "dac"])
    dac_cost_i  = _find_col(cm, ["dac成本", "dac_cost", "dac cost"])
    geo_i       = _find_col(cm, ["geo type", "geo_type", "country", "country_code"])
    gmv_i, roi_i = _resolve_df_gmv_roi_cols(df, cm, ds_i, spend_i)

    def _value(row, idx):
        if idx is None:
            return ""
        v = row.iloc[idx]
        if v is None:
            return ""
        s = str(v).strip()
        return "" if s in ("nan", "NaN", "None") else s

    for _, row in df.iterrows():
        try:
            ds_raw = _value(row, ds_i).split(".")[0]
            if not ds_raw.isdigit() or len(ds_raw) != 8:
                continue
            if start_ds and ds_raw < start_ds:
                continue
            if end_ds and ds_raw > end_ds:
                continue
            name     = _value(row, name_i)
            cid      = _value(row, cid_i)
            geo      = _value(row, geo_i)
            spend    = _to_float(_value(row, spend_i)) or 0.0
            rebate_spend = _to_float(_value(row, rebate_spend_i)) if rebate_spend_i is not None else None
            source_roi = _to_float(_value(row, roi_i)) if roi_i is not None else None
            gmv      = _to_float(_value(row, gmv_i)) if gmv_i is not None else None
            rebate_roi = (gmv / rebate_spend) if (gmv is not None and rebate_spend and rebate_spend > 0) else None
            roi      = (gmv / spend) if (gmv is not None and spend > 0) else source_roi
            dac      = _to_float(_value(row, dac_i)) or 0.0
            dac_cost = _to_float(_value(row, dac_cost_i)) if dac_cost_i is not None else None
            dau      = _to_float(_value(row, dau_i)) or 0.0
            records.append({"ds": ds_raw, "name": name, "cid": cid,
                            "spend": spend, "roi": roi, "source_roi": source_roi, "gmv": gmv, "dac": dac, "dac_cost": dac_cost, "dau": dau, "geo": geo, "rebate_spend": rebate_spend, "rebate_roi": rebate_roi})
        except (ValueError, TypeError):
            continue
    print(f"加载 {len(records)} 行数据")
    return records

# ─── DAC 数据（来自最新 sheet dac成本字段，24h_dac 口径）──────────────────────
def build_dac_data(records):
    """按 3/7/14 天窗口聚合 dac成本，返回国家汇总 + 分天趋势 + Campaign 分天趋势"""
    if not records:
        return {}
    result = {}
    windows = [("all", get_all_dates(records))] + [(str(n), get_window(records, n)) for n in (3, 7, 14)]
    for key, dates in windows:
        labels   = fmt_dates(dates)
        date_set = set(dates)
        window_days = max(len(dates), 1)

        # country → day → {cost, dac}
        c_daily = defaultdict(lambda: defaultdict(lambda: {"cost": 0.0, "dac": 0.0}))
        # country → camp_short → day → {cost, dac}
        c_camp  = defaultdict(lambda: defaultdict(lambda: defaultdict(lambda: {"cost": 0.0, "dac": 0.0})))
        # DAC 专项：整体 + 分 campaign
        sp_overall = defaultdict(lambda: {"cost": 0.0, "dac": 0.0, "gmv": 0.0})           # ds → {cost, dac, gmv}
        sp_camp    = defaultdict(lambda: defaultdict(lambda: {"cost": 0.0, "dac": 0.0, "gmv": 0.0}))  # camp_short → ds → {cost, dac, gmv}

        for r in records:
            if r["ds"] not in date_set:
                continue
            # 只用有 dac成本 直接字段的记录（24h_dac 口径），session_dac 不参与
            if r.get("dac_cost") is None:
                continue
            _, label = classify(r["name"], r.get("geo"))
            sn = short_name(r["name"])
            metric_spend = r.get("roi_spend", r["spend"])
            c_daily[label][r["ds"]]["cost"] += metric_spend
            c_daily[label][r["ds"]]["dac"]  += r.get("dac") or 0
            c_camp[label][sn][r["ds"]]["cost"] += metric_spend
            c_camp[label][sn][r["ds"]]["dac"]  += r.get("dac") or 0
            # DAC 专项独立聚合（不影响国家口径）
            if "DAC专项" in (r.get("name") or ""):
                sp_overall[r["ds"]]["cost"] += metric_spend
                sp_overall[r["ds"]]["dac"]  += r.get("dac") or 0
                sp_overall[r["ds"]]["gmv"]  += r.get("gmv") or 0
                sp_camp[sn][r["ds"]]["cost"] += metric_spend
                sp_camp[sn][r["ds"]]["dac"]  += r.get("dac") or 0
                sp_camp[sn][r["ds"]]["gmv"]  += r.get("gmv") or 0

        # Country summary（窗口合计）
        country_summary = {}
        for c, ds_map in c_daily.items():
            tc = sum(b["cost"] for b in ds_map.values())
            td = sum(b["dac"]  for b in ds_map.values())
            if td > 0:
                country_summary[c] = {
                    "cost":        round(tc, 0),
                    "dac":         round(td, 0),
                    "dac_cost":    round(tc / td, 2),
                    "daily_spend": round(tc / window_days, 0),
                }

        # Country daily series（分天 DAC成本）
        country_daily = {}
        country_metrics = {}
        for c, ds_map in c_daily.items():
            spend_s = [round(ds_map.get(d, {}).get("cost", 0), 2) for d in dates]
            dac_s   = [int(round(ds_map.get(d, {}).get("dac", 0), 0)) for d in dates]
            cost_s  = [round(ds_map[d]["cost"] / ds_map[d]["dac"], 2)
                       if ds_map.get(d, {}).get("dac", 0) > 0 else None
                       for d in dates]
            if any(v is not None for v in cost_s):
                country_daily[c] = cost_s
                country_metrics[c] = {
                    "spend_series": spend_s,
                    "dac_series":   dac_s,
                    "cost_series":  cost_s,
                }

        # Camp daily per country
        camp_daily = {}
        for c, camp_map in c_camp.items():
            camps = {}
            for camp, ds_map in camp_map.items():
                series = [round(ds_map[d]["cost"] / ds_map[d]["dac"], 2)
                          if ds_map.get(d, {}).get("dac", 0) > 0 else None
                          for d in dates]
                if any(v is not None for v in series):
                    camps[camp] = series
            if camps:
                camp_daily[c] = camps

        # DAC 专项：整体 + 分 campaign 的汇总和分天序列
        def _series(ds_map):
            spend_s = [round(ds_map.get(d, {}).get("cost", 0), 2) for d in dates]
            dac_s   = [int(round(ds_map.get(d, {}).get("dac", 0), 0)) for d in dates]
            cost_s  = [round(ds_map[d]["cost"] / ds_map[d]["dac"], 2)
                       if ds_map.get(d, {}).get("dac", 0) > 0 else None
                       for d in dates]
            gmv_s   = [round(ds_map.get(d, {}).get("gmv", 0), 2) for d in dates]
            roi_s   = [round(ds_map[d]["gmv"] / ds_map[d]["cost"], 2)
                       if ds_map.get(d, {}).get("cost", 0) > 0 else None
                       for d in dates]
            return spend_s, dac_s, cost_s, gmv_s, roi_s

        dac_special = {}
        if sp_overall:
            tc = sum(b["cost"] for b in sp_overall.values())
            td = sum(b["dac"]  for b in sp_overall.values())
            tg = sum(b["gmv"]  for b in sp_overall.values())
            sp_s, dc_s, cs_s, gm_s, ro_s = _series(sp_overall)
            dac_special["overall"] = {
                "cost":         round(tc, 0),
                "dac":          int(round(td, 0)),
                "dac_cost":     round(tc / td, 2) if td > 0 else None,
                "gmv":          round(tg, 0),
                "roi":          round(tg / tc, 2) if tc > 0 else None,
                "daily_spend":  round(tc / window_days, 0),
                "spend_series": sp_s,
                "dac_series":   dc_s,
                "cost_series":  cs_s,
                "gmv_series":   gm_s,
                "roi_series":   ro_s,
            }
            camps = {}
            for camp, ds_map in sp_camp.items():
                tc2 = sum(b["cost"] for b in ds_map.values())
                td2 = sum(b["dac"]  for b in ds_map.values())
                tg2 = sum(b["gmv"]  for b in ds_map.values())
                sp2, dc2, cs2, gm2, ro2 = _series(ds_map)
                camps[camp] = {
                    "cost":         round(tc2, 0),
                    "dac":          int(round(td2, 0)),
                    "dac_cost":     round(tc2 / td2, 2) if td2 > 0 else None,
                    "gmv":          round(tg2, 0),
                    "roi":          round(tg2 / tc2, 2) if tc2 > 0 else None,
                    "daily_spend":  round(tc2 / window_days, 0),
                    "spend_series": sp2,
                    "dac_series":   dc2,
                    "cost_series":  cs2,
                    "gmv_series":   gm2,
                    "roi_series":   ro2,
                }
            dac_special["campaigns"] = camps

        result[key] = {
            "dates":           dates,
            "labels":          labels,
            "country_summary": country_summary,
            "country_metrics": country_metrics,
            "country_daily":   country_daily,
            "camp_daily":      camp_daily,
            "dac_special":     dac_special,
        }
        n_countries = len(country_summary)
        n_special   = len(dac_special.get("campaigns", {})) if dac_special else 0
        print(f"  [DAC] {key}窗口: {n_countries} 个国家/项目有 dac成本 数据 · DAC专项 {n_special} 个 campaign")
    return result

# ─── DAU 成本数据（cost / session_dau）────────────────────────────────────────
def build_dau_cost_data(records):
    """按国家/项目、Campaign、日期聚合 DAU成本：Σcost / Σsession_dau。"""
    if not records:
        return {}
    dates  = get_all_dates(records)
    labels = fmt_dates(dates)
    date_set = set(dates)

    # country/project → day → {cost, dau}
    c_daily = defaultdict(lambda: defaultdict(lambda: {"cost": 0.0, "dau": 0.0}))
    # country/project → campaign → day → {cost, dau}
    c_camp = defaultdict(lambda: defaultdict(lambda: defaultdict(lambda: {"cost": 0.0, "dau": 0.0})))
    cid_to_short = {}

    for r in records:
        if r["ds"] not in date_set:
            continue
        dau = r.get("dau") or 0
        spend = r.get("roi_spend", r.get("spend") or 0)
        if dau <= 0 or spend <= 0:
            continue
        _, label = classify(r["name"], r.get("geo"))
        cid = str(r.get("cid") or "").strip()
        camp_label = cid_to_short.setdefault((label, cid), short_name(r["name"])) if cid else short_name(r["name"])

        c_daily[label][r["ds"]]["cost"] += spend
        c_daily[label][r["ds"]]["dau"]  += dau
        c_camp[label][camp_label][r["ds"]]["cost"] += spend
        c_camp[label][camp_label][r["ds"]]["dau"]  += dau

    country_summary = {}
    country_metrics = {}
    country_daily = {}
    for c, ds_map in c_daily.items():
        total_cost = sum(b["cost"] for b in ds_map.values())
        total_dau  = sum(b["dau"] for b in ds_map.values())
        if total_dau <= 0:
            continue
        spend_s = [round(ds_map.get(d, {}).get("cost", 0), 2) for d in dates]
        dau_s   = [int(round(ds_map.get(d, {}).get("dau", 0), 0)) for d in dates]
        cost_s  = [
            round(ds_map[d]["cost"] / ds_map[d]["dau"], 2)
            if ds_map.get(d, {}).get("dau", 0) > 0 else None
            for d in dates
        ]
        country_summary[c] = {
            "cost":        round(total_cost, 0),
            "dau":         int(round(total_dau, 0)),
            "dau_cost":    round(total_cost / total_dau, 2),
            "daily_spend": round(total_cost / max(len(dates), 1), 0),
        }
        country_metrics[c] = {
            "spend_series": spend_s,
            "dau_series":   dau_s,
            "cost_series":  cost_s,
        }
        country_daily[c] = cost_s

    camp_daily = {}
    for c, camp_map in c_camp.items():
        camps = {}
        for camp, ds_map in camp_map.items():
            series = [
                round(ds_map[d]["cost"] / ds_map[d]["dau"], 2)
                if ds_map.get(d, {}).get("dau", 0) > 0 else None
                for d in dates
            ]
            if any(v is not None for v in series):
                camps[camp] = series
        if camps:
            camp_daily[c] = camps

    print(f"  [DAU] all窗口: {len(country_summary)} 个国家/项目有 session_dau 数据")
    return {
        "all": {
            "dates":           dates,
            "labels":          labels,
            "country_summary": country_summary,
            "country_metrics": country_metrics,
            "country_daily":   country_daily,
            "camp_daily":      camp_daily,
        }
    }

# ─── 返点后效果监测（costdsp返点后口径）──────────────────────────────────────
def build_rebate_monitor_data(records, start_ds="20260814"):
    """Build an isolated monitoring dataset using costdsp返点后 as spend."""
    eligible = [
        r for r in records
        if r.get("ds", "") >= start_ds and r.get("rebate_spend") is not None
    ]
    if not eligible:
        return {"start_ds": start_ds, "dates": [], "labels": [], "platform": {},
                "countries": {}, "campaigns": {}, "dac_campaigns": {}}

    dates = sorted({r["ds"] for r in eligible})
    platform_daily = defaultdict(lambda: {"spend": 0.0, "gmv": 0.0, "dac": 0.0})
    country_daily = defaultdict(lambda: defaultdict(lambda: {"spend": 0.0, "gmv": 0.0, "dac": 0.0}))
    campaign_daily = defaultdict(lambda: defaultdict(lambda: {"spend": 0.0, "gmv": 0.0, "dac": 0.0}))
    campaign_meta = {}

    dac_campaign_keys = set()
    for r in eligible:
        cid = str(r.get("cid") or "").strip()
        key = f"cid:{cid}" if cid else f"name:{r.get('name') or 'unknown'}"
        if "DAC专项" in str(r.get("name") or ""):
            dac_campaign_keys.add(key)

    for row_i, r in enumerate(eligible):
        ds = r["ds"]
        spend = float(r.get("rebate_spend") or 0)
        gmv = float(r.get("gmv") or 0)
        dac = float(r.get("dac") or 0)
        country = extract_country(r.get("name"), r.get("geo"))
        cid = str(r.get("cid") or "").strip()
        key = f"cid:{cid}" if cid else f"name:{r.get('name') or 'unknown'}"

        platform_daily[ds]["spend"] += spend
        platform_daily[ds]["gmv"] += gmv
        platform_daily[ds]["dac"] += dac
        country_daily[country][ds]["spend"] += spend
        country_daily[country][ds]["gmv"] += gmv
        country_daily[country][ds]["dac"] += dac
        campaign_daily[key][ds]["spend"] += spend
        campaign_daily[key][ds]["gmv"] += gmv
        campaign_daily[key][ds]["dac"] += dac

        previous = campaign_meta.get(key)
        position = (str(ds), row_i)
        if previous is None or position >= previous["position"]:
            campaign_meta[key] = {
                "position": position,
                "campaign_id": cid,
                "campaign_name": str(r.get("name") or "未知 campaign"),
                "country": country,
            }

    def make_entity(ds_map, include_dac=False):
        spend_series = [round(ds_map.get(d, {}).get("spend", 0), 2) for d in dates]
        gmv_series = [round(ds_map.get(d, {}).get("gmv", 0), 2) for d in dates]
        roi_series = [
            round(ds_map[d]["gmv"] / ds_map[d]["spend"], 2)
            if ds_map.get(d, {}).get("spend", 0) > 0 else None
            for d in dates
        ]
        total_spend = sum(spend_series)
        total_gmv = sum(gmv_series)
        entity = {
            "spend_series": spend_series,
            "gmv_series": gmv_series,
            "roi_series": roi_series,
            "spend": round(total_spend, 2),
            "gmv": round(total_gmv, 2),
            "roi": round(total_gmv / total_spend, 2) if total_spend > 0 else None,
        }
        if include_dac:
            dac_series = [round(ds_map.get(d, {}).get("dac", 0), 2) for d in dates]
            dac_cost_series = [
                round(ds_map[d]["spend"] / ds_map[d]["dac"], 2)
                if ds_map.get(d, {}).get("dac", 0) > 0 else None
                for d in dates
            ]
            total_dac = sum(dac_series)
            entity.update({
                "dac_series": dac_series,
                "dac_cost_series": dac_cost_series,
                "dac": round(total_dac, 2),
                "dac_cost": round(total_spend / total_dac, 2) if total_dac > 0 else None,
            })
        return entity

    countries = {country: make_entity(ds_map) for country, ds_map in country_daily.items()}
    campaigns = {}
    dac_campaigns = {}
    for key, ds_map in campaign_daily.items():
        meta = campaign_meta[key]
        entity = {**meta, **make_entity(ds_map, include_dac=key in dac_campaign_keys)}
        entity.pop("position", None)
        campaigns[key] = entity
        if key in dac_campaign_keys:
            dac_campaigns[key] = entity

    result = {
        "start_ds": start_ds,
        "dates": dates,
        "labels": fmt_dates(dates),
        "platform": make_entity(platform_daily),
        "countries": countries,
        "campaigns": campaigns,
        "dac_campaigns": dac_campaigns,
    }
    print(
        f"  [返点后] {dates[0]}~{dates[-1]}: {len(countries)} 个国家 · "
        f"{len(campaigns)} 个 campaign · DAC专项 {len(dac_campaigns)} 个"
    )
    return result


def load_rebate_monitor_data(records):
    """Keep the rebate monitor frozen while the source has no new rebate data."""
    if REBATE_MONITOR_PAUSED and REBATE_SNAPSHOT_FILE.exists():
        result = json.loads(REBATE_SNAPSHOT_FILE.read_text(encoding="utf-8"))
        result["paused"] = True
        result["paused_note"] = "近期无新增返点信息，返点后监测已暂停更新"
        dates = result.get("dates") or []
        frozen_through = dates[-1] if dates else "未知日期"
        print(f"  [返点后] 暂停更新，沿用冻结快照至 {frozen_through}")
        return result
    return build_rebate_monitor_data(records)

# ─── 日期窗口 ─────────────────────────────────────────────────────────────────
def get_all_dates(records):
    return sorted({r["ds"] for r in records if str(r.get("ds", "")).isdigit()})

def get_window(records, n):
    all_dates = get_all_dates(records)
    if not all_dates: return []
    end_dt   = datetime.strptime(all_dates[-1], "%Y%m%d")
    start_dt = end_dt - timedelta(days=n - 1)
    return [d for d in all_dates if datetime.strptime(d, "%Y%m%d") >= start_dt]

# ─── 聚合 ────────────────────────────────────────────────────────────────────
def aggregate(records, dates):
    date_set    = set(dates)
    proj_agg    = defaultdict(lambda: defaultdict(lambda: {"spend":0,"roi_spend":0,"gmv":0}))
    country_agg = defaultdict(lambda: defaultdict(lambda: {"spend":0,"roi_spend":0,"gmv":0}))
    camp_agg    = defaultdict(lambda: defaultdict(lambda: defaultdict(lambda: {"spend":0,"roi_spend":0,"gmv":0,"rebate_spend":0})))
    camp_display_names = {}
    rebate_roi_groups = {"JBP", "欧洲本地"}

    def rebate_roi_applicable(group, ds):
        if group == "JBP":
            return True
        if group == "欧洲本地":
            return str(ds) < "20260701"
        return False

    for row_i, r in enumerate(records):
        if r["ds"] not in date_set: continue
        kind, label = classify(r["name"], r.get("geo"))
        target = proj_agg[label] if kind == "project" else country_agg[label]
        b = target[r["ds"]]
        b["spend"] += r["spend"]
        b["roi_spend"] += r.get("roi_spend", r["spend"])
        b["gmv"]   += (r.get("gmv") or 0)          # 项目/国家聚合 ROI = Σ24h_gmv / Σ花费
        cid = str(r.get("cid") or "").strip()
        sn = short_name(r["name"]) or cid or "未知 campaign"
        camp_key = f"cid:{cid}" if cid else f"name:{sn}"
        display_key = (label, camp_key)
        prev_display = camp_display_names.get(display_key)
        # 同一 campaign ID 名称变化时，用当前日期窗口内最新日期/最新行的名称展示。
        if prev_display is None or (str(r["ds"]), row_i) >= (prev_display["ds"], prev_display["row_i"]):
            camp_display_names[display_key] = {"ds": str(r["ds"]), "row_i": row_i, "name": sn}
        cb = camp_agg[label][camp_key][r["ds"]]
        cb["spend"] += r["spend"]
        cb["roi_spend"] += r.get("roi_spend", r["spend"])
        cb["gmv"]   += (r.get("gmv") or 0)                  # 单 campaign 同样用 Σ24h_gmv / Σcostdsp
        if r.get("rebate_spend") and r["rebate_spend"] > 0:
            cb["rebate_spend"] += r["rebate_spend"]

    def to_series(agg_dict):
        result = {}
        for label, ds_map in agg_dict.items():
            spend_list, roi_list, gmv_list = [], [], []
            for d in dates:
                b = ds_map.get(d, {"spend":0,"roi_spend":0,"gmv":0})
                sp = round(b["spend"], 2); gm = round(b.get("gmv", 0), 2)
                spend_list.append(sp); gmv_list.append(gm)
                # 当日聚合 ROI = 当日 Σ24h_gmv / 当日 Σ花费
                roi_spend = b.get("roi_spend", b["spend"])
                roi_list.append(round(gm / roi_spend, 2) if roi_spend > 0 else None)
            if sum(s for s in spend_list if s) > 0:
                result[label] = {"spend": spend_list, "roi": roi_list, "gmv": gmv_list}
        return result

    def to_camp_series():
        result = {}
        for group, camp_map in camp_agg.items():
            gcamps = {}
            used_labels = set()
            for camp_key, ds_map in camp_map.items():
                spend_list, roi_list, rebate_roi_list = [], [], []
                for d in dates:
                    b = ds_map.get(d, {"spend":0,"roi_spend":0,"gmv":0,"rebate_spend":0})
                    spend_list.append(round(b["spend"], 2))
                    roi_spend = b.get("roi_spend", b["spend"])
                    roi_list.append(round(b["gmv"]/roi_spend, 2) if roi_spend > 0 else None)
                    rebate_roi_list.append(
                        round(b["gmv"]/b["rebate_spend"], 2)
                        if rebate_roi_applicable(group, d) and b.get("rebate_spend", 0) > 0
                        else None
                    )
                if sum(s for s in spend_list if s) > 0:
                    camp_label = camp_display_names.get((group, camp_key), {}).get("name") or camp_key
                    if camp_label in used_labels:
                        suffix = camp_key.split(":", 1)[-1][-6:]
                        camp_label = f"{camp_label} ({suffix})"
                    used_labels.add(camp_label)
                    data = {"spend": spend_list, "roi": roi_list,
                            "cid": camp_key[4:] if camp_key.startswith("cid:") else "",
                            "gmv": [round(ds_map.get(d, {}).get("gmv", 0), 2) for d in dates]}
                    if any(v is not None for v in rebate_roi_list):
                        data["rebate_roi"] = rebate_roi_list
                    gcamps[camp_label] = data
            if gcamps:
                result[group] = gcamps
        return result

    return to_series(proj_agg), to_series(country_agg), to_camp_series()

def build_platform_series(records, dates):
    date_set = set(dates)
    daily = defaultdict(lambda: {"spend": 0.0, "roi_spend": 0.0, "gmv": 0.0, "gmv_rows": 0})

    for r in records:
        if r["ds"] not in date_set:
            continue
        b = daily[r["ds"]]
        b["spend"] += r["spend"]
        b["roi_spend"] += r.get("roi_spend", r["spend"])
        gmv = r.get("gmv")
        if gmv is not None:
            b["gmv"] += gmv
            b["gmv_rows"] += 1

    spend_list, gmv_list, roi_list = [], [], []
    for d in dates:
        b = daily.get(d, {"spend": 0.0, "roi_spend": 0.0, "gmv": 0.0, "gmv_rows": 0})
        spend = round(b["spend"], 2)
        roi_spend = round(b.get("roi_spend", b["spend"]), 2)
        gmv = round(b["gmv"], 2)
        spend_list.append(spend)
        gmv_list.append(gmv)
        roi_list.append(round(gmv / roi_spend, 2) if roi_spend > 0 and b["gmv_rows"] > 0 else None)

    total_spend = sum(spend_list)
    total_roi_spend = sum(b.get("roi_spend", b["spend"]) for b in daily.values())
    total_gmv = sum(gmv_list)
    total_gmv_rows = sum(b["gmv_rows"] for b in daily.values())
    return {
        "spend": spend_list,
        "gmv": gmv_list,
        "roi": roi_list,
        "summary": {
            "spend": round(total_spend, 0),
            "gmv": round(total_gmv, 0),
            "roi": round(total_gmv / total_roi_spend, 2) if total_roi_spend > 0 and total_gmv_rows > 0 else None,
        },
    }

def fmt_dates(dates):
    return [f"{d[4:6]}/{d[6:8]}" for d in dates]

# ─── 信号计算 ─────────────────────────────────────────────────────────────────
def _compute_signals_for_window(records, compare_days):
    """compare_days: 1 / 3 / 7 — 近N天 vs 前N天"""
    all_dates = sorted({r["ds"] for r in records if r["ds"].isdigit()})
    if not all_dates: return [], {}

    end_dt       = datetime.strptime(all_dates[-1], "%Y%m%d")
    recent_start = end_dt - timedelta(days=compare_days - 1)
    prev_end     = recent_start - timedelta(days=1)
    prev_start   = prev_end - timedelta(days=compare_days - 1)

    recent_dates = {d for d in all_dates if datetime.strptime(d, "%Y%m%d") >= recent_start}
    prev_dates   = {d for d in all_dates
                    if prev_start <= datetime.strptime(d, "%Y%m%d") <= prev_end}

    cid_to_short = {}
    agg = defaultdict(lambda: {"r_spend":0,"r_ws":0,"r_wsr":0,"p_spend":0,"p_ws":0,"p_wsr":0})

    for r in records:
        _, label = classify(r["name"], r.get("geo"))
        sn = cid_to_short.setdefault(r["cid"], short_name(r["name"]))
        camp_key = f"{label}|||{sn}"
        for key in (label, camp_key):
            if r["ds"] in recent_dates:
                agg[key]["r_spend"] += r["spend"]
                roi_spend = r.get("roi_spend", r["spend"])
                if r["roi"] and r["roi"]>0 and roi_spend>0:
                    agg[key]["r_ws"]  += roi_spend
                    agg[key]["r_wsr"] += r["roi"] * roi_spend
            elif r["ds"] in prev_dates:
                agg[key]["p_spend"] += r["spend"]
                roi_spend = r.get("roi_spend", r["spend"])
                if r["roi"] and r["roi"]>0 and roi_spend>0:
                    agg[key]["p_ws"]  += roi_spend
                    agg[key]["p_wsr"] += r["roi"] * roi_spend

    grp_ws  = sum(b["r_ws"]  for k,b in agg.items() if "|||" not in k)
    grp_wsr = sum(b["r_wsr"] for k,b in agg.items() if "|||" not in k)
    overall_roi = grp_wsr / grp_ws if grp_ws > 0 else 5.0

    # 日内波动（仅7天窗口有意义）
    daily_roi = defaultdict(lambda: defaultdict(lambda: {"ws":0,"wsr":0}))
    for r in records:
        if r["ds"] not in recent_dates: continue
        _, label = classify(r["name"], r.get("geo"))
        roi_spend = r.get("roi_spend", r["spend"])
        if r["roi"] and r["roi"]>0 and roi_spend>0:
            daily_roi[label][r["ds"]]["ws"]  += roi_spend
            daily_roi[label][r["ds"]]["wsr"] += r["roi"] * roi_spend

    def daily_cv(label):
        vals = [b["wsr"]/b["ws"] for b in daily_roi[label].values() if b["ws"]>0]
        if len(vals) < 3: return None
        mean = sum(vals)/len(vals)
        std  = (sum((v-mean)**2 for v in vals)/len(vals))**0.5
        return round(std/mean*100, 1) if mean > 0 else None

    # 花费门槛按天数等比缩放
    SPEND_MIN_GROUP = max(50,  int(400 * compare_days / 7))
    SPEND_MIN_CAMP  = max(20,  int(150 * compare_days / 7))

    signals = []
    for key, b in agg.items():
        is_camp   = "|||" in key
        spend_min = SPEND_MIN_CAMP if is_camp else SPEND_MIN_GROUP
        if b["r_spend"] < spend_min: continue

        r_roi = b["r_wsr"] / b["r_ws"] if b["r_ws"] > 0 else None
        p_roi = b["p_wsr"] / b["p_ws"] if b["p_ws"] > 0 else None
        chg   = round((r_roi - p_roi) / p_roi * 100, 1) if (r_roi and p_roi) else None

        if is_camp:
            group_label, label = key.split("|||", 1)
        else:
            group_label = label = key

        cv = daily_cv(group_label) if (not is_camp and compare_days >= 7) else None

        sig = None
        if cv is not None and cv > 60:
            sig = {"level":"anomaly",      "tag":"日内ROI波动异常",
                   "action":"ROI日间波动剧烈，建议核查数据或投放稳定性","priority":2}
        elif chg is not None and chg <= -30:
            sig = {"level":"critical",     "tag":"ROI大幅下滑",
                   "action":"建议大幅削减预算或暂停，排查素材/受众/竞争变化","priority":1}
        elif chg is not None and chg <= -15:
            sig = {"level":"warning",      "tag":"ROI明显下滑",
                   "action":"建议适当降低预算，持续观察 2-3 天","priority":2}
        elif r_roi is not None and r_roi < overall_roi*0.65 and b["r_spend"] > spend_min*2:
            sig = {"level":"warning",      "tag":"ROI持续偏低",
                   "action":"ROI低于整体均值35%以上，建议审视投放策略","priority":3}
        elif chg is not None and chg >= 80:
            sig = {"level":"anomaly",      "tag":"ROI异常跳升",
                   "action":"涨幅超80%，可能是数据异常或偶发因素，需二次确认","priority":2}
        elif chg is not None and chg >= 20:
            sig = {"level":"opportunity",  "tag":"ROI显著提升",
                   "action":"表现持续改善，建议增加预算放量","priority":1}
        elif chg is not None and chg >= 10 and r_roi and r_roi > overall_roi:
            sig = {"level":"opportunity",  "tag":"ROI稳步提升",
                   "action":"高于均值且持续提升，可适当加量","priority":2}

        if sig:
            signals.append({
                "key": key, "label": label, "group": group_label,
                "is_campaign": is_camp,
                "r_spend": round(b["r_spend"], 0),
                "r_roi":   round(r_roi, 2) if r_roi else None,
                "p_roi":   round(p_roi, 2) if p_roi else None,
                "chg": chg, "cv": cv, **sig,
            })

    level_order = {"critical":0,"warning":1,"anomaly":2,"opportunity":3}
    signals.sort(key=lambda s: (level_order[s["level"]], s["priority"], -s["r_spend"]))

    meta = {
        "recent":      f"{recent_start.strftime('%m/%d')}–{end_dt.strftime('%m/%d')}",
        "prev":        f"{prev_start.strftime('%m/%d')}–{prev_end.strftime('%m/%d')}",
        "overall_roi": round(overall_roi, 2),
        "n_issues":    sum(1 for s in signals if s["level"] in ("critical","warning")),
        "n_opps":      sum(1 for s in signals if s["level"] == "opportunity"),
        "n_anomalies": sum(1 for s in signals if s["level"] == "anomaly"),
    }
    return signals, meta

def compute_all_signals(records):
    result = {}
    for n in (1, 3, 7):
        sigs, meta = _compute_signals_for_window(records, n)
        result[str(n)] = {"signals": sigs, "meta": meta}
    # 用7天的 overall_roi 作为全局参考
    overall_roi = result["7"]["meta"]["overall_roi"]
    return result, overall_roi

# ─── 颜色 ────────────────────────────────────────────────────────────────────
PROJECT_COLORS = {
    "EU10":    {"bar": "rgba(99,102,241,0.75)",  "line": "#4f46e5"},
    "海托":    {"bar": "rgba(239,68,68,0.75)",   "line": "#dc2626"},
    "欧洲本地": {"bar": "rgba(16,185,129,0.75)", "line": "#059669"},
    "JBP":     {"bar": "rgba(245,158,11,0.75)",  "line": "#d97706"},
}
PALETTE = [
    (59,130,246),(245,158,11),(139,92,246),(236,72,153),(20,184,166),
    (249,115,22),(132,204,22),(6,182,212),(168,85,247),(34,197,94),
    (234,179,8),(239,68,68),(14,165,233),(251,191,36),(16,185,129),(100,116,139),
]
def rgb(r,g,b,a=1): return f"rgba({r},{g},{b},{a})"
def country_color(i):
    r,g,b = PALETTE[i % len(PALETTE)]
    return rgb(r,g,b,0.75), rgb(r,g,b,1)

# ─── 构建完整数据包 ──────────────────────────────────────────────────────────
def build_data(records):
    all_countries, all_projects = set(), set()
    for r in records:
        kind, label = classify(r["name"], r.get("geo"))
        (all_projects if kind == "project" else all_countries).add(label)

    country_list = sorted(all_countries)
    c_colors = {c: country_color(i) for i, c in enumerate(country_list)}
    p_colors = {p: (PROJECT_COLORS.get(p,{"bar":rgb(100,100,100,.75),"line":"#555"})["bar"],
                    PROJECT_COLORS.get(p,{"bar":rgb(100,100,100,.75),"line":"#555"})["line"])
                for p in all_projects}
    all_colors = {**{k:{"bar":bc,"line":lc} for k,(bc,lc) in c_colors.items()},
                  **{k:{"bar":bc,"line":lc} for k,(bc,lc) in p_colors.items()}}

    result = {}
    windows = [("all", get_all_dates(records))] + [(str(n), get_window(records, n)) for n in (7, 14, 30)]
    for key, dates in windows:
        labels = fmt_dates(dates)
        proj, country, campaigns = aggregate(records, dates)
        platform = build_platform_series(records, dates)

        def make_ds(series, colors_map):
            bars, lines = [], []
            for lbl in sorted(series.keys()):
                bc = colors_map.get(lbl,{}).get("bar", rgb(100,100,100,.75))
                lc = colors_map.get(lbl,{}).get("line","#555")
                d  = series[lbl]
                bars.append({"label":lbl,"data":d["spend"],"backgroundColor":bc,
                             "borderColor":lc,"borderWidth":1,"yAxisID":"ySpend",
                             "type":"bar","stack":"spend"})
                lines.append({"label":lbl,"data":d["roi"],"borderColor":lc,
                              "backgroundColor":"transparent","borderWidth":2.5,
                              "pointRadius":4,"pointHoverRadius":6,"tension":0.3,
                              "yAxisID":"yROI","type":"line","spanGaps":True})
            return bars + lines

        def make_camp_ds(group_camps):
            bars, lines = [], []
            for i, (lbl, d) in enumerate(sorted(group_camps.items())):
                r2,g2,b2 = PALETTE[i % len(PALETTE)]
                bc,lc = rgb(r2,g2,b2,0.7), rgb(r2,g2,b2,1)
                bars.append({"label":lbl,"data":d["spend"],"backgroundColor":bc,
                             "campaignId": d["cid"], "gmv": d["gmv"],
                             "borderColor":lc,"borderWidth":1,"yAxisID":"ySpend",
                             "type":"bar","stack":"spend"})
                line_ds = {"label":lbl,"data":d["roi"],"borderColor":lc,
                              "backgroundColor":"transparent","borderWidth":2.5,
                              "pointRadius":4,"pointHoverRadius":6,"tension":0.3,
                              "yAxisID":"yROI","type":"line","spanGaps":True}
                if d.get("rebate_roi"):
                    line_ds["rebateRoi"] = d["rebate_roi"]
                lines.append(line_ds)
            return bars + lines

        def summ(series):
            out = {}
            for lbl, d in series.items():
                tot_spend = sum(s for s in d["spend"] if s)
                tot_gmv   = sum(g for g in d.get("gmv", []) if g)
                # 整体（窗口）ROI = Σ24h_gmv / Σ花费（花费加权，不是每日 ROI 简单平均）
                out[lbl] = {"spend": round(tot_spend, 0),
                            "roi":   round(tot_gmv / tot_spend, 2) if tot_spend > 0 else None}
            return out

        all_camp_ds = {g: make_camp_ds(gc) for g, gc in campaigns.items()}
        platform_ds = [
            {"label": "平台消耗(Moloco local date)", "data": platform["spend"],
             "backgroundColor": "rgba(14,165,233,0.42)", "borderColor": "#0ea5e9",
             "borderWidth": 1, "yAxisID": "ySpend", "type": "bar", "stack": "spend"},
            {"label": "平台 ROI", "data": platform["roi"],
             "borderColor": "#059669", "backgroundColor": "transparent",
             "borderWidth": 3, "pointRadius": 4, "pointHoverRadius": 6, "tension": 0.3,
             "yAxisID": "yROI", "type": "line", "spanGaps": True},
        ]

        result[key] = {
            "dates":           dates,
            "labels":          labels,
            "platform":        {**platform, "ds": platform_ds},
            "proj_ds":         make_ds(proj,    all_colors),
            "country_ds":      make_ds(country, all_colors),
            "proj_summary":    summ(proj),
            "country_summary": summ(country),
            "group_summary":   {**summ(proj), **summ(country)},
            "camp_ds":         all_camp_ds,
            "c_colors":        {k:{"bar":bc,"line":lc} for k,(bc,lc) in c_colors.items()},
            "p_colors":        {k:{"bar":bc,"line":lc} for k,(bc,lc) in p_colors.items()},
            "all_colors":      all_colors,
            "proj_raw":        dict(proj),
            "country_raw":     dict(country),
        }
    return result

# ─── HTML ─────────────────────────────────────────────────────────────────────
class MarketTable(html_parser.HTMLParser):
    """Read only the date/region/country grid, not report summaries or scripts."""

    def __init__(self):
        super().__init__()
        self.rows = []
        self.inside = False
        self.row = self.cell = None

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == "table":
            self.inside = attrs.get("id") == "t3"
        if not self.inside:
            return
        if tag == "tr":
            self.row = (attrs, [])
        elif self.row and tag in ("th", "td"):
            self.cell = []
            self.width = int(attrs.get("colspan", "1"))
            if not 1 <= self.width <= 64:
                raise ValueError("报表列宽异常")

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)

    def handle_endtag(self, tag):
        if not self.inside:
            return
        if tag in ("th", "td") and self.cell is not None:
            self.row[1].extend(["".join(self.cell).strip()] * self.width)
            self.cell = None
        elif tag == "tr" and self.row:
            self.rows.append(self.row)
            self.row = None
        elif tag == "table":
            self.inside = False


def parse_market_report(content):
    parser = MarketTable()
    parser.feed(content)
    parser.close()
    if len(parser.rows) < 3:
        raise ValueError("未找到分天大盘表 t3")
    groups, headers = [values for _, values in parser.rows[:2]]
    if len(groups) != len(headers):
        raise ValueError("大盘表头列数不一致")
    # A repeated name (e.g. DAC成本) means a different thing in each group.
    aliases = {"roi": "roi", "24hroi": "roi", "sessroi": "session",
               "sessionroi": "session", "dac成本": "cost", "客单价": "aov",
               "花费": "spend", "dac": "dac", "gmv": "gmv"}
    idx = {}
    for i, (g, h) in enumerate(zip(groups, headers)):
        field = aliases.get("".join(h.lower().split()))
        if g in ("Moloco", "大盘") and field:
            idx[g, field] = i
    metrics = ("roi", "cost", "aov", "session")
    for group in ("Moloco", "大盘"):
        for key in metrics[:3]:
            if (group, key) not in idx:
                raise ValueError(f"大盘表缺少 {group} {key}")
    if ("Moloco", "spend") not in idx:
        raise ValueError("报表缺少 Moloco 花费")

    rows = []
    seen = set()
    for attrs, values in parser.rows[2:]:
        ds = attrs.get("data-ds")
        if not ds:  # Skip period averages.
            continue
        if len(values) != len(headers) or not re.fullmatch(r"\d{8}", ds):
            raise ValueError(f"{ds} 列数或日期异常")
        datetime.strptime(ds, "%Y%m%d")
        region = attrs.get("data-region", "")
        country = attrs.get("data-country", "")
        if country and (not region or not re.fullmatch("[A-Z]{2,3}", country)):
            raise ValueError(f"{ds} 国家与片区不匹配")
        key = (ds, region, country)
        if key in seen:
            raise ValueError(f"{key} 报表行重复")
        seen.add(key)

        def number(g, k):
            pos = idx.get((g, k))
            if pos is None:
                return None
            raw = values[pos].replace(",", "").strip()
            if raw in ("", "—", "-", "待启动", "N/A"):
                return None
            if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", raw):
                raise ValueError(f"{ds} {g} {k} 非数值")
            return float(raw)

        rows.append(dict(ds=ds, region=region, country=country,
                         tier=attrs.get("data-lvl", ""),
                         spend=number("Moloco", "spend"), dac=number("Moloco", "dac"),
                         gmv=number("Moloco", "gmv"),
                         moloco={k: number("Moloco", k) for k in metrics},
                         market={k: number("大盘", k) for k in metrics}))
    if not rows or any((r["ds"], "", "") not in seen for r in rows):
        raise ValueError("缺少日期汇总")
    source = max(r["ds"] for r in rows)
    for row in rows:
        row["source"] = source
    return rows


MARKET_MARKER = '<script type="application/json" id="market-data">'


def load_market_data(downloads, previous):
    # Keep past dates even if the downloaded weekly reports have been archived.
    merged = {}
    def merge(rows):
        for row in rows:
            key = (row["ds"], row["region"], row["country"])
            if key not in merged or row["source"] >= merged[key]["source"]:
                merged[key] = row

    if previous.exists():
        with previous.open(encoding="utf-8") as f:
            for line in f:
                if line.startswith(MARKET_MARKER):
                    merge(json.loads(line[len(MARKET_MARKER):].split("</script>", 1)[0]))
                    break
    files = [p for p in downloads.glob("*AE合作Moloco近期数据-v1.*.html")
             if re.fullmatch(r"(?:\d+-)?AE合作Moloco近期数据-v1\.\d{8}(?: \(\d+\))?\.html", p.name)]
    for path in sorted(files, key=lambda p: (p.stat().st_mtime_ns, p.name)):
        try:
            merge(parse_market_report(path.read_text(encoding="utf-8-sig")))
        except (OSError, ValueError) as exc:
            print(f"  [大盘] 跳过 {path.name}：{exc}", file=sys.stderr)
    if files and not merged:
        raise ValueError("无法读取大盘数据，保留原看板")
    print(f"  [大盘] {len(files)} 份报告 · {len({k[0] for k in merged})} 天 · {len(merged)} 行")
    return list(merged.values())


def generate_html(data_json, all_signals_json, dac_json, dau_cost_json, rebate_json, forecast_srcdoc, generated_at):
    market_data = load_market_data(DOWNLOADS, Path(OUTPUT_FILE))
    market_json = json.dumps(market_data, ensure_ascii=False, allow_nan=False, separators=(",", ":")).replace("<", "\\u003c")
    market_panel = (REPO_DIR / "market.html").read_text(encoding="utf-8")
    dashboard_css = (REPO_DIR / "dashboard.css").read_text(encoding="utf-8")
    dashboard_js = (REPO_DIR / "dashboard.js").read_text(encoding="utf-8")
    return f"""<!DOCTYPE html>
<html lang="zh">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>阿里投放数据看板</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
<style>
{dashboard_css}
</style>
</head>
<body>

<!-- ══ 密码保护 ══ -->
<div id="lock-screen" style="
  position:fixed;inset:0;z-index:9999;
  background:linear-gradient(135deg,#1e293b,#334155);
  display:flex;align-items:center;justify-content:center;
">
  <div style="background:#fff;border-radius:16px;padding:40px 48px;
              box-shadow:0 20px 60px rgba(0,0,0,.4);text-align:center;width:320px">
    <div style="font-size:32px;margin-bottom:8px">🔒</div>
    <div style="font-size:18px;font-weight:700;color:#0f172a;margin-bottom:4px">投放数据看板</div>
    <div style="font-size:13px;color:#64748b;margin-bottom:24px">AliExpress Moloco</div>
    <input id="pwd-input" type="password" placeholder="请输入访问密码"
      style="width:100%;padding:10px 14px;border:1.5px solid #e2e8f0;border-radius:8px;
             font-size:14px;outline:none;box-sizing:border-box;margin-bottom:12px"
      onkeydown="if(event.key==='Enter')checkPwd()"
    >
    <div id="pwd-err" style="color:#dc2626;font-size:12px;margin-bottom:10px;display:none">密码错误，请重试</div>
    <button onclick="checkPwd()" style="
      width:100%;padding:10px;background:#4f46e5;color:#fff;border:none;
      border-radius:8px;font-size:14px;font-weight:600;cursor:pointer">
      进入
    </button>
  </div>
</div>

<script>
(function(){{
  const PWD = "moloco2026";
  const KEY = "ali_dash_auth";
  if (sessionStorage.getItem(KEY) === "1") {{
    document.getElementById("lock-screen").style.display = "none";
  }}
  window.checkPwd = function() {{
    const val = document.getElementById("pwd-input").value;
    if (val === PWD) {{
      sessionStorage.setItem(KEY, "1");
      document.getElementById("lock-screen").style.display = "none";
    }} else {{
      document.getElementById("pwd-err").style.display = "block";
      document.getElementById("pwd-input").value = "";
      document.getElementById("pwd-input").focus();
    }}
  }};
  setTimeout(() => document.getElementById("pwd-input").focus(), 100);
}})();
</script>

<div class="header">
  <h1>AliExpress Moloco 投放数据看板</h1>
  <div class="meta">数据更新: {generated_at}</div>
</div>

<div class="topbar">
  <button type="button" class="tab active" onclick="switchTab('home')">首页</button>
  <button type="button" class="tab" onclick="switchTab('market')">大盘监测</button>
  <button type="button" class="tab" onclick="switchTab('project')">项目视图</button>
  <button type="button" class="tab" onclick="switchTab('country')">国家视图</button>
  <button type="button" class="tab" onclick="switchTab('dau')">DAU 成本</button>
  <button type="button" class="tab" onclick="switchTab('dac')">DAC 成本</button>
  <button type="button" class="tab" onclick="switchTab('rebate')">返点后监测</button>
  <button type="button" class="tab" onclick="switchTab('forecast')">ROI 预测</button>
  <div class="period-bar">
    <button class="pbtn" data-period="3" onclick="setPeriod(3)">过去 3 天</button>
    <button class="pbtn" data-period="7" onclick="setPeriod(7)">过去 7 天</button>
    <button class="pbtn active" data-period="14" onclick="setPeriod(14)">过去 14 天</button>
    <button class="pbtn" data-period="30" onclick="setPeriod(30)">过去 30 天</button>
    <button class="pbtn" data-period="all" onclick="setPeriod('all')">全部</button>
    <div class="date-range-bar">
      <input id="date-start" aria-label="开始日期" class="date-input" type="date" onchange="setCustomDateRange()">
      <span class="range-sep">至</span>
      <input id="date-end" aria-label="结束日期" class="date-input" type="date" onchange="setCustomDateRange()">
    </div>
  </div>
</div>

{MARKET_MARKER}{market_json}</script>
{market_panel}

<main id="panel-home" class="panel active"></main>
<main id="panel-project" class="panel"></main>
<main id="panel-country" class="panel"></main>
<main id="panel-dau" class="panel"></main>
<main id="panel-dac" class="panel"></main>
<main id="panel-rebate" class="panel"></main>
<div id="panel-forecast" class="panel">
  <div class="dash-head"><h2>ROI 与 DAC 成本预测</h2><span id="forecast-date"></span></div>
  <iframe id="forecast-frame" class="forecast-frame" title="阿里24H ROI与DAC成本预测"
    srcdoc="{forecast_srcdoc}"></iframe>
</div>

<script>
const ALL         = {data_json};
const ALL_SIGNALS = {all_signals_json};
const DAC_DATA    = {dac_json};
const DAU_COST_DATA = {dau_cost_json};
const REBATE_DATA = {rebate_json};

let period = 14;
let activeTab = "home";

if (typeof ChartDataLabels !== "undefined") Chart.register(ChartDataLabels);

const BASE_DATA = ALL["all"] || ALL["30"] || ALL["14"] || ALL["7"] || {{}};
const ALL_DATES = BASE_DATA.dates || [];
let dateStart = null;
let dateEnd = null;

function dsToInput(ds) {{
  return ds ? `${{ds.slice(0,4)}}-${{ds.slice(4,6)}}-${{ds.slice(6,8)}}` : "";
}}

function inputToDs(v) {{
  return (v || "").replaceAll("-", "");
}}

function rangeDates() {{
  return activeTab === "market" && marketView.dates.length ? marketView.dates : ALL_DATES;
}}

function setDateInputs() {{
  const dates = rangeDates();
  const s = document.getElementById("date-start");
  const e = document.getElementById("date-end");
  if (!s || !e || !dates.length) return;
  const min = dsToInput(dates[0]);
  const max = dsToInput(dates[dates.length - 1]);
  [s, e].forEach(el => {{ el.min = min; el.max = max; }});
  s.value = dsToInput(dateStart);
  e.value = dsToInput(dateEnd);
}}

function updatePeriodButtons() {{
  document.querySelectorAll(".pbtn").forEach(b => {{
    b.classList.toggle("active", String(b.dataset.period) === String(period));
  }});

}}

function setRangeToLast(n) {{
  const dates = rangeDates();
  if (!dates.length) return;
  const endIdx = dates.length - 1;
  const startIdx = Math.max(0, dates.length - Number(n));
  dateStart = dates[startIdx];
  dateEnd = dates[endIdx];
}}

function setFullRange() {{
  const dates = rangeDates();
  if (!dates.length) return;
  dateStart = dates[0];
  dateEnd = dates[dates.length - 1];
}}

function setCustomDateRange() {{
  const s = inputToDs(document.getElementById("date-start").value);
  const e = inputToDs(document.getElementById("date-end").value);
  if (!s || !e) return;
  dateStart = s <= e ? s : e;
  dateEnd = s <= e ? e : s;
  period = "custom";
  setDateInputs();
  updatePeriodButtons();
  renderActive();
}}

function setPeriod(n) {{
  period = n;
  if (n === "all") setFullRange();
  else setRangeToLast(n);
  setDateInputs();
  updatePeriodButtons();
  renderActive();
}}

function getSliceRange(dates) {{
  if (!dates || !dates.length) return [0, -1];
  const start = dateStart || dates[0];
  const end = dateEnd || dates[dates.length - 1];
  let s = dates.findIndex(d => d >= start);
  let e = -1;
  for (let i = dates.length - 1; i >= 0; i--) {{
    if (dates[i] <= end) {{ e = i; break; }}
  }}
  if (s < 0 || e < s) return [0, -1];
  return [s, e];
}}

function sliceArr(arr, s, e) {{
  return (arr || []).slice(s, e + 1);
}}

function sumVals(arr) {{
  return (arr || []).reduce((s, v) => s + (Number(v) || 0), 0);
}}

function fmtDauCost(v) {{
  if (v === null || v === undefined || Number.isNaN(Number(v))) return "-";
  return "$" + Number(v).toLocaleString(undefined, {{minimumFractionDigits: 2, maximumFractionDigits: 2}});
}}

function sliceDataset(ds, s, e) {{
  return {{
    ...ds,
    data: sliceArr(ds.data, s, e),
    gmv: ds.gmv ? sliceArr(ds.gmv, s, e) : undefined,
    rebateRoi: ds.rebateRoi ? sliceArr(ds.rebateRoi, s, e) : ds.rebateRoi,
  }};
}}

function sliceCampDatasets(arr, s, e) {{
  const sliced = (arr || []).map(ds => sliceDataset(ds, s, e));
  const activeLabels = new Set();
  sliced.forEach(ds => {{
    if (ds.yAxisID === "ySpend" && sumVals(ds.data) > 0) activeLabels.add(ds.label);
  }});
  return sliced.filter(ds => activeLabels.has(ds.label));
}}

function sliceSeriesMap(seriesMap, s, e) {{
  const out = {{}};
  Object.entries(seriesMap || {{}}).forEach(([k, v]) => {{
    out[k] = {{
      ...v,
      spend: sliceArr(v.spend, s, e),
      roi:   sliceArr(v.roi,   s, e),
      gmv:   sliceArr(v.gmv,   s, e),
    }};
  }});
  return out;
}}

function summarizeSeriesMap(seriesMap) {{
  const out = {{}};
  Object.entries(seriesMap || {{}}).forEach(([k, v]) => {{
    const spend = sumVals(v.spend);
    const gmv = sumVals(v.gmv);
    if (spend > 0) out[k] = {{spend: Math.round(spend), roi: gmv > 0 ? Number((gmv / spend).toFixed(2)) : null}};
  }});
  return out;
}}

function getFilteredData() {{
  const base = BASE_DATA;
  const dates = base.dates || [];
  const [s, e] = getSliceRange(dates);
  if (e < s) return {{...base, dates: [], labels: [], proj_summary: {{}}, country_summary: {{}}, group_summary: {{}}}};
  const labels = sliceArr(base.labels, s, e);
  const fd = {{
    ...base,
    dates: sliceArr(dates, s, e),
    labels,
    proj_ds: (base.proj_ds || []).map(ds => sliceDataset(ds, s, e)),
    country_ds: (base.country_ds || []).map(ds => sliceDataset(ds, s, e)),
    proj_raw: sliceSeriesMap(base.proj_raw, s, e),
    country_raw: sliceSeriesMap(base.country_raw, s, e),
    camp_ds: {{}},
  }};
  fd.proj_summary = summarizeSeriesMap(fd.proj_raw);
  fd.country_summary = summarizeSeriesMap(fd.country_raw);
  fd.group_summary = {{...fd.proj_summary, ...fd.country_summary}};
  Object.entries(base.camp_ds || {{}}).forEach(([g, arr]) => {{
    const activeCampDs = sliceCampDatasets(arr, s, e);
    if (activeCampDs.length) fd.camp_ds[g] = activeCampDs;
  }});
  const p = base.platform || {{}};
  const spend = sliceArr(p.spend, s, e);
  const gmv = sliceArr(p.gmv, s, e);
  const roi = sliceArr(p.roi, s, e);
  const totalSpend = sumVals(spend);
  const totalGmv = sumVals(gmv);
  fd.platform = {{
    ...p,
    spend, gmv, roi,
    ds: (p.ds || []).map(ds => sliceDataset(ds, s, e)),
    summary: {{
      spend: Math.round(totalSpend),
      gmv: Math.round(totalGmv),
      roi: totalSpend > 0 && totalGmv > 0 ? Number((totalGmv / totalSpend).toFixed(2)) : null,
    }},
  }};
  return fd;
}}

function sliceDacEntity(entity, s, e, labelCount) {{
  const spendSeries = sliceArr(entity.spend_series, s, e);
  const dacSeries = sliceArr(entity.dac_series, s, e);
  const costSeries = sliceArr(entity.cost_series, s, e);
  const gmvSeries = sliceArr(entity.gmv_series, s, e);
  const roiSeries = sliceArr(entity.roi_series, s, e);
  const cost = sumVals(spendSeries);
  const dac = sumVals(dacSeries);
  const gmv = sumVals(gmvSeries);
  return {{
    ...entity,
    cost: Math.round(cost),
    dac: Math.round(dac),
    dac_cost: dac > 0 ? Number((cost / dac).toFixed(2)) : null,
    gmv: Math.round(gmv),
    roi: cost > 0 && gmv > 0 ? Number((gmv / cost).toFixed(2)) : null,
    daily_spend: labelCount > 0 ? Math.round(cost / labelCount) : 0,
    spend_series: spendSeries,
    dac_series: dacSeries,
    cost_series: costSeries,
    gmv_series: gmvSeries,
    roi_series: roiSeries,
  }};
}}

function getFilteredDacData() {{
  const base = DAC_DATA["all"] || DAC_DATA["14"] || {{}};
  const dates = base.dates || [];
  const [s, e] = getSliceRange(dates);
  if (e < s) return {{labels: [], country_summary: {{}}, country_daily: {{}}, camp_daily: {{}}, dac_special: {{}}}};
  const labels = sliceArr(base.labels, s, e);
  const country_summary = {{}};
  const country_daily = {{}};
  Object.entries(base.country_metrics || {{}}).forEach(([c, m]) => {{
    const spend = sliceArr(m.spend_series, s, e);
    const dac = sliceArr(m.dac_series, s, e);
    const cost = sliceArr(m.cost_series, s, e);
    const tc = sumVals(spend);
    const td = sumVals(dac);
    if (td > 0) {{
      country_summary[c] = {{
        cost: Math.round(tc),
        dac: Math.round(td),
        dac_cost: Number((tc / td).toFixed(2)),
        daily_spend: labels.length ? Math.round(tc / labels.length) : 0,
      }};
      country_daily[c] = cost;
    }}
  }});
  const camp_daily = {{}};
  Object.entries(base.camp_daily || {{}}).forEach(([c, camps]) => {{
    const out = {{}};
    Object.entries(camps || {{}}).forEach(([camp, vals]) => {{
      out[camp] = sliceArr(vals, s, e);
    }});
    if (Object.keys(out).length) camp_daily[c] = out;
  }});
  const sp = base.dac_special || {{}};
  const dac_special = {{}};
  if (sp.overall) dac_special.overall = sliceDacEntity(sp.overall, s, e, labels.length);
  if (sp.campaigns) {{
    dac_special.campaigns = {{}};
    Object.entries(sp.campaigns).forEach(([camp, entity]) => {{
      dac_special.campaigns[camp] = sliceDacEntity(entity, s, e, labels.length);
    }});
  }}
  return {{...base, dates: sliceArr(dates, s, e), labels, country_summary, country_daily, camp_daily, dac_special}};
}}

function getFilteredDauCostData() {{
  const base = (DAU_COST_DATA || {{}})["all"] || {{}};
  const dates = base.dates || [];
  const [s, e] = getSliceRange(dates);
  if (e < s) return {{labels: [], country_summary: {{}}, country_daily: {{}}, camp_daily: {{}}}};
  const labels = sliceArr(base.labels, s, e);
  const country_summary = {{}};
  const country_daily = {{}};
  Object.entries(base.country_metrics || {{}}).forEach(([c, m]) => {{
    const spend = sliceArr(m.spend_series, s, e);
    const dau = sliceArr(m.dau_series, s, e);
    const cost = sliceArr(m.cost_series, s, e);
    const tc = sumVals(spend);
    const td = sumVals(dau);
    if (td > 0) {{
      country_summary[c] = {{
        cost: Math.round(tc),
        dau: Math.round(td),
        dau_cost: Number((tc / td).toFixed(2)),
        daily_spend: labels.length ? Math.round(tc / labels.length) : 0,
      }};
      country_daily[c] = cost;
    }}
  }});
  const camp_daily = {{}};
  Object.entries(base.camp_daily || {{}}).forEach(([c, camps]) => {{
    const out = {{}};
    Object.entries(camps || {{}}).forEach(([camp, vals]) => {{
      const sliced = sliceArr(vals, s, e);
      if (sliced.some(v => v !== null && v !== undefined)) out[camp] = sliced;
    }});
    if (Object.keys(out).length) camp_daily[c] = out;
  }});
  return {{...base, dates: sliceArr(dates, s, e), labels, country_summary, country_daily, camp_daily}};
}}

function sliceRebateEntity(entity, indexes) {{
  const pick = arr => indexes.map(i => (arr || [])[i] ?? null);
  const spendSeries = pick(entity.spend_series);
  const gmvSeries = pick(entity.gmv_series);
  const spend = sumVals(spendSeries);
  const gmv = sumVals(gmvSeries);
  const result = {{
    ...entity,
    spend_series: spendSeries,
    gmv_series: gmvSeries,
    roi_series: indexes.map((_, j) =>
      Number(spendSeries[j]) > 0 ? Number((Number(gmvSeries[j] || 0) / Number(spendSeries[j])).toFixed(2)) : null),
    spend: Number(spend.toFixed(2)),
    gmv: Number(gmv.toFixed(2)),
    roi: spend > 0 ? Number((gmv / spend).toFixed(2)) : null,
  }};
  if (Array.isArray(entity.dac_series)) {{
    const dacSeries = pick(entity.dac_series);
    const dac = sumVals(dacSeries);
    result.dac_series = dacSeries;
    result.dac_cost_series = indexes.map((_, j) =>
      Number(dacSeries[j]) > 0 ? Number((Number(spendSeries[j] || 0) / Number(dacSeries[j])).toFixed(2)) : null);
    result.dac = Number(dac.toFixed(2));
    result.dac_cost = dac > 0 ? Number((spend / dac).toFixed(2)) : null;
  }}
  return result;
}}

function getFilteredRebateData() {{
  const base = REBATE_DATA || {{}};
  const dates = base.dates || [];
  const start = dateStart || base.start_ds || (dates[0] || "");
  const end = dateEnd || (dates[dates.length - 1] || "");
  const indexes = dates.map((d, i) => (d >= start && d <= end ? i : -1)).filter(i => i >= 0);
  if (!indexes.length) {{
    return {{...base, dates: [], labels: [], platform: {{}}, countries: {{}}, campaigns: {{}}, dac_campaigns: {{}}}};
  }}
  const sliceMap = source => Object.fromEntries(
    Object.entries(source || {{}}).map(([key, entity]) => [key, sliceRebateEntity(entity, indexes)])
  );
  return {{
    ...base,
    dates: indexes.map(i => dates[i]),
    labels: indexes.map(i => (base.labels || [])[i]),
    platform: sliceRebateEntity(base.platform || {{}}, indexes),
    countries: sliceMap(base.countries),
    campaigns: sliceMap(base.campaigns),
    dac_campaigns: sliceMap(base.dac_campaigns),
  }};
}}

function fmtUsd(v) {{
  return v === null || v === undefined || Number.isNaN(Number(v))
    ? "-"
    : "$" + Number(v).toLocaleString(undefined, {{maximumFractionDigits: 0}});
}}

function fmtDacCost(v) {{
  return v === null || v === undefined || Number.isNaN(Number(v))
    ? "-"
    : "$" + Number(v).toLocaleString(undefined, {{minimumFractionDigits: 2, maximumFractionDigits: 2}});
}}

function fmtRoi(v) {{
  return v === null || v === undefined || Number.isNaN(Number(v)) ? "-" : Number(v).toFixed(2) + "x";
}}

function fmtCount(v) {{
  return Number(v || 0).toLocaleString(undefined, {{maximumFractionDigits: 0}});
}}

function escHtml(v) {{
  return String(v ?? "").replace(/[&<>"']/g, ch => ({{
    "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#039;"
  }})[ch]);
}}

// ── Chart factory ────────────────────────────────────────────────────────────
function isWeekendDs(ds) {{
  const s = String(ds || "");
  if (s.length !== 8) return false;
  const d = new Date(Number(s.slice(0,4)), Number(s.slice(4,6)) - 1, Number(s.slice(6,8)));
  const day = d.getDay();
  return day === 0 || day === 6;
}}
function weekendTickFont(ctx) {{
  const idx = ctx && typeof ctx.index === "number" ? ctx.index : -1;
  const ds = ctx && ctx.chart && ctx.chart.data && ctx.chart.data.dates
    ? ctx.chart.data.dates[idx]
    : null;
  return {{size:12, weight:isWeekendDs(ds) ? "700" : "400"}};
}}
function weekendTickColor(ctx) {{
  const idx = ctx && typeof ctx.index === "number" ? ctx.index : -1;
  const ds = ctx && ctx.chart && ctx.chart.data && ctx.chart.data.dates
    ? ctx.chart.data.dates[idx]
    : null;
  return isWeekendDs(ds) ? "#111827" : "#64748b";
}}
function weekendXAxis() {{
  return {{grid:{{color:"rgba(0,0,0,.05)"}},ticks:{{font:weekendTickFont,color:weekendTickColor}}}};
}}

{dashboard_js}
</script>
</body>
</html>"""

# ─── 主程序 ───────────────────────────────────────────────────────────────────
def main():
    no_push = "--no-push" in sys.argv
    refresh_forecast()
    records      = load_data()
    data         = build_data(records)
    dac_data     = build_dac_data(records)
    dau_cost_data = build_dau_cost_data(records)
    rebate_data  = load_rebate_monitor_data(records)
    all_signals, overall_roi = compute_all_signals(records)

    data_json        = json.dumps(data,        ensure_ascii=False)
    all_signals_json = json.dumps(all_signals, ensure_ascii=False)
    dac_json         = json.dumps(dac_data,    ensure_ascii=False)
    dau_cost_json    = json.dumps(dau_cost_data, ensure_ascii=False)
    rebate_json      = json.dumps(rebate_data, ensure_ascii=False)
    forecast_srcdoc  = load_forecast_srcdoc()
    generated        = datetime.now().strftime("%Y-%m-%d %H:%M")
    html             = generate_html(
        data_json, all_signals_json, dac_json, dau_cost_json, rebate_json, forecast_srcdoc, generated
    )

    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        f.write(html)

    for n in (7, 14, 30):
        dates = get_window(records, n)
        print(f"  {n}天窗口: {dates[0] if dates else '?'} ~ {dates[-1] if dates else '?'} ({len(dates)}天)")
    m7 = all_signals["7"]["meta"]
    print(f"  信号(7天): {m7['n_issues']} 个问题, {m7['n_opps']} 个放量机会")
    print(f"\n✓ 看板已生成: {OUTPUT_FILE}")

    # ── 自动推送到 GitHub ──────────────────────────────────────────────────────
    if no_push:
        print("  (--no-push：仅本地生成 index.html，跳过 git 提交与推送)")
        return
    repo = str(REPO_DIR)
    try:
        subprocess.run(["git", "-C", repo, "add", "index.html", "generate_dashboard.py",
                        "data/rebate_monitor_snapshot.json"],
                       check=True, capture_output=True)
        msg = f"data: {datetime.now().strftime('%m/%d')} update"
        result = subprocess.run(["git", "-C", repo, "diff", "--cached", "--quiet"])
        if result.returncode != 0:  # 有变更才 commit
            subprocess.run(["git", "-C", repo, "commit", "-m", msg],
                           check=True, capture_output=True)
            subprocess.run(["git", "-C", repo, "push"], check=True, capture_output=True)
            print(f"✓ 已推送到 GitHub: https://zoeywang-066.github.io/ali-dashboard/")
        else:
            print("  (无变更，跳过推送)")
    except subprocess.CalledProcessError as e:
        print(f"  [警告] git 推送失败: {e.stderr.decode() if e.stderr else e}")

if __name__ == "__main__":
    main()
