# -*- coding: utf-8 -*-
"""
教育学 SSCI 期刊指标网站 —— 季度 Excel 一键同步工具
每 3 个月更新 Excel 后，双击 `一键从Excel更新网页数据.bat` 或运行本脚本：
1. 自动寻找本文件夹内最新的 Education_JCR*.xlsx（或命令行指定路径）
2. 校验并解析《总表》及《双智能体背对背核验日志》（若有）
3. 自动将旧版数据归档到 snapshots/ 目录，计算季度字段变更日志
4. 生成全新的 journals_data.js（网页双击 index.html 即可离线直接读取，无 CORS 限制）
"""
import glob
import json
import os
import re
import sys
from datetime import datetime, timedelta
import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_JS_PATH = os.path.join(BASE_DIR, "journals_data.js")
SNAPSHOT_DIR = os.path.join(BASE_DIR, "snapshots")

STOP_WORDS = {"of", "in", "the", "and", "for", "on", "to", "a", "an", "de", "la", "las", "el", "en", "fur", "für", "der", "und", "za", "i", "ve"}

def find_excel(cli_arg=None):
    if cli_arg and os.path.exists(cli_arg):
        return cli_arg
    cands = [p for p in glob.glob(os.path.join(BASE_DIR, "*.xlsx")) if not os.path.basename(p).startswith("~$")]
    if not cands:
        raise FileNotFoundError(f"在目录中未找到 .xlsx 文件: {BASE_DIR}")
    # Prefer Education_JCR*, else most recently modified
    jcr_cands = [p for p in cands if "Education_JCR" in os.path.basename(p)]
    pool = jcr_cands if jcr_cands else cands
    pool.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return pool[0]

def make_short_label(name, arrb, used):
    if arrb and str(arrb).strip() and str(arrb).strip() not in ("—", "-"):
        cand = str(arrb).strip()
        used.add(cand.upper())
        return cand
    # Build clean acronym from Journal name
    clean = re.sub(r"[^A-Za-z0-9\s&-]", " ", str(name))
    words = [w for w in clean.split() if w]
    if len(words) == 1:
        cand = words[0][:10]
    else:
        sig = [w for w in words if w.lower() not in STOP_WORDS and w != "&"]
        if not sig:
            sig = words
        cand = "".join(w[0].upper() for w in sig[:5])
        if len(cand) < 2 and len(words) >= 1:
            cand = words[0][:4].upper()
    base = cand
    idx = 2
    while cand.upper() in used:
        cand = f"{base}{idx}"
        idx += 1
    used.add(cand.upper())
    return cand

def normalize_publisher_group(pub):
    p = str(pub or "").upper()
    if "TAYLOR" in p or "ROUTLEDGE" in p:
        return "Taylor & Francis"
    if "SPRINGER" in p or "BMC" in p or "PALGRAVE" in p or "NATURE" in p:
        return "Springer Nature"
    if "SAGE" in p:
        return "SAGE"
    if "WILEY" in p:
        return "Wiley"
    if "ELSEVIER" in p or "PERGAMON" in p:
        return "Elsevier"
    if "EMERALD" in p:
        return "Emerald"
    if "CAMBRIDGE" in p:
        return "Cambridge Univ. Press"
    if "OXFORD" in p:
        return "Oxford Univ. Press"
    if "CHICAGO" in p or "JOHNS HOPKINS" in p or "MIT PRESS" in p or "HARVARD" in p or "UNIV" in p:
        return "大学出版社"
    return "学会/独立出版"

def parse_word_limit(text):
    """Parse structured word limit metadata for manuscript word-count matching (both ZH and EN display)."""
    if not text or not str(text).strip():
        return {"type": "unknown", "max_words_est": None, "display": "未说明", "display_en": "Not specified", "unlimited": False}
    t = str(text).strip()
    tl = t.lower()
    if "不接受自由投稿" in t or "does not accept unsolicited" in tl:
        return {"type": "invited", "max_words_est": None, "display": "仅限特邀/专题提案", "display_en": "Invited / Proposals only", "unlimited": False}
    if any(k in tl for k in ["无限制", "无硬性", "无固定", "no strict", "no rigid", "no word limit", "no fixed", "unrestricted", "not impose a strict", "does not enforce strict",
                             "no formal word limit", "no explicit manuscript length limit", "no explicit word limit",
                             "未设正文字数限制", "未规定硬性", "未设硬性"]):
        t_head = re.split(r"(?:abstract|摘要|brief report|short report|rapid communication|comment|book review|书评|短评|notes)", t, maxsplit=1, flags=re.I)[0]
        nums = [int(x.replace(",", "").replace(".", "")) for x in re.findall(r"(?<!\d)(\d{1,2}[,.]\d{3})(?!\d)", t_head)]
        nums = [n for n in nums if 1500 <= n <= 25000]
        disp = f"无硬性上限（常见约 {max(nums):,} 词）" if nums else "无限制"
        disp_en = f"No strict cap (~{max(nums):,} words)" if nums else "No strict limit"
        return {"type": "unlimited", "max_words_est": 99999, "display": disp, "display_en": disp_en, "unlimited": True}
    if t in ("未说明", "未标注"):
        return {"type": "unknown", "max_words_est": None, "display": "未说明", "display_en": "Not specified", "unlimited": False}
    if "已停刊" in t or "discontinued" in tl:
        return {"type": "other", "max_words_est": None, "display": "已停刊", "display_en": "Discontinued", "unlimited": False}

    t_norm = re.sub(r"(\d)[,.](\d{3})(?!\d)", r"\1\2", t)
    t_main = re.split(r"(?:abstract|摘要|brief report|short report|rapid communication|comment|book review|书评|短评|notes)", t_norm, maxsplit=1, flags=re.I)[0]
    if not re.search(r"\d", t_main):
        t_main = t_norm

    m_char = re.findall(r"(\d{4,6})\s*(?:characters?|字符)", t_main, re.I)
    if m_char:
        mx_c = max(int(x) for x in m_char)
        est_w = int(round(mx_c / 6.5))
        return {"type": "chars", "max_words_est": est_w, "display": f"≤ {mx_c:,} 字符 (约 {est_w:,} 词)", "display_en": f"≤ {mx_c:,} chars (~{est_w:,} w)", "unlimited": False}

    m_words = re.findall(r"(\d{3,5})\s*(?:–|-|to|至|~)?\s*(\d{3,5})?\s*(?:raw\s+)?(?:words?|词|字)", t_main, re.I)
    word_vals = []
    for a, b in m_words:
        if a and 1000 <= int(a) <= 30000:
            word_vals.append(int(a))
        if b and 1000 <= int(b) <= 30000:
            word_vals.append(int(b))
    for a, b in re.findall(r"between\s+(\d{3,5})\s+and\s+(\d{3,5})\s*words?", t_main, re.I):
        word_vals.extend([int(a), int(b)])
    if word_vals:
        mx = max(word_vals)
        mn = min(word_vals) if len(word_vals) > 1 and min(word_vals) < mx else None
        incl, incl_en = "", ""

        def ref_rule(txt):
            """'excl' / 'incl' / None for how references are counted in txt."""
            low = txt.lower()
            if re.search(r"是否(?:包含|含|包括)", txt):
                return "undecided"
            if any(k in low for k in ["excluding ref", "excl. ref", "不含参考", "不包括参考", "参考文献与正文分开"]) or re.search(r"不(?:含|包含|包括)[^；;。）)\d]*参考文献", txt):
                return "excl"
            if any(k in low for k in ["including ref", "incl. ref", "inclusive", "含参考", "包含参考", "全含", "包括所有"]) or re.search(r"(?:含|包括)[^；;。）)\d]*参考文献", txt):
                return "incl"
            return None

        # The main-article clause decides first (e.g. LLT: articles incl. refs, research syntheses excl. refs)
        rule = ref_rule(t_main) or ref_rule(t)
        if rule == "excl":
            incl, incl_en = " (不含文献)", " (excl. refs)"
        elif rule == "incl":
            incl, incl_en = " (含文献)", " (incl. refs)"
        disp = f"{mn:,}–{mx:,} 词{incl}" if mn else f"≤ {mx:,} 词{incl}"
        disp_en = f"{mn:,}–{mx:,} words{incl_en}" if mn else f"≤ {mx:,} words{incl_en}"
        return {"type": "words", "max_words_est": mx, "display": disp, "display_en": disp_en, "unlimited": False}

    m_pages = re.findall(r"(\d{1,2})\s*(?:–|-|to|至|~)?\s*(\d{1,2})?\s*(?:double-spaced\s+(?:manuscript\s+)?|manuscript\s+|standard\s+|total\s+|A4\s+)?(?:pages?|页)", t_main, re.I)
    page_vals = []
    for a, b in m_pages:
        if a and 5 <= int(a) <= 80:
            page_vals.append(int(a))
        if b and 5 <= int(b) <= 80:
            page_vals.append(int(b))
    if page_vals:
        mx_p = max(page_vals)
        factor = 600 if "double-column" in tl else 260
        est_w = mx_p * factor
        return {"type": "pages", "max_words_est": est_w, "display": f"≤ {mx_p} 页 (约 {est_w:,} 词)", "display_en": f"≤ {mx_p} pages (~{est_w:,} w)", "unlimited": False}

    return {"type": "other", "max_words_est": None, "display": t[:28] + ("…" if len(t) > 28 else ""), "display_en": "See guidelines", "unlimited": False}

def to_float_or_none(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s == "<0.1":
        return 0.05
    try:
        return float(s)
    except Exception:
        return None

def to_int_or_str(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return int(round(v))
    s = str(v).strip()
    if s.isdigit():
        return int(s)
    return s

def to_acc_pct(v):
    if v is None or v == "":
        return None, None
    if isinstance(v, (int, float)):
        f = float(v)
        pct = round(f * 100, 2) if f <= 1.0 else round(f, 2)
        return pct, f"{pct:.1f}%" if pct % 1 else f"{int(pct)}%"
    s = str(v).strip()
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*%", s)
    if m:
        pct = round(float(m.group(1)), 2)
        return pct, f"{pct:.1f}%" if pct % 1 else f"{int(pct)}%"
    m2 = re.search(r"(\d+(?:\.\d+)?)\s*%?\s*[-–~]\s*(\d+(?:\.\d+)?)\s*%", s)
    if m2:
        mid = round((float(m2.group(1)) + float(m2.group(2))) / 2.0, 2)
        return mid, s
    return None, s

def load_previous_data():
    if not os.path.exists(DATA_JS_PATH):
        return None
    txt = open(DATA_JS_PATH, encoding="utf-8").read()
    m = re.search(r"window\.EDUCATION_JCR_DATA\s*=\s*(\{.*\})\s*;?\s*$", txt, re.S)
    if not m:
        return None
    try:
        return json.loads(m.group(1))
    except Exception:
        return None

def compute_quarterly_diff(prev_data, new_journals):
    if not prev_data or not prev_data.get("journals"):
        return None
    old_map = {j["name"].lower(): j for j in prev_data["journals"]}
    new_map = {j["name"].lower(): j for j in new_journals}
    added = [new_map[k]["name"] for k in new_map if k not in old_map]
    removed = [old_map[k]["name"] for k in old_map if k not in new_map]
    changed = []
    check_keys = [("jif", "2025 JIF"), ("quartile", "分区"), ("jci", "JCI"), ("pub25", "2025发文量"), ("firstDecision", "初审天数"), ("reviewTime", "外审天数"), ("subToAcc", "录用周期"), ("accRate", "录用率%"), ("wordsLimited", "字数限制"), ("submissionSystem", "投稿系统")]
    for k in new_map:
        if k in old_map:
            oj, nj = old_map[k], new_map[k]
            diffs = []
            for fk, label in check_keys:
                if oj.get(fk) != nj.get(fk):
                    diffs.append(f"{label}: {oj.get(fk)}→{nj.get(fk)}")
            if diffs:
                changed.append({"name": nj["name"], "diffs": diffs})
    return {
        "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "prevVersion": prev_data.get("meta", {}).get("updatedAt", "未知"),
        "addedCount": len(added),
        "removedCount": len(removed),
        "changedCount": len(changed),
        "added": added[:20],
        "removed": removed[:20],
        "changedSample": changed[:30],
    }

def main():
    cli_path = sys.argv[1] if len(sys.argv) > 1 else None
    excel_path = find_excel(cli_path)
    print(f"读取 Excel: {excel_path}")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb["总表"]

    # Read dual-agent audit sheet if present
    audit_map = {}
    audit_summary = {"unchanged": 0, "consensus": 0, "arbitrated": 0}
    if "双智能体背对背核验日志" in wb.sheetnames:
        ws_a = wb["双智能体背对背核验日志"]
        for r in range(2, ws_a.max_row + 1):
            jn = ws_a.cell(r, 2).value
            if not jn:
                continue
            st = str(ws_a.cell(r, 3).value or "")
            if "共识" in st:
                audit_summary["consensus"] += 1
            elif "冲突" in st:
                audit_summary["arbitrated"] += 1
            else:
                audit_summary["unchanged"] += 1
            audit_map[str(jn).strip()] = {
                "status": st,
                "changedFields": str(ws_a.cell(r, 4).value or ""),
                "arbitration": str(ws_a.cell(r, 7).value or ""),
                "urls": [u.strip() for u in str(ws_a.cell(r, 13).value or "").split("|") if u.strip().startswith("http")],
                "verifiedAt": str(ws_a.cell(r, 14).value or ""),
            }

    # Read official-site metric re-check summary if present (one row per journal)
    official_map = {}
    official_meta = None
    if "官网指标复核汇总" in wb.sheetnames:
        ws_o = wb["官网指标复核汇总"]
        hdr = {str(ws_o.cell(1, c).value).strip(): c for c in range(1, ws_o.max_column + 1) if ws_o.cell(1, c).value}
        def oc(r, key):
            c = hdr.get(key)
            return ws_o.cell(r, c).value if c else None
        dates, upd_j, upd_f = set(), 0, 0
        for r in range(2, ws_o.max_row + 1):
            jn = oc(r, "Journal name")
            if not jn:
                continue
            split = lambda v: [x.strip() for x in str(v or "").split(",") if x.strip()]
            rec = {
                "date": str(oc(r, "复核日期") or "").strip(),
                "checked": split(oc(r, "与官网一致字段")),
                "updated": split(oc(r, "已按官网更新字段")),
                "notShown": split(oc(r, "官网未公布字段")),
                "blocked": split(oc(r, "无法访问字段")),
                "urls": [u.strip() for u in str(oc(r, "官方来源URL") or "").split("|") if u.strip().startswith("http")],
            }
            official_map[str(jn).strip()] = rec
            if rec["date"]:
                dates.add(rec["date"])
            if rec["updated"]:
                upd_j += 1
                upd_f += len(rec["updated"])
        if official_map:
            official_meta = {"date": max(dates) if dates else "", "journals": len(official_map), "updatedJournals": upd_j, "updatedFields": upd_f}

    # Map header names -> 1-based column index so adding 2026年发文量 never shifts columns
    col_map = {}
    for c in range(1, ws.max_column + 1):
        h = ws.cell(1, c).value
        if h is not None and str(h).strip():
            col_map[str(h).strip()] = c

    def get_cell(row, *names):
        for n in names:
            if n in col_map:
                return ws.cell(row, col_map[n]).value
        return None

    wl_en_path = os.path.join(BASE_DIR, "vendor", "wl_en_map.json")
    wl_en_map = json.load(open(wl_en_path, encoding="utf-8")) if os.path.exists(wl_en_path) else {}

    used_shorts = set()
    journals = []
    for r in range(2, ws.max_row + 1):
        name = get_cell(r, "Journal name")
        if not name or not str(name).strip():
            continue
        name_s = str(name).strip()
        jif_raw = get_cell(r, "2025 JIF", "JIF")
        jif_num = to_float_or_none(jif_raw)
        jif_disp = "<0.1" if str(jif_raw).strip() == "<0.1" else (f"{jif_num:.1f}" if jif_num is not None else "-")
        quartile = str(get_cell(r, "JIF Quartile") or "").strip()
        jci_num = to_float_or_none(get_cell(r, "2025 JCI", "JCI"))
        arrb = str(get_cell(r, "Arrb") or "").strip()
        short = make_short_label(name_s, arrb, used_shorts)
        main_tag = str(get_cell(r, "主标签") or "其他").strip()
        sub_tag_raw = str(get_cell(r, "副标签") or "").strip()
        sub_tag = "" if sub_tag_raw in ("—", "-", "None") else sub_tag_raw

        p22 = to_int_or_str(get_cell(r, "2022发文量"))
        p23 = to_int_or_str(get_cell(r, "2023发文量"))
        p24 = to_int_or_str(get_cell(r, "2024年发文量", "2024发文量"))
        p25 = to_int_or_str(get_cell(r, "2025年发文量", "2025发文量"))
        p26 = to_int_or_str(get_cell(r, "2026年发文量", "2026发文量", "2026发文量(至今)"))

        num_pubs = [x for x in (p22, p23, p24, p25) if isinstance(x, int)]
        pub_4y = sum(num_pubs)
        pub_5y = pub_4y + (p26 if isinstance(p26, int) else 0)
        # Growth rate 2022->2025 (or earliest positive year -> 2025)
        growth_pct = None
        trend = "稳健"
        sub_sys_raw = str(get_cell(r, "投稿系统") or "")
        if isinstance(p25, int) and p25 == 0 and "Discontinued" in sub_sys_raw:
            trend = "已停刊"
            growth_pct = -100.0
        elif isinstance(p22, int) and p22 > 0 and isinstance(p25, int):
            growth_pct = round((p25 - p22) / p22 * 100.0, 1)
            if growth_pct >= 20:
                trend = "扩刊"
            elif growth_pct <= -15:
                trend = "缩刊"
        elif isinstance(p25, int) and p25 > 0:
            trend = "新入选/扩刊"

        wl_raw = str(get_cell(r, "words limited") or "").strip()
        wl_meta = parse_word_limit(wl_raw)
        if name_s in wl_en_map:
            wl_en = wl_en_map[name_s]
        elif not re.search(r"[\u4e00-\u9fff]", wl_raw):
            wl_en = wl_raw or "Not specified"
        else:
            wl_en = wl_meta["display_en"]

        fd = to_int_or_str(get_cell(r, "First decision"))
        rt = to_int_or_str(get_cell(r, "Review time"))
        s2a = to_int_or_str(get_cell(r, "Submission to acc"))
        fd = fd if isinstance(fd, int) else None
        rt = rt if isinstance(rt, int) else None
        s2a = s2a if isinstance(s2a, int) else None

        acc_pct, acc_disp = to_acc_pct(get_cell(r, "Acc rate (录用率)", "Acc rate"))
        sub_sys = sub_sys_raw.strip()
        pub_cn = str(get_cell(r, "出版社") or "").strip()
        jcr_abbr = str(get_cell(r, "JCR Abbreviation") or "").strip()
        publisher = str(get_cell(r, "Publisher") or pub_cn).strip()
        issn = str(get_cell(r, "ISSN") or "").strip()
        eissn = str(get_cell(r, "eISSN") or "").strip()
        category = str(get_cell(r, "Category") or "EDUCATION & EDUCATIONAL RESEARCH").strip()

        aud = audit_map.get(name_s, {})
        journals.append({
            "id": r - 1,
            "rowId": r,
            "name": name_s,
            "short": short,
            "arrb": arrb,
            "jif": jif_num,
            "jifDisplay": jif_disp,
            "quartile": quartile,
            "jci": jci_num,
            "mainTag": main_tag,
            "subTag": sub_tag,
            "pub22": p22,
            "pub23": p23,
            "pub24": p24,
            "pub25": p25,
            "pub26": p26,
            "pub25Num": p25 if isinstance(p25, int) else 0,
            "pub26Num": p26 if isinstance(p26, int) else 0,
            "pub4y": pub_4y,
            "pub5y": pub_5y,
            "growthPct": growth_pct,
            "trend": trend,
            "wordsLimited": wl_raw,
            "wordsLimitedEn": wl_en,
            "wlType": wl_meta["type"],
            "wlMaxEst": wl_meta["max_words_est"],
            "wlShort": wl_meta["display"],
            "wlShortEn": wl_meta["display_en"],
            "wlUnlimited": wl_meta["unlimited"],
            "firstDecision": fd,
            "reviewTime": rt,
            "subToAcc": s2a,
            "accRate": acc_pct,
            "accDisplay": acc_disp or "-",
            "submissionSystem": sub_sys,
            "publisher": publisher,
            "publisherGroup": normalize_publisher_group(publisher),
            "jcrAbbr": jcr_abbr,
            "issn": issn,
            "eissn": eissn,
            "category": category,
            "auditStatus": aud.get("status", "已核验"),
            "auditChanged": aud.get("changedFields", ""),
            "auditNote": aud.get("arbitration", ""),
            "evidenceUrls": aud.get("urls", []),
            "officialCheck": official_map.get(name_s),
        })

    prev_data = load_previous_data()
    history = list(prev_data.get("versionHistory", [])) if prev_data else []
    if prev_data:
        os.makedirs(SNAPSHOT_DIR, exist_ok=True)
        old_date = prev_data.get("meta", {}).get("updatedAt", "prev").replace(":", "-").replace(" ", "_")
        snap_path = os.path.join(SNAPSHOT_DIR, f"snapshot_{old_date}.json")
        if not os.path.exists(snap_path):
            with open(snap_path, "w", encoding="utf-8") as sf:
                json.dump(prev_data, sf, ensure_ascii=False)
        diff = compute_quarterly_diff(prev_data, journals)
        if diff and (diff["addedCount"] or diff["removedCount"] or diff["changedCount"]):
            history.insert(0, diff)
            history = history[:12]

    now = datetime.now()
    next_due = (now + timedelta(days=90)).strftime("%Y-%m-%d")
    quarter_label = f"{now.year}-Q{(now.month - 1) // 3 + 1}"

    payload = {
        "meta": {
            "version": f"{quarter_label} 官网指标全量复核版" if official_meta else f"{quarter_label} 双智能体全量核验版",
            "updatedAt": now.strftime("%Y-%m-%d"),
            "updatedTimestamp": now.strftime("%Y-%m-%d %H:%M:%S"),
            "nextUpdateDue": next_due,
            "sourceExcel": os.path.basename(excel_path),
            "totalJournals": len(journals),
            "auditSummary": audit_summary,
            "officialCheck": official_meta,
        },
        "versionHistory": history,
        "journals": journals,
    }

    js_content = "// Auto-generated by sync_excel_to_web.py — Do not edit syntax manually\nwindow.EDUCATION_JCR_DATA = " + json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + ";\n"
    with open(DATA_JS_PATH, "w", encoding="utf-8") as f:
        f.write(js_content)

    print(f"同步完成！已生成 {DATA_JS_PATH}（共 {len(journals)} 本期刊，文件大小 {len(js_content):,} 字节）")
    print(f"版本: {payload['meta']['version']} | 下次建议季度更新: {next_due}")

if __name__ == "__main__":
    main()
