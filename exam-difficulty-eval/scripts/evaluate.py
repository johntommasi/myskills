#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
试卷选择题难度评估工具（先验预估 + 实测后验）

用法示例：
  1) 只有试卷时（先验诊断）：
     python evaluate.py --paper "5.1主要植被与自然环境-限时练.docx" \
            --key "A B C C B D C A B B D C B C B B C D B A C A C D" \
            --out 先验诊断.html

  2) 有阅卷系统正答率表时（后验诊断，最常见）：
     python evaluate.py --paper "5.1主要植被与自然环境-限时练.docx" \
            --key "A B C C B D C A B B D C B C B B C D B A C A C D" \
            --rc   "12-23高一2地理限时练正答率.xls" \
            --scores "12-23高一2地理成绩数据（含主观题）.xlsx" \
            --out  "5.1限时练难度诊断报告.html"

  3) 把结果另存为 JSON，便于后续批量比较：
     python evaluate.py ... --json diag.json

输入说明见 ../references/data-formats.md，判定阈值见 ../references/rubric.md。
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
from pathlib import Path

# ---------------------------------------------------------------------------
# 常量：封顶/绝对化措辞（仅作“疑似废项”提示，不直接判死）
# ---------------------------------------------------------------------------
ABS_WORDS = [
    "必然", "一定", "所有", "始终", "完全", "只能", "只由", "唯一", "任何",
    "全部", "永远", "必定", "不可能", "绝对", "毫无", "总是", "仅由", "只要",
    "从不", "立即", "没有季节", "没有区别", "没有作用",
]
# 这些否定前缀紧跟时不算（如“不一定”“并非一定”）
NEG_BEFORE = ("不", "非", "未", "未必", "并非")

LETTERS = "ABCD"


# ---------------------------------------------------------------------------
# 1. 读取试卷 docx，抽取选择题（题干 + 四个选项）
# ---------------------------------------------------------------------------
def _clean(s: str) -> str:
    return re.sub(r"\s+", "", s or "")


def _split_options(text: str) -> dict:
    """把 'A．xxx  B．xxx' 或跨段选项解析为 {'A': 'xxx', ...}"""
    text = text.replace("\u3000", " ")
    parts = re.split(r"\s*(?=[A-D][．.、])", text)
    out = {}
    for p in parts:
        m = re.match(r"^([A-D])[．.、]\s*(.+)$", p.strip())
        if m and m.group(1) not in out:
            out[m.group(1)] = m.group(2).strip()
    return out


def parse_choice_questions(docx_path: str):
    """返回 (标题, [ {no, stem, options} ... ])"""
    from docx import Document

    doc = Document(docx_path)
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    # 定位选择题区段
    start = None
    for i, t in enumerate(paras):
        if re.match(r"^[一二三]、\s*选择题", t):
            start = i + 1
            break
    if start is None:  # 没有分区标题时，从头扫描
        start = 0
    end = len(paras)
    for i in range(start, len(paras)):
        if re.match(r"^[一二三]、\s*非选择题", paras[i]) or paras[i].startswith("参考答案") \
           or re.match(r"^[二三四]、\s*综合题", paras[i]):
            end = i
            break

    questions = []
    cur = None
    for t in paras[start:end]:
        m = re.match(r"^(\d{1,3})\s*[.．、]\s*(.*)$", t)
        if m:
            # 新题（题号后不是选项）
            no = int(m.group(1))
            if cur is not None:
                questions.append(cur)
            cur = {"no": no, "stem": m.group(2).strip(), "options": {}}
            # 题干与选项同行的情况
            if re.search(r"[A-D][．.、]", cur["stem"]):
                split_at = re.search(r"\s+[A-D][．.、]", cur["stem"])
                if split_at:
                    opt_part = cur["stem"][split_at.start():]
                    cur["stem"] = cur["stem"][:split_at.start()].strip()
                    cur["options"].update(_split_options(opt_part))
            continue
        if cur is not None and re.match(r"^[A-D][．.、]", t):
            cur["options"].update(_split_options(t))
    if cur is not None:
        questions.append(cur)

    # 只保留四个选项齐全的题（综合题会被滤掉）
    full = [q for q in questions if all(k in q["options"] for k in LETTERS)]
    return full


# ---------------------------------------------------------------------------
# 2. 答案串解析
# ---------------------------------------------------------------------------
def parse_key(key: str | None, key_file: str | None, n: int):
    raw = key or ""
    if key_file:
        raw += " " + Path(key_file).read_text(encoding="utf-8", errors="ignore")
    letters = [c for c in raw.upper() if c in "ABCD"]
    if len(letters) < n:
        raise SystemExit(
            f"答案数量不足：需要 {n} 个，实际解析到 {len(letters)} 个。"
            "请检查 --key / --key-file。"
        )
    return letters[:n]


# ---------------------------------------------------------------------------
# 3. 读取正答率表（支持阅卷系统 xls/xlsx 导出与标准 csv）
# ---------------------------------------------------------------------------
ROW_RE = re.compile(
    r"A?(\d{1,3})\s*\|?\s*([A-D])\s+(\d+(?:\.\d+)?)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)"
)


def _scan_text_rows(text: str, out: dict):
    for m in ROW_RE.finditer(text):
        no = int(m.group(1))
        key = m.group(2)
        pct = float(m.group(3))
        counts = {L: int(m.group(4 + i)) for i, L in enumerate(LETTERS)}
        total = sum(counts.values())
        correct = counts.get(key, 0)
        p = correct / total if total else pct / 100.0
        out[no] = {"no": no, "key": key, "p": round(p, 4), "pct": pct,
                   "counts": counts, "n": total}


def load_rc(path: str) -> dict:
    """读取正答率数据，返回 {题号: {...}}。"""
    p = Path(path)
    out: dict = {}
    suffix = p.suffix.lower()

    if suffix == ".xls":
        import xlrd
        wb = xlrd.open_workbook(str(p))
        for sh in wb.sheets():
            for r in range(sh.nrows):
                row_txt = " ".join(str(sh.cell_value(r, c)) for c in range(sh.ncols))
                _scan_text_rows(row_txt.replace("\n", " "), out)
    elif suffix == ".xlsx":
        import openpyxl
        wb = openpyxl.load_workbook(str(p), data_only=True)
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            # 先尝试结构化表头
            header_idx, cols = None, {}
            for i, r in enumerate(rows[:15]):
                joined = "".join(str(c) for c in r if c is not None)
                if "题号" in joined and ("正答" in joined or "答A" in joined):
                    header_idx = i
                    for j, c in enumerate(r):
                        name = str(c or "").strip()
                        if "题号" in name:
                            cols["no"] = j
                        elif name in ("答案", "正确答案"):
                            cols["key"] = j
                        elif "正答率" in name:
                            cols["pct"] = j
                        elif name.upper() in ("答A", "A", "选A"):
                            cols["A"] = j
                        elif name.upper() in ("答B", "B", "选B"):
                            cols["B"] = j
                        elif name.upper() in ("答C", "C", "选C"):
                            cols["C"] = j
                        elif name.upper() in ("答D", "D", "选D"):
                            cols["D"] = j
                    break
            if header_idx is not None and "no" in cols:
                for r in rows[header_idx + 1:]:
                    try:
                        no = int(str(r[cols["no"]]).strip().lstrip("A"))
                    except Exception:
                        continue
                    counts = {L: int(r[cols[L]] or 0) for L in LETTERS if L in cols}
                    total = sum(counts.values()) or 1
                    key = str(r[cols["key"]]).strip().upper()[:1] if "key" in cols else "?"
                    pct = float(r[cols["pct"]]) if "pct" in cols and r[cols["pct"]] is not None else None
                    p = counts.get(key, 0) / total
                    out[no] = {"no": no, "key": key, "p": round(p, 4), "pct": pct,
                               "counts": counts, "n": total}
            else:
                for r in rows:
                    row_txt = " ".join(str(c) for c in r if c is not None)
                    _scan_text_rows(row_txt, out)
    elif suffix in (".csv", ".txt"):
        text = p.read_text(encoding="utf-8-sig", errors="ignore")
        # 标准 csv：题号,答案,正答率,答A,答B,答C,答D
        for line in text.splitlines():
            cells = [c.strip() for c in re.split(r"[,\t;]", line)]
            if len(cells) >= 7 and re.match(r"^[A]?\d{1,3}$", cells[0]):
                try:
                    no = int(cells[0].lstrip("A"))
                    key = cells[1].upper()[:1]
                    counts = {L: int(cells[3 + i]) for i, L in enumerate(LETTERS)}
                    total = sum(counts.values()) or 1
                    out[no] = {"no": no, "key": key, "p": round(counts.get(key, 0) / total, 4),
                               "pct": float(cells[2]) if cells[2] else None,
                               "counts": counts, "n": total}
                    continue
                except Exception:
                    pass
            _scan_text_rows(line, out)
    else:
        raise SystemExit(f"不支持的正答率文件类型：{suffix}")
    return out


# ---------------------------------------------------------------------------
# 4. 读取成绩总表（xlsx：含 客观成绩 / 主观成绩 / 总分）
# ---------------------------------------------------------------------------
def load_scores(path: str):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    header_idx, cols = None, {}
    for i, r in enumerate(rows[:10]):
        joined = "|".join(str(c) for c in r if c is not None)
        if "客观" in joined:
            header_idx = i
            for j, c in enumerate(r):
                n = str(c or "")
                if "客观" in n:
                    cols["obj"] = j
                elif "主观" in n:
                    cols["subj"] = j
                elif "总分" in n or n.strip() == "总分":
                    cols["total"] = j
                elif "姓名" in n:
                    cols["name"] = j
            break
    if header_idx is None:
        return None
    recs = []
    for r in rows[header_idx + 1:]:
        try:
            obj = float(r[cols["obj"]])
        except Exception:
            continue
        rec = {"obj": obj}
        for k in ("subj", "total"):
            if k in cols:
                try:
                    rec[k] = float(r[cols[k]])
                except Exception:
                    rec[k] = None
        if "name" in cols:
            rec["name"] = r[cols["name"]]
        recs.append(rec)
    return recs


def section_discrimination(objs, max_obj):
    """按前/后 27% 计算整卷客观部分区分度 D。"""
    n = len(objs)
    k = max(1, int(math.ceil(0.27 * n)))
    s = sorted(objs, reverse=True)
    hi = sum(s[:k]) / k / max_obj
    lo = sum(s[-k:]) / k / max_obj
    return round(hi - lo, 3), round(hi, 3), round(lo, 3), k


# ---------------------------------------------------------------------------
# 5. 先验诊断（无数据时也能用）
# ---------------------------------------------------------------------------
def has_abs(text: str):
    hits = []
    for w in ABS_WORDS:
        start = 0
        while True:
            idx = text.find(w, start)
            if idx < 0:
                break
            prefix = text[max(0, idx - 3):idx]
            if w == "一定" and any(p in prefix for p in NEG_BEFORE):
                start = idx + len(w)
                continue
            hits.append(w)
            break
    return hits


def prior_for_question(q: dict, key_letter: str):
    opts = q["options"]
    correct = _clean(opts[key_letter])
    lengths = {L: len(_clean(opts[L])) for L in LETTERS}
    abs_flags = {L: has_abs(opts[L]) for L in LETTERS}
    abs_distractors = [L for L in LETTERS if L != key_letter and abs_flags[L]]
    plausible = [L for L in LETTERS if L != key_letter and not abs_flags[L]]
    correct_longest = all(lengths[key_letter] > lengths[L] for L in LETTERS if L != key_letter)

    p = 0.68
    if len(abs_distractors) >= 2:
        p += 0.16
    elif len(abs_distractors) == 1:
        p += 0.08
    if correct_longest:
        p += 0.04
    if len(plausible) >= 2:
        p -= 0.06
    if len(plausible) == 0:
        p += 0.06
    p = max(0.35, min(0.95, p))
    return {
        "prior_p": round(p, 2),
        "abs_distractors": abs_distractors,
        "abs_flags": {L: abs_flags[L] for L in LETTERS},
        "plausible_distractors": plausible,
        "correct_longest": correct_longest,
        "lengths": lengths,
        "n_dead_candidate": len(abs_distractors),
    }


OPPOSITE_PAIRS = [
    ("升高", "降低"), ("上升", "下降"), ("增加", "减少"), ("增强", "减弱"),
    ("变大", "变小"), ("增多", "减少"), ("提前", "推迟"), ("变早", "变晚"),
    ("阳坡", "阴坡"), ("南坡", "北坡"), ("湿润", "干旱"), ("暖湿", "冷干"),
    ("快", "慢"), ("高", "低"), ("早", "晚"), ("强", "弱"), ("多", "少"),
    ("东", "西"), ("南", "北"),
]
DIM_NAMES = {1: "材料距离", 2: "干扰项质量", 3: "可排除步数", 4: "读图负载", 5: "选项结构"}


def _has_opposite_pair(opts: dict) -> bool:
    """是否有一对选项仅差在相反词上（如“增强/减弱”），属选项结构暗示。"""
    for i, a in enumerate(LETTERS):
        for b in LETTERS[i + 1:]:
            ta, tb = _clean(opts[a]), _clean(opts[b])
            for w1, w2 in OPPOSITE_PAIRS:
                if (w1 in ta and w2 in tb) or (w2 in ta and w1 in tb):
                    # 去掉相反词后主体一致，才算“一对相反项”
                    if ta.replace(w1, "").replace(w2, "") == tb.replace(w1, "").replace(w2, ""):
                        return True
    return False


def score_five_dims(q: dict, key: str, prior: dict) -> dict:
    """先验五条打分：每维 1—3 分（1 最易，3 最难），总 5—15 分 → 三档。

    自动可判的：d2 干扰项质量、d3 可排除步数（均由绝对化废项数推出）、d5 选项结构。
    需读懂材料才能判的：d1 材料距离、d4 读图负载 —— 默认记 2 分并标注 auto=0，
    可在 --prior 文件里按题号覆盖；gate 为“只看选项+常识能否选出”的自检（fail=能选出）。
    """
    opts = q["options"]
    abs_distractors = prior["abs_distractors"]
    n_abs = len(abs_distractors)
    complete = all(L in opts for L in LETTERS)

    # d2 干扰项质量：废项越多越易
    d2 = 1 if n_abs >= 2 else (2 if n_abs == 1 else 3)
    # d3 可排除步数：2 个废项即退化为 2 选 1
    d3 = 1 if n_abs >= 2 else (2 if n_abs == 1 else 3)

    lens = prior["lengths"]
    spread = max(lens.values()) - min(lens.values())
    opp = _has_opposite_pair(opts) if complete else False
    if prior["correct_longest"] or spread > 8 or opp:
        d5 = 1
    elif spread <= 3:
        d5 = 3
    else:
        d5 = 2

    auto = {"d1": 0, "d2": 1, "d3": 1, "d4": 0, "d5": 1}
    dims = {"d1": 2, "d2": d2, "d3": d3, "d4": 2, "d5": d5}
    gate = "pass"

    ov = prior.get("manual") or {}
    for k in ("d1", "d2", "d3", "d4", "d5"):
        if isinstance(ov.get(k), int) and 1 <= ov[k] <= 3:
            dims[k] = ov[k]
            auto[k] = 1
    if ov.get("gate") in ("pass", "fail"):
        gate = ov["gate"]

    total = sum(dims.values())
    if total <= 7:
        tier, p_est = "易", 0.80
    elif total <= 11:
        tier, p_est = "中", 0.65
    else:
        tier, p_est = "难", 0.50
    gate_note = ""
    if gate == "fail":
        tier, p_est, gate_note = "易", 0.80, "自检未过：凭常识可选出"
        total = min(total, 7)
    return {
        "dims": dims, "dims_auto": auto, "dims_names": DIM_NAMES,
        "prior_total": total, "prior_tier": tier, "prior_p_est": p_est,
        "gate": gate, "gate_note": gate_note, "opposite_pair": opp,
        "prior_note": ov.get("note", ""),
    }


def three_band(p):
    """与先验三档对齐的实测三档：易 ≥0.80、中 0.60—0.80、难 <0.60。"""
    if p is None:
        return "—"
    if p >= 0.80:
        return "易"
    if p >= 0.60:
        return "中"
    return "难"


def calibrate(rows: list) -> dict:
    """预估基线 vs 实测 P 的校准统计。"""
    tested = [r for r in rows if r.get("p") is not None]
    n = len(tested)
    if not n:
        return {}
    pri = [r["prior_p_est"] for r in tested]
    obs = [r["p"] for r in tested]
    diffs = [o - a for a, o in zip(pri, obs)]
    mae = sum(abs(d) for d in diffs) / n
    bias = sum(diffs) / n
    mp, mo = sum(pri) / n, sum(obs) / n
    cov = sum((a - mp) * (b - mo) for a, b in zip(pri, obs))
    va = sum((a - mp) ** 2 for a in pri) ** 0.5
    vb = sum((b - mo) ** 2 for b in obs) ** 0.5
    r = cov / (va * vb) if va and vb else 0.0
    pre_cnt = {"易": 0, "中": 0, "难": 0}
    obs_cnt = {"易": 0, "中": 0, "难": 0}
    hit = 0
    for a, b in zip(pri, obs):
        ta, tb = three_band(a), three_band(b)
        pre_cnt[ta] += 1
        obs_cnt[tb] += 1
        if ta == tb:
            hit += 1
    return {"n": n, "mae": round(mae, 3), "bias": round(bias, 3), "r": round(r, 2),
            "hit": hit, "pre_cnt": pre_cnt, "obs_cnt": obs_cnt}


def band_of(p):
    if p is None:
        return "未测"
    if p >= 0.85:
        return "过易"
    if p >= 0.60:
        return "适中"
    if p >= 0.40:
        return "难"
    return "过难"


# ---------------------------------------------------------------------------
# 6. 报告生成
# ---------------------------------------------------------------------------
def esc(s) -> str:
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


CSS = """
:root{--ink:#1c2321;--muted:#5c6660;--line:#c9d2c6;--head:#e9efe6;--zebra:#f8f7f2;
--accent:#1f5c3d;--warn:#8a5a12;--warnbg:#fbf3e2;--bad:#9b2c2c;--badbg:#fbebeb;--ok:#1f5c3d;--okbg:#eaf3ec;}
*{box-sizing:border-box}
body{margin:0;padding:24px 16px;background:#f2f1ec;color:var(--ink);
font-family:"Songti SC","SimSun","Noto Serif SC",serif;font-size:14px;line-height:1.65}
.sheet{max-width:1120px;margin:0 auto;background:#fff;border:1px solid #d7d2c6;padding:28px 32px 24px}
header{border-bottom:2px solid var(--accent);padding-bottom:10px;margin-bottom:14px}
.kicker{font-size:12px;letter-spacing:2px;color:var(--accent)}
h1{margin:2px 0 0;font-size:22px}
.sub{margin:4px 0 0;font-size:12.5px;color:var(--muted)}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin:14px 0}
.card{background:#f7f6f1;border-radius:8px;padding:10px 12px}
.card .lab{font-size:12px;color:var(--muted)}
.card .val{font-size:22px;font-weight:700;color:var(--accent)}
.card .val.bad{color:var(--bad)}
.card .val.warn{color:var(--warn)}
.card .hint{font-size:11px;color:var(--muted)}
table{width:100%;border-collapse:collapse;font-size:12.5px;margin-top:8px}
th,td{border:1px solid var(--line);padding:6px 7px;vertical-align:top;text-align:left}
th{background:var(--head);font-size:12px;white-space:nowrap}
tbody tr:nth-child(even) td{background:var(--zebra)}
td.c{text-align:center;white-space:nowrap}
.badge{display:inline-block;padding:0 6px;border-radius:2px;font-size:11px;white-space:nowrap}
.b-easy{background:var(--badbg);color:var(--bad);border:1px solid #e3bcbc}
.b-mid{background:var(--okbg);color:var(--ok);border:1px solid #b9d5c0}
.b-hard{background:var(--warnbg);color:var(--warn);border:1px solid #e6cf9f}
.dist{display:flex;gap:2px;align-items:flex-end;height:26px}
.dist span{display:inline-block;width:11px;background:#cfd8cc;height:2px;position:relative}
.dist span b{position:absolute;left:0;right:0;bottom:0;display:block;background:var(--accent)}
.dist span b.k{background:var(--warn)}
.dist em{font-style:normal;font-size:10px;color:var(--muted);margin-left:3px}
.small{font-size:11.5px;color:var(--muted)}
h2{font-size:15px;margin:22px 0 6px;padding-left:8px;border-left:3px solid var(--accent)}
ul.notes{margin:6px 0 0;padding-left:20px;font-size:13px}
.foot{margin-top:16px;padding-top:8px;border-top:1px solid #dfe5da;font-size:11.5px;color:var(--muted)}
@media print{body{background:#fff;padding:0}.sheet{border:none;padding:0 2mm}tr{page-break-inside:avoid}}
"""


def _dist_html(counts: dict, key: str):
    if not counts:
        return '<span class="small">—</span>'
    total = sum(counts.values()) or 1
    mx = max(counts.values()) or 1
    cells = []
    for L in LETTERS:
        c = counts.get(L, 0)
        h = 2 + 22 * c / mx
        cls = "k" if L == key else ""
        cells.append(
            f'<span title="{L}：{c}人（{c/total*100:.0f}%）">'
            f'<b class="{cls}" style="height:{h:.0f}px"></b></span>'
        )
    return f'<div style="display:flex;align-items:center"><div class="dist">{"".join(cells)}</div>' \
           f'<span class="small" style="margin-left:6px">{" ".join(f"{L}{counts.get(L,0)}" for L in LETTERS)}</span></div>'


def build_html(title, rows, meta, summary, notes_md="") -> str:
    cards = []
    for c in summary.get("cards", []):
        cls = "bad" if c.get("tone") == "bad" else ("warn" if c.get("tone") == "warn" else "")
        cards.append(
            f'<div class="card"><div class="lab">{esc(c["label"])}</div>'
            f'<div class="val {cls}">{esc(c["value"])}</div>'
            f'<div class="hint">{esc(c.get("hint",""))}</div></div>'
        )

    trs = []
    for r in rows:
        b = r["verdict"]
        bcls = {"过易": "b-easy", "适中": "b-mid", "难": "b-hard", "过难": "b-hard"}.get(b, "b-mid")
        flags = []
        if r["n_dead_candidate"]:
            flags.append(f'绝对化干扰项×{r["n_dead_candidate"]}')
        if r["correct_longest"]:
            flags.append("正确项最长")
        if r.get("opposite_pair"):
            flags.append("一对相反项")
        if r.get("gate_note"):
            flags.append(r["gate_note"])
        if r.get("dead_options"):
            flags.append(f'实测0人选×{r["dead_options"]}')
        tier = r.get("prior_tier", "—")
        tcls = {"易": "b-easy", "中": "b-mid", "难": "b-hard"}.get(tier, "b-mid")
        dims = r.get("dims", {})
        dim_txt = "·".join(str(dims.get(k, "—")) for k in ("d1", "d2", "d3", "d4", "d5"))
        star = "" if all(r.get("dims_auto", {}).values()) else "*"
        delta = ""
        if r.get("p_delta") is not None:
            d = r["p_delta"]
            col = "#b3261e" if abs(d) > 0.15 else "#5b6b57"
            delta = f'<br><span style="color:{col}">Δ{d:+.2f}</span>'
        prior_cell = (f'<span class="badge {tcls}">{tier}</span> '
                      f'<span class="small">估{r["prior_p_est"]:.2f}{delta}<br>{dim_txt}={r["prior_total"]}{star}</span>')
        p_txt = f'{r["p"]:.2f}' if r.get("p") is not None else "—"
        if r.get("p_re") is not None:
            p_txt += f'<br><span class="small">重估{r["p_re"]:.2f}</span>'
        trs.append(
            f'<tr><td class="c"><b>{r["no"]}</b></td>'
            f'<td class="c">{esc(r["key"])}</td>'
            f'<td class="c">{p_txt}</td>'
            f'<td class="c"><span class="badge {bcls}">{b}</span></td>'
            f'<td class="c">{prior_cell}</td>'
            f'<td>{_dist_html(r.get("counts"), r["key"])}</td>'
            f'<td>{esc(r.get("advice",""))}</td>'
            f'<td class="small">{esc("；".join(flags)) if flags else "—"}</td></tr>'
        )

    notes_html = ""
    if notes_md.strip():
        items = []
        for line in notes_md.strip().splitlines():
            s = line.strip()
            if not s:
                continue
            if s.startswith(("- ", "* ")):
                items.append(f"<li>{esc(s[2:])}</li>")
            else:
                if items:
                    notes_html += "<ul class='notes'>" + "".join(items) + "</ul>"
                    items = []
                notes_html += f"<p style='font-size:13px;margin:6px 0'>{esc(s)}</p>"
        if items:
            notes_html += "<ul class='notes'>" + "".join(items) + "</ul>"

    meta_html = "".join(f'<div class="fact"><b>{esc(k)}</b>　{esc(v)}</div>' for k, v in meta.items())
    return f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{esc(title)}</title><style>{CSS}</style></head>
<body><div class="sheet">
<header>
  <div class="kicker">试卷难度诊断｜教师核对用</div>
  <h1>{esc(title)}</h1>
  <p class="sub">先验五维：材料距离·干扰项质量·可排除步数·读图负载·选项结构（各 1—3 分，总 5—15 → 易≤7／中 8—11／难≥12，估 P≈0.80／0.65／0.50），* 表示含默认值或自动判定；后验：难度 P、选项分布、区分度 D。阈值见 references/rubric.md。</p>
</header>
<div class="facts" style="display:flex;flex-wrap:wrap;gap:6px 22px;font-size:13px;color:var(--muted)">{meta_html}</div>
<div class="cards">{''.join(cards)}</div>
<h2>逐题诊断</h2>
<table>
<thead><tr>
  <th style="width:34px">题号</th><th style="width:36px">答案</th><th style="width:44px">实测P</th>
  <th style="width:56px">判定</th><th style="width:96px">先验档<br><span style="font-weight:400">（估P／五维分）</span></th>
  <th style="width:170px">选项分布（柱高=选择人数，棕=正确项）</th>
  <th>建议</th><th style="width:130px">先验标记</th>
</tr></thead>
<tbody>{''.join(trs)}</tbody>
</table>
{('<h2>补充说明</h2>' + notes_html) if notes_html else ''}
<div class="foot">由 exam-difficulty-eval 技能生成。P ≥ 0.85 过易｜0.60–0.85 适中｜0.40–0.60 难｜&lt; 0.40 过难。区分度 D = 前 27% 得分率 − 后 27% 得分率，D &lt; 0.2 需改题。重估 P =（答对人数 + 预估 P × w）÷（作答人数 + w），默认 w=4；Δ = 实测 P − 预估 P（正为低估）。</div>
</div></body></html>"""


# ---------------------------------------------------------------------------
# 7. 主流程
# ---------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="试卷选择题难度评估（先验 + 后验）")
    ap.add_argument("--paper", required=True, help="限时练/试卷 docx 路径")
    ap.add_argument("--key", default="", help='答案串，如 "A B C C ..." 或 "ABCC..."')
    ap.add_argument("--key-file", default="", help="答案文本文件（每行一题或一长串字母）")
    ap.add_argument("--rc", default="", help="正答率表（阅卷系统 xls/xlsx 或标准 csv）")
    ap.add_argument("--scores", default="", help="成绩总表 xlsx（含 客观成绩 / 主观成绩 / 总分）")
    ap.add_argument("--title", default="", help="报告标题（默认取文件名）")
    ap.add_argument("--notes", default="", help="补充说明文本（每行一段；以 - 开头为列表项）")
    ap.add_argument("--prior", default="", help="先验五维人工打分 JSON（按题号覆盖 d1/d4、gate、note；格式见 references/rubric.md）")
    ap.add_argument("--prior-template", default="", help="写出先验打分模板 JSON（自动分已填、d1/d4 留空），人工补分用")
    ap.add_argument("--baseline", default="", help="出卷时保存的预估基线 JSON（--json 产物），用于预估 vs 实测校准")
    ap.add_argument("--prior-weight", type=float, default=4.0, help="重估 P 时先验的等效人数权重 w（默认 4；0=退回纯实测）")
    ap.add_argument("--out", default="", help="输出 HTML 路径；不传则只打印摘要")
    ap.add_argument("--json", dest="json_out", default="", help="另存 JSON 路径")
    ap.add_argument("--max-obj", type=float, default=0, help="选择题总分（默认每题 2 分 × 题数）")
    ap.add_argument("--subj-max", type=float, default=0, help="主观题总分（用于计算主观得分率）")
    args = ap.parse_args()

    paper = Path(args.paper)
    if not paper.exists():
        raise SystemExit(f"找不到试卷：{paper}")

    qs = parse_choice_questions(str(paper))
    if not qs:
        raise SystemExit("未在 docx 中解析到完整的选择题（需含 A—D 四个选项）。")
    n = len(qs)
    key_letters = parse_key(args.key, args.key_file, n)

    rc = load_rc(args.rc) if args.rc else {}

    # 先验打分模板：自动分先填好，d1/d4 留给人工读材料后补
    if args.prior_template:
        tpl = {}
        for q, k in zip(qs, key_letters):
            pr = prior_for_question(q, k)
            five = score_five_dims(q, k, pr)
            tpl[str(q["no"])] = {
                "stem": q["stem"][:36],
                "d1": None, "d4": None,
                "d2": five["dims"]["d2"], "d3": five["dims"]["d3"], "d5": five["dims"]["d5"],
                "gate": "pass",
            }
        Path(args.prior_template).write_text(json.dumps(tpl, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"已写出先验打分模板：{args.prior_template}（读完材料/图后补 d1、d4，再用 --prior 传入）")

    manual_map = {}
    if args.prior:
        manual_map = json.loads(Path(args.prior).read_text(encoding="utf-8"))

    baseline = {}
    if args.baseline:
        bj = json.loads(Path(args.baseline).read_text(encoding="utf-8"))
        baseline = {str(x["no"]): x for x in bj.get("items", [])}

    # 逐题合并
    rows = []
    for q, k in zip(qs, key_letters):
        prior = prior_for_question(q, k)
        prior["manual"] = manual_map.get(str(q["no"])) if isinstance(manual_map, dict) else {}
        five = score_five_dims(q, k, prior)
        item = {"no": q["no"], "key": k, "stem": q["stem"],
                "options": q["options"], **prior, **five}
        # 有出卷基线时，以基线的先验档为准（人工填过 d1/d4 的那一版）
        b = baseline.get(str(q["no"]))
        if b:
            for fld in ("dims", "dims_auto", "prior_total", "prior_tier", "prior_p_est",
                        "gate", "gate_note", "prior_note"):
                if fld in b:
                    item[fld] = b[fld]
        r = rc.get(q["no"])
        if r:
            counts = r["counts"]
            total = r["n"] or sum(counts.values()) or 1
            p = counts.get(k, 0) / total
            dead = [L for L in LETTERS if L != k and counts.get(L, 0) == 0]
            wrong = {L: counts.get(L, 0) for L in LETTERS if L != k}
            best = max(wrong, key=wrong.get) if wrong else "-"
            item.update({
                "p": round(p, 3),
                "p_corrected": round((p - 0.25) / 0.75, 3),
                "counts": counts, "n": total,
                "dead_options": len(dead),
                "best_distractor": best,
                "best_distractor_rate": round(wrong[best] / total, 3) if wrong else 0,
            })
            # 先验—实测融合重估：把先验估 P 当作 w 个“虚拟学生”并入实测
            w = max(0.0, args.prior_weight)
            p_re = (counts.get(k, 0) + item["prior_p_est"] * w) / (total + w)
            item["p_re"] = round(p_re, 3)
            item["verdict_re"] = band_of(round(p_re, 2))
            item["p_delta"] = round(item["p"] - item["prior_p_est"], 3) if baseline else None
        item["verdict"] = band_of(round(item["p"], 2)) if item.get("p") is not None else band_of(None)
        # 建议
        adv = []
        p = item.get("p")
        dead = item.get("dead_options", 0)
        if p is not None:
            if item["verdict"] == "过易":
                need = max(dead, 2)
                adv.append(f"过易：{dead}个错项0人选，最强干扰项{best_s(item)}；建议把{need}个错误项改写成“学生典型误区”，或把设问从判断改为成因/依据")
            elif item["verdict"] == "适中":
                adv.append(f"可用（最强干扰项{best_s(item)}）" + (f"，{dead}个错项0人选" if dead else ""))
            elif item["verdict"] == "难":
                adv.append("难度合适，保留；复核是否因题干歧义/超纲而难")
            else:
                adv.append("过难：检查是否超出课标或选项区分度失效")
            if dead >= 2 and item["verdict"] in ("过易", "适中"):
                adv.append(f"实为{4-dead}选1")
        else:
            if prior["n_dead_candidate"] >= 2:
                adv.append(f"先验：含{prior['n_dead_candidate']}个绝对化干扰项，疑似偏易，建议改写")
            elif prior["correct_longest"]:
                adv.append("先验：正确项最长，有文本暗示")
            else:
                adv.append("先验：未见过易标记")
        item["advice"] = "；".join(adv)
        rows.append(item)

    # 汇总
    cards = []
    meta = {
        "试卷": paper.name,
        "选择题": f"{n} 题",
        "数据源": ("正答率表：" + Path(args.rc).name) if args.rc else "未提供正答率表（仅先验）",
    }
    tested = [r for r in rows if r.get("p") is not None]
    if tested:
        mean_p = sum(r["p"] for r in tested) / len(tested)
        easy = sum(1 for r in tested if r["verdict"] == "过易")
        mid = sum(1 for r in tested if r["verdict"] == "适中")
        hard = sum(1 for r in tested if r["verdict"] in ("难", "过难"))
        dead_total = sum(r.get("dead_options", 0) for r in tested)
        dead_total_possible = len(tested) * 3
        cards.append({"label": "选择题平均难度 P", "value": f"{mean_p:.2f}",
                      "hint": "目标 0.70–0.80；≥0.85 偏易", "tone": "bad" if mean_p >= 0.85 else ""})
        cards.append({"label": "过易 / 适中 / 难", "value": f"{easy} / {mid} / {hard}", "hint": "题数"})
        cards.append({"label": "0 人选错项", "value": f"{dead_total}",
                      "hint": f"占全部错项 {dead_total/dead_total_possible*100:.0f}%（>30% 说明干扰项失效）",
                      "tone": "warn" if dead_total / dead_total_possible > 0.3 else ""})
        n_people = tested[0].get("n")
        if n_people:
            cards.append({"label": "作答人数", "value": f"{n_people}", "hint": "正答率表样本"})
    else:
        n_abs = sum(1 for r in rows if r["n_dead_candidate"] >= 2)
        cards.append({"label": "疑似偏易题", "value": f"{n_abs} / {n}", "hint": "含 ≥2 个绝对化干扰项"})
        cards.append({"label": "正确项最长", "value": f"{sum(1 for r in rows if r['correct_longest'])} / {n}",
                      "hint": "文本暗示，随机应为 1/4"})

    # 先验结构（五维分档后的易/中/难分布与目标 5:3:2 对照）
    nt = {"易": 0, "中": 0, "难": 0}
    for r in rows:
        nt[r["prior_tier"]] += 1
    tgt = (n * 0.5, n * 0.3, n * 0.2)
    struct_off = nt["易"] > tgt[0] + 2 or nt["难"] < tgt[2] - 1.5
    cards.append({"label": "先验结构 易 / 中 / 难",
                  "value": f"{nt['易']} / {nt['中']} / {nt['难']}",
                  "hint": f"目标 5:3:2 ≈ {tgt[0]:.0f} / {tgt[1]:.0f} / {tgt[2]:.0f}；估 P≈0.80/0.65/0.50",
                  "tone": "warn" if struct_off else ""})

    # 考后校准：预估基线 vs 实测
    cal = calibrate(rows) if (baseline and tested) else {}
    if cal:
        cards.append({"label": "预估—实测 平均绝对误差", "value": f"{cal['mae']:.2f}",
                      "hint": f"平均{'高估' if cal['bias'] < 0 else '低估'} {abs(cal['bias']):.2f}｜相关 r={cal['r']:.2f}｜档位命中 {cal['hit']}/{cal['n']}",
                      "tone": "warn" if cal["mae"] > 0.12 else ""})
        pc, oc = cal["pre_cnt"], cal["obs_cnt"]
        cards.append({"label": "三档结构 预估 → 实测",
                      "value": f"{pc['易']}/{pc['中']}/{pc['难']} → {oc['易']}/{oc['中']}/{oc['难']}",
                      "hint": "易(≥0.80)·中(0.60—0.80)·难(<0.60)；目标 5:3:2"})
    mean_re = None
    if tested and any(r.get("p_re") is not None for r in tested):
        with_re = [r for r in tested if r.get("p_re") is not None]
        mean_re = sum(r["p_re"] for r in with_re) / len(with_re)
        mp0 = sum(r["p"] for r in tested) / len(tested)
        cards.append({"label": "融合重估 平均 P", "value": f"{mean_re:.2f}",
                      "hint": f"实测 {mp0:.2f}；先验按 w={args.prior_weight:g} 人并入，小班更稳"})

    if args.scores:
        recs = load_scores(args.scores)
        if recs:
            max_obj = args.max_obj or (2.0 * n)
            objs = [r["obj"] for r in recs]
            d, hi, lo, k = section_discrimination(objs, max_obj)
            mean_obj = sum(objs) / len(objs)
            cards.append({"label": "整卷客观均分", "value": f"{mean_obj:.1f} / {max_obj:.0f}",
                          "hint": f"N={len(objs)}；均分率 {mean_obj/max_obj:.2f}"})
            cards.append({"label": "整卷客观区分度 D", "value": f"{d:.2f}",
                          "hint": f"前/后 27%（各{k}人）得分率 {hi:.2f} / {lo:.2f}；≥0.30 可用",
                          "tone": "bad" if d < 0.20 else ("warn" if d < 0.30 else "")})
            if all(r.get("subj") is not None for r in recs):
                subs = [r["subj"] for r in recs]
                mean_sub = sum(subs) / len(subs)
                hint = f"主观得分率 {mean_sub/args.subj_max:.2f}" if args.subj_max else "均分（满分请用 --subj-max 指定）"
                cards.append({"label": "主观题均分", "value": f"{mean_sub:.1f}", "hint": hint,
                              "tone": "bad" if args.subj_max and mean_sub/args.subj_max < 0.4 else ""})

    if args.out:
        html = build_html(args.title or paper.stem, rows, meta,
                          {"cards": cards}, args.notes)
        Path(args.out).write_text(html, encoding="utf-8")
        print(f"已写出报告：{args.out}")

    if args.json_out:
        payload = {"paper": str(paper), "n": n,
                   "mean_p": (sum(r["p"] for r in tested) / len(tested)) if tested else None,
                   "mean_p_re": round(mean_re, 3) if mean_re is not None else None,
                   "prior_weight": args.prior_weight,
                   "calibration": cal or None,
                   "items": rows}
        Path(args.json_out).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"已写出 JSON：{args.json_out}")

    # 控制台摘要
    print(f"\n题目 {n} 题；" + (f"实测 {len(tested)} 题" if tested else "仅先验"))
    print(f"先验五维分档：易 {nt['易']} / 中 {nt['中']} / 难 {nt['难']}（目标 5:3:2 ≈ {tgt[0]:.0f}/{tgt[1]:.0f}/{tgt[2]:.0f}）")
    print("估 P 偏高的题：" + "、".join(
        f'{r["no"]}（{r["prior_total"]}分·估{r["prior_p_est"]:.2f}）'
        for r in rows if r["prior_tier"] == "易") if nt["易"] else "无（先验档位无“易”）")
    if tested:
        mp = sum(r["p"] for r in tested) / len(tested)
        print(f"平均难度 P={mp:.2f}；过易 {sum(1 for r in tested if r['verdict']=='过易')} 题；"
              f"0 人选错项 {sum(r.get('dead_options',0) for r in tested)} 个")
        if mean_re is not None:
            print(f"融合重估平均 P={mean_re:.2f}（先验权重 w={args.prior_weight:g}）")
        low = sorted(tested, key=lambda r: r["p"])[:5]
        print("最难的 5 题：" + "、".join(f'{r["no"]}（P={r["p"]:.2f}）' for r in low))
        top = sorted(tested, key=lambda r: -r["p"])[:5]
        print("最易的 5 题：" + "、".join(f'{r["no"]}（P={r["p"]:.2f}）' for r in top))
        if cal:
            print(f"校准：MAE={cal['mae']:.2f}；平均{'高估' if cal['bias']<0 else '低估'} {abs(cal['bias']):.2f}；"
                  f"r={cal['r']:.2f}；三档命中 {cal['hit']}/{cal['n']}")
            pc, oc = cal["pre_cnt"], cal["obs_cnt"]
            print(f"结构：预估 易{pc['易']}/中{pc['中']}/难{pc['难']} → 实测 易{oc['易']}/中{oc['中']}/难{oc['难']}")
            print("偏差最大的 5 题：" + "、".join(
                f'{r["no"]}（估{r["prior_p_est"]:.2f}→实{r["p"]:.2f}，Δ{r["p"]-r["prior_p_est"]:+.2f}）'
                for r in sorted(tested, key=lambda r: -abs(r["p"] - r["prior_p_est"]))[:5]))
    else:
        print(f"疑似偏易（≥2 个绝对化干扰项）：{sum(1 for r in rows if r['n_dead_candidate']>=2)}/{n}；"
              f"正确项最长：{sum(1 for r in rows if r['correct_longest'])}/{n}")


def best_s(item):
    if item.get("best_distractor_rate") is None:
        return "—"
    return f'{item["best_distractor"]} {item["best_distractor_rate"]*100:.0f}%'


if __name__ == "__main__":
    main()
