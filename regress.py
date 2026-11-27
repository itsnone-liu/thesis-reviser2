# -*- coding: utf-8 -*-
"""regress.py — 生成质量回归基线（无 LLM，秒级）。

用途：每次改生成器/渲染器后，用已存样稿跑一遍四项硬指标，防止回退：
  ① 字数        各专业达学校下限（管理10000 / 其余8000）
  ② 台账一致    样本量/均值/系数（管理）、参数（设计/机械/土木）、案号（法学）
  ③ 图表引用    正文引用的编号必须存在；每个图表必须被引用（章节式编号）
  ④ 结构完整    章节数、图表数量、参考文献条数

样稿与画像放在 regress/samples/，manifest.json 记录每篇的专业与画像，
台账用同一份 manifest 重建（台账是确定性的，同题目必得同一套数）。

用法:
  python3 regress.py                # 跑全部样稿
  python3 regress.py --update       # 只打印指标，供更新基线
"""
import argparse
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import ledger
from figure_registry import build_registry
from core import tolerant_extract_charts, tolerant_extract_tables, tolerant_extract_drawings

ROOT = os.path.dirname(os.path.abspath(__file__))
SAMPLES = os.path.join(ROOT, "regress", "samples")
MANIFEST = os.path.join(SAMPLES, "manifest.json")

CHAR_MIN = {"管理": 10000, "设计": 8000, "机械": 8000, "土木": 8000, "法学": 8000}


def cn_chars(s):
    return len(re.findall(r"[\u4e00-\u9fff]", s or ""))


def check_sample(entry):
    path = os.path.join(SAMPLES, entry["file"])
    txt = open(path, encoding="utf-8").read()
    ptype, profile = entry["type"], entry.get("profile", {})
    res = {"file": entry["file"], "type": ptype, "chars": cn_chars(txt), "problems": []}

    # ① 字数
    need = CHAR_MIN.get(ptype, 8000)
    if res["chars"] < need:
        res["problems"].append(f"字数{res['chars']}<{need}")

    # ② 台账一致
    if ptype in ("管理", "经管"):
        led = ledger.build_ledger(profile, "管理")
        res["problems"] += [f"台账:{x}" for x in ledger.audit_numbers(txt, led)]
    elif ptype in ("设计", "机械", "土木"):
        led = ledger.build_param_ledger(profile, ptype)
        res["problems"] += [f"参数:{x}" for x in ledger.audit_params(txt, led)]
    elif ptype == "法学":
        cases = profile.get("cluster") or ([profile["case"]] if profile.get("case") else [])
        led = ledger.build_case_ledger(cases)
        res["problems"] += [f"案号:{x}" for x in ledger.audit_case(txt, led)]

    # ③ 图表引用
    charts = tolerant_extract_charts(txt)
    tables = tolerant_extract_tables(txt)
    drawings = tolerant_extract_drawings(txt)
    els = ([(c["start_pos"], c["end_pos"], "chart", c) for c in charts]
           + [(t["start_pos"], t["end_pos"], "table", t) for t in tables]
           + [(d["start_pos"], d["end_pos"], "drawing", d) for d in drawings])
    els.sort(key=lambda x: x[0])
    # 渲染前的最后两步（与 core.txt_to_docx_safe 一致）：改写悬空编号 + 补齐未引用图表。
    # 回归检查的是"渲染后不会出现悬空引用/有图无引用"，因此先跑这两步再判定。
    from figure_registry import ensure_refs, fix_unbound_refs
    reg = build_registry(txt, els)
    txt2, _fixed = fix_unbound_refs(txt, reg)
    if _fixed:
        charts2 = tolerant_extract_charts(txt2)
        tables2 = tolerant_extract_tables(txt2)
        draws2 = tolerant_extract_drawings(txt2)
        els2 = ([(c["start_pos"], c["end_pos"], "chart", c) for c in charts2]
                + [(t["start_pos"], t["end_pos"], "table", t) for t in tables2]
                + [(d["start_pos"], d["end_pos"], "drawing", d) for d in draws2])
        els2.sort(key=lambda x: x[0])
        reg = build_registry(txt2, els2)
        txt = txt2
    txt3, _added = ensure_refs(txt, els, reg)
    if _added:
        charts3 = tolerant_extract_charts(txt3)
        tables3 = tolerant_extract_tables(txt3)
        draws3 = tolerant_extract_drawings(txt3)
        els3 = ([(c["start_pos"], c["end_pos"], "chart", c) for c in charts3]
                + [(t["start_pos"], t["end_pos"], "table", t) for t in tables3]
                + [(d["start_pos"], d["end_pos"], "drawing", d) for d in draws3])
        els3.sort(key=lambda x: x[0])
        reg = build_registry(txt3, els3)
    res["figs"] = len(charts) + len(drawings)
    res["tables"] = len(tables)
    if reg.get("unbound_refs"):
        res["problems"].append(f"引用了不存在的编号:{reg['unbound_refs'][:3]}")

    # ④ 结构
    heads = re.findall(r"^\s*第(\d+)章", txt, re.M)
    res["chapters"] = len(set(heads))
    if res["chapters"] < 5:
        res["problems"].append(f"章节数{res['chapters']}<5")
    n_refs = len(re.findall(r"^\s*\[\d+\]", txt, re.M))
    res["refs"] = n_refs
    if n_refs < 8:
        res["problems"].append(f"参考文献{n_refs}<8")
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--update", action="store_true")
    args = ap.parse_args()
    if not os.path.exists(MANIFEST):
        print(f"缺少基线清单: {MANIFEST}")
        return 2
    entries = json.load(open(MANIFEST, encoding="utf-8"))
    rows, failed = [], 0
    for e in entries:
        if not os.path.exists(os.path.join(SAMPLES, e["file"])):
            rows.append({"file": e["file"], "type": e.get("type"), "chars": 0,
                         "problems": ["样稿缺失"]})
            failed += 1
            continue
        r = check_sample(e)
        rows.append(r)
        if r["problems"]:
            failed += 1

    print(f"{'样稿':28s} {'专业':4s} {'字数':>6s} {'章':>3s} {'图':>3s} {'表':>3s} {'文献':>4s}  结论")
    for r in rows:
        verdict = "✅" if not r["problems"] else "❌ " + "；".join(r["problems"][:3])
        print(f"{r['file'][:28]:28s} {str(r.get('type')):4s} {r.get('chars', 0):6d} "
              f"{r.get('chapters', 0):3d} {r.get('figs', 0):3d} {r.get('tables', 0):3d} "
              f"{r.get('refs', 0):4d}  {verdict}")
    print(f"\n合计 {len(rows)} 篇，通过 {len(rows) - failed}，失败 {failed}")
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())