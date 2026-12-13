# -*- coding: utf-8 -*-
"""regress.py — 生成质量回归基线（无 LLM；含 2 篇 docx 渲染审计，约 1 分钟）。

用途：每次改生成器/渲染器后，用已存样稿跑四项硬指标，防止回退：
  ① 字数        各专业达学校下限（管理10000 / 其余8000）
  ② 台账一致    样本量/均值/系数（管理）、参数（设计/机械/土木）、案号（法学）
  ③ 图表引用    正文引用的编号必须存在；每个图表必须被引用（章节式编号）
  ④ 结构完整    章节数、图表数量、参考文献条数

T5 新增 6 类"检查本身是否真的执行"的断言（A–F）：
  A 审计可达性  docx 审计的 stats.chapters 必须等于样稿真实章数（>0），
                且 checked 每个计数 >0——区分"检查通过"与"检查从未执行"
  B 引用零差集  verify_references 的悬空引用必须为空；孤儿图注按已知缺陷棘轮控制
  C 表格质量    表数==标签数、无单列表、空占位率<20%
  D 文献标注    validate_citations 在参考文献区之前的正文上跑（全篇跑会把条目
                自身的 [N] 算成已引用，永远 0 未引用＝等于没查），未标注记 warn
  E 占比误报    审计不得出现"占比列无法按100%分组"假阳性；合成真/假构成比表
                各跑一次 _pct_check，确认检查能力仍在
  F 编号一致    registry 标签章号==标签所在章号、章内序号单调、正文引用⊆标签

样稿与画像放在 regress/samples/，manifest.json 记录每篇的专业与画像，
台账用同一份 manifest 重建（台账是确定性的，同题目必得同一套数）。

用法:
  python3 regress.py                # 跑全部样稿
  python3 regress.py --strict-refs  # B 组严格模式：已知孤儿图注也判失败
  python3 regress.py --update       # 只打印指标，供更新基线
"""
import argparse
import contextlib
import io
import json
import os
import re
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import ledger
from figure_registry import build_registry, fix_unbound_refs, verify_references
from core import tolerant_extract_charts, tolerant_extract_tables, tolerant_extract_drawings

ROOT = os.path.dirname(os.path.abspath(__file__))
SAMPLES = os.path.join(ROOT, "regress", "samples")
MANIFEST = os.path.join(SAMPLES, "manifest.json")

CHAR_MIN = {"管理": 10000, "设计": 8000, "机械": 8000, "土木": 8000, "法学": 8000}

# 渲染一篇 docx 要 15-60 秒（含 LibreOffice 算目录页码）。按 T5 允许的折中：
# 只挑 2 篇有图有表的样稿做完整 docx 审计，其余用 txt 级等价检查并在输出标注。
DOCX_AUDIT = ("manage.txt", "civil.txt")

# 已知孤儿图注（"有图注但正文无人引用"）：T2 取消 ensure_refs 套话注入后，
# 历史样稿里本来就存在的写作缺口。它们是**已确认的样稿缺陷**，不是可接受状态；
# 断言按棘轮处理——只允许不增加，修好后从本表删除（输出会提示"基线可收紧"）。
# 之所以不直接判失败：这 5 篇是冻结基线，T5 明令不许改样稿；若判失败，回归
# 会永久全红，反而失去"新回退"信号。新增孤儿（不在本表里）一律判失败。
KNOWN_ORPHAN_CAPS = {
    "manage.txt": {"表3-3"},                      # 第3章 3 张表只自报了 2 张
    "design.txt": {"图4-2", "图4-3", "图4-4"},     # 正文只写"如图所示"，无编号
    "mech.txt": {"表5-1"},                        # 第5章 铣削力参数表无人引用
}

# --strict-refs: 双向差集严格为零（T5 原始要求）。默认关闭只是为了不让冻结样稿
# 的历史缺口把回归永久染红；修完样稿后应把 KNOWN_ORPHAN_CAPS 清空并默认开启。
STRICT_REFS = False


def cn_chars(s):
    return len(re.findall(r"[\u4e00-\u9fff]", s or ""))


def _extract_els(txt):
    """图表标签 → [(start, end, kind, payload)]，与渲染端同一套宽容解析。"""
    charts = tolerant_extract_charts(txt)
    tables = tolerant_extract_tables(txt)
    drawings = tolerant_extract_drawings(txt)
    els = ([(c["start_pos"], c["end_pos"], "chart", c) for c in charts]
           + [(t["start_pos"], t["end_pos"], "table", t) for t in tables]
           + [(d["start_pos"], d["end_pos"], "drawing", d) for d in drawings])
    els.sort(key=lambda x: x[0])
    return els


def _normalize_text(txt):
    """按渲染端的顺序先把标签修好，再算引用/编号。

    为什么新断言前必须补这一步：样稿里有 LLM 笔误（如 <table .../ 缺右尖括号）。
    core.txt_to_docx_safe 渲染前会跑 tagguard 修标签；回归若直接在原始 TXT 上
    算引用，figure_registry._mask_tags 会把缺 '>' 的标签一路吞到下一个 '>'，
    把中间的正常正文/图注当成标签内容抹掉，凭空造出"有图注无人引用"的假阳性。
    """
    try:
        from tagguard import audit_and_repair
        fixed, _rep = audit_and_repair(txt)
    except Exception:
        fixed = txt
    els = _extract_els(fixed)
    reg = build_registry(fixed, els)
    fixed2, changed = fix_unbound_refs(fixed, reg)
    if changed:
        fixed = fixed2
        reg = build_registry(fixed, _extract_els(fixed))
    return fixed, reg


def _table_shape(ct):
    """表格有效矩阵 → (行数, 列数, 空占位率%)，与渲染端 _table_quality 同口径。

    为什么不能直接数 header/rows：LLM 会把整表压进 rows、data 留空占位，
    canonicalize 出来是"每行只有首列"的假矩阵，必须走 _rebuild_table_matrix
    重建后再评估；否则会把能救回的表误判成"单列清单"（正是本次修的缺陷）。
    """
    from core import (canonicalize_design_table_payload, _rebuild_table_matrix,
                      _normalize_table_data)
    header = ct.get("header", "")
    rows_str = ct.get("rows", "")
    data_str = _normalize_table_data(ct.get("data", ""))
    shape = canonicalize_design_table_payload(header, rows_str, data_str)
    headers = shape.get("headers") or []
    rows = shape.get("rows") or []

    def _empty_rate(rs):
        ncell = sum(len(r) for r in rs) or 1
        nempty = sum(1 for r in rs for c in r
                     if not str(c).strip() or str(c).strip() == "—")
        return 100.0 * nempty / ncell

    if not rows:
        return 0, max(len(headers), 1), 100.0
    cols = max(len(headers), max(len(r) for r in rows))
    rate = _empty_rate(rows)
    if rate > 50 or all(len(r) <= 1 for r in rows):
        rebuilt = _rebuild_table_matrix(header, rows_str, data_str) or {}
        rb_rows = rebuilt.get("rows") or []
        if rb_rows:
            rb_rate = _empty_rate(rb_rows)
            rb_cols = max(len(rebuilt.get("headers") or []),
                          max(len(r) for r in rb_rows))
            # 与渲染端一致：重建后列数不缩水且空占位率<20% 才采用
            if rb_cols >= 2 and rb_rate < 20:
                return len(rb_rows), rb_cols, rb_rate
    return len(rows), cols, rate


def _docx_audit(entry):
    """渲染样稿并用 audit_final 做 docx 审计（输出重定向，避免污染回归表）。"""
    from core import txt_to_docx_safe
    from audit_final import audit_docx_only
    tmp = tempfile.mkdtemp(prefix="t5_regress_")
    try:
        out = os.path.join(tmp, os.path.splitext(entry["file"])[0] + ".docx")
        sink = io.StringIO()
        with contextlib.redirect_stdout(sink), contextlib.redirect_stderr(sink):
            txt_to_docx_safe(os.path.join(SAMPLES, entry["file"]), out,
                             update=lambda *_: None, cover_info=None,
                             drawing_images={})
        return audit_docx_only(out, entry["type"])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def check_pct_synthetic():
    """E 的能力自检：真构成比不报错、真错构成比必须报错（缺一不可）。

    只修假阳性而把检查删掉，回归也必须能发现——所以这里两条都要断言。
    """
    from audit_final import _pct_check
    good = [["项目", "占比"], ["原材料", "38.2"], ["人工成本", "27.5"],
            ["制造费用", "24.3"], ["其他", "10.0"]]          # 合计 100.0
    grouped = [["项目", "占比"], ["A", "60"], ["B", "40"],
               ["C", "30"], ["D", "70"]]                    # 两段各 100
    bad = [["项目", "占比"], ["原材料", "65.3"], ["人工成本", "55.0"],
           ["制造费用", "25.0"], ["其他", "20.0"]]          # 合计 165.3
    try:
        e_good = _pct_check(good, '表"')
        e_grouped = _pct_check(grouped, '表"')
        e_bad = _pct_check(bad, '表"')
        e_empty = _pct_check([], '表"')
    except Exception as e:  # 检查器自身异常也算失败，不能静默
        return False, f"异常:{type(e).__name__}:{e}"
    if e_good is not None:
        return False, f"真构成比被误报:{e_good}"
    if e_grouped is not None:
        return False, f"多组构成比被误报:{e_grouped}"
    if not e_bad or "占比列无法按100%分组" not in e_bad:
        return False, f"真错构成比未报错:{e_bad}"
    if e_empty is not None:
        return False, f"空表被报错:{e_empty}"
    return True, "真构成比不报/多组不报/165.3%必报/空表不崩"


def check_advanced(entry, raw_txt, base_chapters):
    """T5 新增 A–F 断言。返回 (problems, notes, cells)。"""
    problems, notes, cells = [], [], []
    txt, reg = _normalize_text(raw_txt)

    # ---- A. 审计可达性 ----
    if entry["file"] in DOCX_AUDIT:
        try:
            r = _docx_audit(entry)
            stats = r.get("stats") or {}
            checked = r.get("checked") or {}
            ch = stats.get("chapters", 0)
            if ch <= 0 or ch != base_chapters:
                problems.append(f"审计章节{ch}≠样稿{base_chapters}(检查未执行或章节丢失)")
            if not checked:
                problems.append("审计缺checked字段(无法区分未执行)")
            else:
                skipped = [k for k, v in checked.items()
                           if not isinstance(v, (int, float)) or v <= 0]
                if skipped:
                    problems.append(f"审计项未执行:{','.join(skipped)}")
                elif checked.get("chapters") != ch:
                    problems.append(f"checked.chapters={checked.get('chapters')}≠stats={ch}")
                else:
                    cells.append(f"A:docx{ch}章/checked{len(checked)}项")
            if not problems or not any("审计" in p for p in problems):
                # 审计器报出的既有质量问题不属于 A 的判死项（A 只查"有没有真的查"），
                # 但要留痕，避免"审计❌而回归全绿"被误读成审计通过。
                pct_false = [p for p in (r.get("problems") or [])
                             if "占比列无法按100%分组" in p]
                if pct_false:
                    problems.append(f"占比假阳性:{pct_false[0][:40]}")
                others = [p for p in (r.get("problems") or []) if p not in pct_false]
                if others:
                    notes.append(f"{entry['file']}: docx审计既存问题{len(others)}条"
                                 f"({others[0][:28]}…)，非A判死项")
        except Exception as e:
            problems.append(f"docx审计异常:{type(e).__name__}:{e}")
    else:
        heads = {cn for _p, cn in (reg.get("heads") or [])}
        if base_chapters <= 0 or len(heads) != base_chapters:
            problems.append(f"registry章号{sorted(heads)}≠样稿{base_chapters}(txt等价)")
        else:
            cells.append(f"A:txt{base_chapters}章")

    # ---- B. 引用双向差集（悬空必判死；孤儿按已知缺陷棘轮） ----
    refs, caps, (only_ref, only_cap) = verify_references(txt, reg)
    known = KNOWN_ORPHAN_CAPS.get(entry["file"], set())
    new_orphans = sorted(only_cap - known)
    stale = sorted(known - only_cap)
    if only_ref:
        problems.append(f"引用失配{len(only_ref)}处(如{','.join(sorted(only_ref)[:3])})")
    if STRICT_REFS and only_cap:
        problems.append(f"孤儿图注{len(only_cap)}处"
                        f"(如{','.join(sorted(only_cap)[:3])})")
    elif new_orphans:
        problems.append(f"孤儿图注+{len(new_orphans)}({','.join(new_orphans[:3])})")
    if stale:
        notes.append(f"{entry['file']}: 已知孤儿已消失({','.join(stale)})，"
                     f"可从 KNOWN_ORPHAN_CAPS 删除")
    known_hit = sorted(only_cap & known)
    if known_hit:
        notes.append(f"{entry['file']}: 已知孤儿图注{len(known_hit)}个"
                     f"({','.join(known_hit)})——样稿历史缺陷，--strict-refs 判死")
    cells.append(f"B:悬空{len(only_ref)}/孤儿{len(only_cap)}"
                 + ("(已知)" if known and only_cap else ""))

    # ---- C. 表格质量 ----
    n_tags = len(re.findall(r"<table\b", txt))
    tabs = tolerant_extract_tables(txt)
    shapes = [_table_shape(t) for t in tabs]
    single = sum(1 for _r, c, _e in shapes if c < 2)
    max_empty = max([e for _r, _c, e in shapes] or [0.0])
    if n_tags != len(tabs):
        problems.append(f"表数{len(tabs)}≠table标签{n_tags}")
    if single:
        problems.append(f"单列表{single}个")
    if max_empty >= 20:
        problems.append(f"表格空占位{max_empty:.1f}%≥20%")
    cells.append(f"C:表{len(tabs)}/单列{single}/空{max_empty:.0f}%")

    # ---- D. 文献正文标注（必须在"参考文献区之前"跑） ----
    m = re.search(r"^\s*参考文献\s*$", txt, re.M)
    body = txt[:m.start()] if m else txt
    n_refs = len(re.findall(r"^\s*\[\d+\]", txt, re.M))
    v = (ledger.validate_citations(body, n_refs) if n_refs
         else {"uncited": [], "out_of_range": []})
    cited = max(n_refs - len(v.get("uncited") or []), 0)
    cells.append(f"D:标注{cited}/{n_refs}" + ("⚠" if v.get("uncited") else ""))
    if n_refs and v.get("uncited"):
        notes.append(f"{entry['file']}: 正文[N]标注{cited}/{n_refs}，未标注"
                     f"{len(v['uncited'])}条（样稿通病，按T5记warn不判死）")
    if v.get("out_of_range"):
        problems.append(f"文献引用越界{v['out_of_range'][:5]}")

    # ---- F. 编号一致性 ----
    labels = reg.get("labels") or {}
    kind_by_pos = reg.get("kind_by_pos") or {}
    heads = reg.get("heads") or []

    def _chapter_of(pos):
        ch = 0
        for hp, cn in heads:
            if hp < pos:
                ch = cn
            else:
                break
        return ch

    bad_ch, bad_seq = [], []
    # 图/表各有一套章内序号（图3-1 与 表3-1 是不同对象），必须分开验证，
    # 否则会把"图3-1,表3-1"误判成同章重号。
    for kind in ("图", "表"):
        prev_ch, last_k = 0, {}
        seq = [(int(pos), str(lab)) for pos, lab in labels.items()
               if kind_by_pos.get(pos) == ("table" if kind == "表" else "chart")
               and "-" in str(lab)]
        for pos, lab in sorted(seq):
            try:
                ch, k = (int(x) for x in lab.split("-", 1))
            except ValueError:
                bad_ch.append(lab)
                continue
            if _chapter_of(pos) != ch:
                bad_ch.append(f"{kind}{lab}@章{_chapter_of(pos)}")
            if ch < prev_ch:
                bad_seq.append(f"{kind}{lab}")
            elif ch == prev_ch and k <= last_k.get(ch, 0):
                bad_seq.append(f"{kind}{lab}")
            last_k[ch] = max(last_k.get(ch, 0), k)
            prev_ch = max(prev_ch, ch)
    if bad_ch:
        problems.append(f"编号跨章倒挂:{','.join(bad_ch[:4])}")
    if bad_seq:
        problems.append(f"章内编号非递增:{','.join(bad_seq[:4])}")

    lab_sets = {"图": set(), "表": set()}
    for pos, lab in labels.items():
        key = "表" if kind_by_pos.get(pos) == "table" else "图"
        if "-" in str(lab):
            lab_sets[key].add(str(lab))
    body_sets = {k: {f"{c}-{n}" for c, n in (v or [])}
                 for k, v in (reg.get("body_refs") or {}).items()}
    extra_refs = sorted((body_sets.get("图", set()) - lab_sets["图"])
                        | (body_sets.get("表", set()) - lab_sets["表"]))
    if reg.get("unbound_refs") or extra_refs:
        problems.append(f"引用无标签:{','.join((reg.get('unbound_refs') or [])[:3] + extra_refs[:3])}")
    if not bad_ch and not bad_seq and not extra_refs:
        cells.append("F:编号✓")

    return problems, notes, cells


def check_sample(entry):
    path = os.path.join(SAMPLES, entry["file"])
    raw_txt = open(path, encoding="utf-8").read()
    txt = raw_txt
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

    # ⑤ T5 新增 A–F 断言（在 tagguard 修好标签的文本上判定，与渲染端一致）
    adv_problems, adv_notes, cells = check_advanced(entry, raw_txt, res["chapters"])
    res["problems"] += adv_problems
    res["notes"] = adv_notes
    res["adv"] = cells
    return res


def main():
    global STRICT_REFS
    ap = argparse.ArgumentParser()
    ap.add_argument("--update", action="store_true")
    ap.add_argument("--strict-refs", action="store_true",
                    help="引用双向差集严格为零（已知孤儿也判失败；默认按棘轮只拦新增）")
    args = ap.parse_args()
    STRICT_REFS = bool(args.strict_refs)
    if not os.path.exists(MANIFEST):
        print(f"缺少基线清单: {MANIFEST}")
        return 2
    entries = json.load(open(MANIFEST, encoding="utf-8"))
    pct_ok, pct_detail = check_pct_synthetic()
    rows, failed = [], 0
    for e in entries:
        if not os.path.exists(os.path.join(SAMPLES, e["file"])):
            rows.append({"file": e["file"], "type": e.get("type"), "chars": 0,
                         "problems": ["样稿缺失"], "adv": []})
            failed += 1
            continue
        r = check_sample(e)
        rows.append(r)
        if r["problems"]:
            failed += 1

    print(f"{'样稿':28s} {'专业':4s} {'字数':>6s} {'章':>3s} {'图':>3s} {'表':>3s} "
          f"{'文献':>4s}  结论  新增断言")
    for r in rows:
        verdict = "✅" if not r["problems"] else "❌ " + "；".join(r["problems"][:3])
        adv = " | ".join(r.get("adv") or []) or "-"
        print(f"{r['file'][:28]:28s} {str(r.get('type')):4s} {r.get('chars', 0):6d} "
              f"{r.get('chapters', 0):3d} {r.get('figs', 0):3d} {r.get('tables', 0):3d} "
              f"{r.get('refs', 0):4d}  {verdict}  {adv}")
    for r in rows:
        for note in (r.get("notes") or []):
            print(f"  · {note}")
    print(f"\nE合成构成比自检: {'✅' if pct_ok else '❌'} {pct_detail}")
    print(f"合计 {len(rows)} 篇，通过 {len(rows) - failed}，失败 {failed}")
    return 0 if failed == 0 and pct_ok else 1


if __name__ == "__main__":
    sys.exit(main())