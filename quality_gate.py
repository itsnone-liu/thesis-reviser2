# -*- coding: utf-8 -*-
"""quality_gate.py — 交付前质量闸门：审计 → 修复 → 重新渲染 → 复审。

为什么要独立成模块：旧 webapp 只在渲染子进程里审计一次，verdict 是 ❌ 也照样
status="done"，用户拿到的是"3/5 篇不合格"的成品。用户拍板的交付语义是
「先修复再交付，不阻断」——先尽力把能确定性修好的问题修掉，修不好才拦。

流程（txt 是唯一的修复对象，docx 只是审计证据）：
    A0 = audit(render(txt))
    有问题 → repair(txt) → render → A1 → 与上一轮比问题数
    问题数严格下降就继续下一轮；不降 / 轮次用尽 / 无可修项 → 停止
    最终 verdict ✅ 且无阻断项 → 交付；否则回报 unrepairable（带原因）

三条纪律：
  1. 修复只改文本，改完必须重新渲染再复审——拿旧 docx 复审等于自欺。
  2. 每轮问题数必须严格下降，否则立即停（防振荡/防无限修）。
  3. 修复不越过"静默改写"边界：能确定性对齐的（编号/引用/标注/自指）直接改；
     需要代写内容的（整段摘要、关键词表）只做定向补写并段后对账，对账不过就丢弃。
"""
from __future__ import annotations

import json
import os
import re
import time

# 单轮软超时（秒）。渲染/LLM 都是同步阻塞调用，进程内无法强杀；这里在每一步
# 前后检查截止时间，到点就不再进入下一步与下一轮，保证整体一定能退出并回报原因。
# 2026-12-14：固定 180 秒不足 —— 一轮里含一次完整渲染（设计/机械/土木要调外部
# 生图 API，单张约 60 秒），180 秒会在渲染中途把后续修复步骤全部跳过。
# 改为按图纸数量估算，与 webapp 的子进程超时口径保持一致。
ROUND_TIMEOUT = 180
# 图纸类渲染的额外时间预算（秒/张）。
ROUND_TIMEOUT_PER_DRAWING = 90
# 排版与审计的固定预算（秒）。
ROUND_TIMEOUT_BASE = 240


def round_timeout_for(txt: str) -> int:
    """按论文里的图纸数量估算单轮预算。

    图纸多 → 渲染慢 → 单轮预算必须跟着涨，否则闸门会在渲染中途放弃修复，
    把"还能修"的问题误判成"修不好"。
    """
    n = 0
    if txt:
        n = txt.count("<drawing") + txt.count("<graphic")
    return max(ROUND_TIMEOUT, ROUND_TIMEOUT_BASE + ROUND_TIMEOUT_PER_DRAWING * n)
# 单次 LLM 修复的 token 上限：修复轮不该跟正文生成抢订阅窗口的配额。
LLM_MAX_TOKENS = 1200
# 一次闸门最多调几次 LLM（摘要定向返修 / 表格定向重排各一套预算），
# 避免"修不好就反复试"烧配额。
MAX_LLM_CALLS = 2
# 单类问题的单轮处理上限，防止畸形输入把一轮拖成几分钟。
MAX_ITEMS = 20


# ============================================================
# 对外主入口
# ============================================================
def audit_and_repair_until_pass(txt_path, docx_path, ptype, cover=None,
                                max_rounds=3, update=None, render_fn=None,
                                ledger_obj=None):
    """审计 → 修复 → 重渲染 → 复审，直到通过 / 不可修 / 轮次用尽。

    参数：
      txt_path   原始论文 txt（只读；修复结果写到 docx 同名的 .repaired.txt，
                 避免把调用方给的现场文件直接改掉）
      docx_path  渲染输出 docx（也是审计对象）
      ptype      专业（管理/设计/机械/土木/法学）
      cover      封面信息（法学需要，其余传 None 即可）
      max_rounds 最多跑几轮修复
      update     进度回调 update(msg, pct)，可为 None
      render_fn  可选的渲染实现（默认 renderer.render）；集成层要换成子进程渲染
                 时从这里注入，闸门本身不关心进程模型
      ledger_obj 可选台账对象（有就做数值冲突对账；没有就跳过，见 _repair_ledger）

    返回 dict：
      verdict / rounds / initial_problems / final_problems / repaired /
      unrepairable / passed / audit，另附 txt、txt_path、history、elapsed。
    """
    t0 = time.monotonic()
    max_rounds = max(0, int(max_rounds or 0))
    txt = _read_text(txt_path)
    # 自报清单只从"生成产物"读一次: 渲染会剥掉 [FIGURES] 块, 每轮重取会让第二轮的
    # "自报图表缺失"凭空消失(实测法学第1轮从6项掉到4项, 掉的是两条 hard)
    declared = _declared_labels(txt)
    work_txt = _work_txt_path(docx_path)
    state = {"llm_calls": 0}
    diagnostics = []

    initial, final = [], []
    repaired, unrep, reasons = [], [], {}
    history = []
    rounds = 0
    verdict = "❌"
    audit, receipt = {}, None
    passed = False
    prev = None  # 上一轮的 (hard 数, 总问题数), 用于收敛判定

    for r in range(max_rounds + 1):
        deadline = time.monotonic() + round_timeout_for(txt)
        audit, receipt, rendered = _audit_once(txt, work_txt, docx_path, ptype, cover,
                                               update, render_fn, r, max_rounds,
                                               declared=declared)
        # 交付同源(P1-2): 后续修什么、最后交付什么, 都以"这一版 docx 实际排版用的文本"
        # 为底本。否则渲染期做的占位符替换/编号改写只进 docx, 下发 txt 还是替换前那份。
        if rendered is not None and rendered != txt:
            txt = rendered
            _write_text(work_txt, txt)
        verdict = audit.get("verdict") or "❌"
        probs = _dedup_problems(
            _collect_problems(txt, audit, receipt, ptype, ledger_obj, diagnostics))
        if r == 0:
            initial = probs
        final = probs
        n_hard = sum(1 for p in probs if p.get("level") == "hard")
        history.append({"round": r, "verdict": verdict, "problems": len(probs),
                        "hard": n_hard})
        _emit(update, f"质量检查第{r}轮：{verdict} 待修{len(probs)}项(阻断{n_hard})",
              5 + int(85 * r / max(1, max_rounds + 1)))

        if not probs:
            passed = True
            break
        if r >= max_rounds:
            break
        # 收敛判定(P2-1): 只有 hard 数不降 **且** 总问题数也不降才算振荡。
        # 旧判据只看总数, 法学第0/1轮都是2项(全是warn)就被判"未下降"提前停止,
        # 后续本来可修的 warn 项一次都没试。
        if prev is not None:
            prev_hard, prev_total = prev
            if n_hard >= prev_hard and len(probs) >= prev_total:
                unrep.append(_un("convergence",
                                 f"问题数 {prev_total}→{len(probs)} 未下降"
                                 f"(阻断{prev_hard}→{n_hard})",
                                 "修复未收敛（阻断项与总数都不降），提前停止以免振荡"))
                break
        prev = (n_hard, len(probs))
        new_txt, acts, urs = _repair(txt, probs, ptype, state, update, deadline,
                                     receipt, ledger_obj)
        if not acts and new_txt == txt:
            # 一条可修项都没有：再跑一轮也是同样的结果。这一轮不算"跑过修复轮"，
            # 否则"已 ✅、只剩补不齐的软问题"会被记成空转 2 轮。
            unrep += urs
            for u in urs:
                reasons[u.get("detail") or ""] = u.get("reason") or ""
            break
        rounds = r + 1
        repaired += acts
        for u in urs:
            reasons[u.get("detail") or ""] = u.get("reason") or ""
        unrep += urs
        txt = new_txt
        _write_text(work_txt, txt)

    # 交付判据只看"审计结论 + 阻断项"：docx 审计 ✅ 且没有阻断性缺陷就交付。
    # 剩下的软问题（文献标注补不齐、套话句定位不到）记进 unrepairable 随成品附上，
    # 不拿它们阻断交付——用户拍板的是"先修复再交付"，不是"零瑕疵才交付"。
    hard_left = [p for p in final if p.get("level") == "hard"]
    if verdict == "✅" and not hard_left:
        passed = True

    if not passed:
        unrep = _finalize_unrepairable(final, unrep, reasons)
    _emit(update, ("质量检查通过" if passed else f"质量检查未通过：{len(final)}项待处理"),
          95)
    return {
        "verdict": verdict,
        "rounds": rounds,
        "initial_problems": initial,
        "final_problems": final,
        "repaired": repaired,
        "unrepairable": _dedup(unrep),
        "passed": passed,
        "audit": audit,
        "txt": txt,
        "txt_path": work_txt,
        "history": history,
        "diagnostics": diagnostics,
        "elapsed": round(time.monotonic() - t0, 1),
    }


# ============================================================
# 审计执行
# ============================================================
def _default_render(work_txt, docx_path, ptype, cover, drawing_folder, cb):
    """默认渲染实现：进程内调用。子进程模型由集成层用 render_fn 注入。"""
    from renderer import render
    render(work_txt, docx_path, ptype, cover, drawing_folder, cb)


def _audit_once(txt, work_txt, docx_path, ptype, cover, update, render_fn, r, max_rounds,
                declared=None):
    """写 txt → 渲染 → 审计 docx，返回 (audit, 渲染回执, 同源文本)。

    第三个返回值是"这一版 docx 实际用的文本"(core 渲染时落在 docx 旁的 .rendered.txt)。
    闸门用它做后续修复与最终交付的底本，保证下发的 txt 与 docx 同源。
    declared 由调用方传入(自报清单在渲染时已被剥离, 不能每轮从 txt 里重取, 否则
    第一轮之后"自报图表缺失"就查不出来了)。
    """
    _write_text(work_txt, txt)
    # 先删旧 docx：渲染失败时若留着上一轮产物，审计会把"没渲染成功"当成
    # "渲染通过"，是最容易骗过闸门的一条路径。同源文本(.rendered.txt)一起删——
    # 否则这一轮没写出新文本时会误读上一轮的，把旧底本当成新底本交付。
    for _stale in (docx_path, str(docx_path) + ".rendered.txt"):
        try:
            if os.path.exists(_stale):
                os.remove(_stale)
        except OSError:
            pass

    span = max(5, int(85 / max(1, max_rounds + 1)))
    base = 5 + r * span

    def cb(msg, pct):
        try:
            p = max(0.0, min(100.0, float(pct)))
        except (TypeError, ValueError):
            p = 0.0
        _emit(update, msg, base + int(span * p / 100.0))

    fn = render_fn or _default_render
    try:
        fn(work_txt, docx_path, ptype, cover, None, cb)
    except Exception as e:  # 渲染失败本身就是一条阻断性缺陷，不能让它冒泡杀死任务
        return _synthetic_audit(docx_path, ptype, f"渲染失败: {e}"), None, None
    if not os.path.exists(docx_path):
        return _synthetic_audit(docx_path, ptype, "渲染失败: 未产出 docx"), None, None
    rendered = _read_rendered_text(docx_path)
    try:
        from audit_final import audit_docx_only
        # 自报清单要传进审计：法学"自报3个图表但一个标签都没有"此前判 ✅(空过)
        audit = audit_docx_only(docx_path, ptype,
                                declared=declared if declared is not None
                                else _declared_labels(txt))
    except Exception as e:
        return _synthetic_audit(docx_path, ptype, f"审计失败: {e}"), None, rendered
    # 生图额度告警必须并进审计结果。
    # 2026-12-14 实测：AIHubMix 余额不足(403 insufficient_user_quota)时，图纸会
    # 自动兜底成本地确定性图 —— 系统行为正确，但 quality_gate 这里是自己重跑
    # audit_docx_only，把 render_task 里追加的"额度已满"警告丢掉了，
    # 用户拿到的是降级图纸却看不到任何提示。这里补回来。
    try:
        from core import image_quota_warning
        _meta = str(docx_path) + ".render_meta.json"
        if os.path.exists(_meta):
            with open(_meta, encoding="utf-8") as f:
                _dd = (json.load(f) or {}).get("drawings_dir") or ""
            _info = image_quota_warning(_dd) if _dd else None
            if _info:
                audit.setdefault("problems", []).append(
                    "⚠️ 生图额度已满（%s｜%s）：图纸已用本地确定性图兜底，"
                    "充值后重跑可换回 API 图" % (_info.get("reason", "")[:60], _info.get("time", "")))
                audit["image_quota_exhausted"] = _info
    except Exception:
        pass
    return audit, _read_receipt(docx_path), rendered


def _declared_labels(txt):
    """[FIGURES] 自报清单 → ["图5-1", "表3-1"]（与 core 渲染前对账同一口径）。"""
    out = []
    for blk in re.findall(r"\[FIGURES\]\s*(.*?)\[/FIGURES\]", txt or "", re.S):
        for line in blk.splitlines():
            m = re.match(r"^\s*([图表]\s*\d{1,2}(?:-\d{1,2})?)\s+\S", line)
            if m:
                out.append(re.sub(r"\s+", "", m.group(1)))
    return out


def _read_rendered_text(docx_path):
    """读 core 落在 docx 旁的"实际排版文本"（同源交付的唯一真相源）。"""
    try:
        with open(str(docx_path) + ".rendered.txt", encoding="utf-8") as f:
            return f.read()
    except Exception:
        return None


def _synthetic_audit(docx_path, ptype, problem):
    return {"file": docx_path, "type": ptype, "verdict": "❌",
            "problems": [problem], "stats": {}, "checked": {}, "fixes": []}


def _read_receipt(docx_path):
    """读渲染回执（core 写在 docx 旁）：表格/图表的真实渲染成败只在这里。"""
    try:
        with open(str(docx_path) + ".report.json", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


# ============================================================
# 问题采集
# ============================================================
def _collect_problems(txt, audit, receipt, ptype, ledger_obj, diagnostics):
    """汇总"审计结论 + 文本层检查"为一等问题列表。

    level=hard 表示阻断交付（docx 审计判 ❌ 的那些）；level=warn 表示能修就修、
    修不掉也仍然交付（例如文献标注缺失：docx 结构合规，但正文品质不够）。
    """
    probs = []
    audit = audit or {}
    hard = audit.get("verdict") == "❌"
    for p in audit.get("problems") or []:
        probs.append(_p("docx", str(p), "hard" if hard else "warn"))

    for name, fn in (("refs", _ref_problems),
                     ("orphan_refs", _orphan_problems),
                     ("ref_quality", _quality_problems),
                     ("citations", _citation_problems),
                     ("abstract", lambda t: _abstract_problems(t, ptype)),
                     ("selfref", _selfref_problems),
                     ("ledger", lambda t: _ledger_problems(t, ptype, ledger_obj))):
        try:
            probs += fn(txt) or []
        except Exception as e:  # 检查器自身异常不能拖垮闸门，但要留痕
            diagnostics.append(f"{name} 检查异常: {e}")
    try:
        probs += _table_problems(receipt) or []
    except Exception as e:
        diagnostics.append(f"tables 检查异常: {e}")
    return probs


def _figures_block_masked(txt):
    """把 [FIGURES]…[/FIGURES] 自报清单抹成等长空白（位置不变）。

    自报清单长得像引用（"图5-1 标题"），不抹掉会让双向差集失真：自报过的号会被
    当成"正文引用过"，孤儿图表就查不出来；自报但没标签的号又会变成假"引用失配"。
    """
    return re.sub(r"\[FIGURES\].*?(?:\[/FIGURES\]|$)",
                  lambda m: re.sub(r"[^\n]", " ", m.group(0)), txt or "", flags=re.S)


def _ref_problems(txt):
    """正文引用编号在图表编号集合里不存在 → 引用失配（与审计同一套双向差集）。"""
    from figure_registry import verify_references
    _els, reg = _els_and_registry(txt)
    _refs, _caps, (only_ref, _only_cap) = verify_references(_figures_block_masked(txt), reg)
    if not only_ref:
        return []
    sample = ",".join(sorted(only_ref)[:6])
    return [_p("refs", f"图表引用失配{len(only_ref)}处(如{sample})", "warn")]


def _orphan_problems(txt):
    """双向差集的另一半：有图注、正文一次都没引用（only_cap）。

    为什么必须报（2026-12-14 E2E）：4/5 篇存在这种孤儿图表（机械 8 条、土木 9 条、
    设计 2 条、管理 4 条），旧闸门只修 only_ref，这些图表等于白画——图在论文里，
    论证里却从没出现过。级别 warn 是因为它能被 _repair_orphan_refs 自动补上；
    补不上的会落到 unrepairable 随成品附原因。
    """
    from figure_registry import verify_references
    _els, reg = _els_and_registry(txt)
    if not reg:
        return []
    _refs, _caps, (_only_ref, only_cap) = verify_references(_figures_block_masked(txt), reg)
    if not only_cap:
        return []
    sample = ",".join(sorted(only_cap)[:6])
    return [_p("orphan_refs", f"图表无人引用{len(only_cap)}处(如{sample})", "warn")]


def _quality_problems(txt):
    """套话式引用（"相关数据如图X所示。"）——审计不判死，但正文是废话。"""
    from figure_registry import check_reference_quality
    _els, reg = _els_and_registry(txt)
    bad = check_reference_quality(txt, reg) or []
    if not bad:
        return []
    sample = "；".join(f"{b.get('ref')}({b.get('reason')})" for b in bad[:3])
    return [_p("ref_quality", f"引用质量不合格{len(bad)}处(如{sample})", "warn")]


def _citation_problems(txt):
    """参考文献条目在正文里 0 处标注。

    只拿"参考文献区之前"的正文去对账：ledger.validate_citations 会把文献条目
    自身的 "[1]" 也算成已引用（对全篇跑永远是 0 未引用，等于没查）。
    """
    import ledger
    body, entries = _body_and_entries(txt)
    if not entries:
        return []
    v = ledger.validate_citations(body, max(entries))
    uncited = [n for n in (v.get("uncited") or []) if n in entries]
    if not uncited:
        return []
    return [_p("citations", f"文献未标注{len(uncited)}条(如{_fmt_nums(uncited[:6])})", "warn")]


def _abstract_problems(txt, ptype):
    """摘要区完整性：整体缺失 / 关键词缺失 / 三段式缺维度。"""
    import ledger
    probs = []
    head = txt[:4000]
    if not re.search(r"摘\s*要", head):
        probs.append(_p("abstract", "缺摘要", "warn"))
    elif not re.search(r"摘\s*要\s*\n(.{80,})", txt, re.S):
        probs.append(_p("abstract", "摘要过短", "warn"))
    if not re.search(r"关键词", txt[:6000]):
        probs.append(_p("abstract", "缺关键词", "warn"))
    if probs:
        return probs
    va = ledger.validate_abstract(txt, ptype)
    for miss in va.get("missing") or []:
        probs.append(_p("abstract", f"摘要缺{miss}", "warn"))
    return probs


def _selfref_problems(txt):
    """正文里"第N章"指向当前所在章（病句）。章边界用严格判定，见 _self_ref_spans。"""
    spans, _heads = _self_ref_spans(txt)
    if not spans:
        return []
    return [_p("selfref", f"章节自指{len(spans)}处", "warn")]


def _table_problems(receipt):
    """渲染回执里表格失败/降级（内容残缺被降级成单列清单）。

    级别=hard（2026-12-14 改）：管理实跑 2/8 张表只剩表头+1行，回执明明报了
    "内容残缺(22行,空格率67%)"，因为这里标的是 warn，闸门仍然 passed=True 交付。
    表内容残缺等于数据丢失，是交付级缺陷，必须先修好再交付（修不好就拦，不静默发）。
    """
    failed = (((receipt or {}).get("tables") or {}).get("failed") or [])
    if not failed:
        return []
    titles = "；".join(str(f.get("title") or "")[:16] for f in failed[:3])
    sample = "；".join(str(f.get("error") or "")[:20] for f in failed[:2])
    return [_p("tables", f"表格渲染失败{len(failed)}张(如{titles}): {sample}", "hard")]


def _ledger_problems(txt, ptype, ledger_obj):
    """台账/跨章数值冲突。

    两条来源：
      ① 传入 ledger_obj 时用 ledger.audit_numbers / audit_metric_numbers /
         audit_params / audit_case 对账（台账是唯一事实源）；
      ② 无论有没有台账，都跑一次 tagguard 的跨章数值一致性检查——渲染时会
         在内存里自动修正，但磁盘上的 txt 没改，下载下来两边对不上。
    """
    probs = []
    if ledger_obj:
        try:
            import ledger as _ledger
            issues = []
            if (ledger_obj.get("study") or ledger_obj.get("scales")):
                issues = _ledger.audit_numbers(txt, ledger_obj)
            elif ledger_obj.get("params"):
                issues = _ledger.audit_params(txt, ledger_obj)
            elif ledger_obj.get("cases"):
                issues = _ledger.audit_case(txt, ledger_obj)
            elif ledger_obj.get("metrics"):
                issues = _ledger.audit_metric_numbers(txt, ledger_obj)
            if issues:
                probs.append(_p("ledger", f"台账数值冲突{len(issues)}处(如{issues[0][:40]})", "warn"))
        except Exception:
            pass
    try:
        from tagguard import check_numeric_consistency
        _new, rep = check_numeric_consistency(txt)
        conflicts = (rep or {}).get("conflicts") or []
        if conflicts:
            probs.append(_p("ledger", f"跨章数值冲突{len(conflicts)}处", "warn"))
    except Exception:
        pass
    return probs


# ============================================================
# 修复轮
# ============================================================
def _repair(txt, probs, ptype, state, update, deadline, receipt, ledger_obj):
    """按问题种类依次修复，返回 (新文本, repaired, unrepairable)。"""
    kinds = {p.get("kind") for p in probs}
    docx_details = " ".join(p.get("detail") or "" for p in probs if p.get("kind") == "docx")
    acts, urs = [], []
    cur = txt

    need_abs = ("abstract" in kinds
                or "摘要" in docx_details or "关键词" in docx_details)

    steps = []
    if "refs" in kinds:
        steps.append(("refs", lambda t: _repair_references(t)))
    if "orphan_refs" in kinds:
        steps.append(("orphan_refs", lambda t: _repair_orphan_refs(t)))
    if "ref_quality" in kinds:
        steps.append(("ref_quality", lambda t: _repair_reference_quality(t)))
    if "selfref" in kinds:
        steps.append(("selfref", lambda t: _repair_self_reference(t)))
    if "citations" in kinds:
        steps.append(("citations", lambda t: _repair_citations(t)))
    if "tables" in kinds:
        steps.append(("tables", lambda t: _repair_tables(t, receipt, state, deadline)))
    if "ledger" in kinds:
        steps.append(("ledger", lambda t: _repair_ledger(t, ptype, ledger_obj)))
    if need_abs:
        steps.append(("abstract", lambda t: _repair_abstract(t, ptype, state, deadline)))

    for name, fn in steps:
        if _out_of_time(deadline):
            urs.append(_un("timeout", "单轮超时",
                           f"单轮超过预算（按图纸数估算），{name} 及后续修复未执行"))
            break
        try:
            new, a, u = fn(cur)
        except Exception as e:  # 单个修复器炸了不许带走整轮
            urs.append(_un(name, f"{name} 修复器异常", f"{type(e).__name__}: {e}"))
            continue
        cur = new
        acts += a
        urs += u
        _emit(update, f"修复 {name}: +{len(a)} 项" + (f"，{len(u)} 项修不了" if u else ""),
              90)
    return cur, acts, urs


def _repair_references(txt):
    """A. 悬空引用确定性改写（章节式 + 简单式，与渲染前同一套 registry）。"""
    from figure_registry import fix_unbound_refs
    _els, reg = _els_and_registry(txt)
    if not reg:
        return txt, [], []
    new, fixed = fix_unbound_refs(txt, reg)
    if not fixed:
        return txt, [], [_un("refs", "图表引用失配", "本论文章节结构下无法映射到同类图表编号，需人工确认引用目标")]
    before = ",".join(f.split("->")[0] for f in fixed[:6])
    after = ",".join(f.split("->")[-1] for f in fixed[:6])
    return new, [_act("refs", f"悬空引用改写{len(fixed)}处", before, after)], []


def _repair_reference_quality(txt):
    """B. 删套话引用；若删除让某张图表变成"无人引用"，补一句带分析的引用句。

    为什么不把套话直接改写成分析句：那是替用户编结论。只有"删完图表彻底没人提"
    这种编号悬空风险出现时，才用图注标题补最小信息量的一句。
    """
    from figure_registry import check_reference_quality, verify_references
    _els, reg = _els_and_registry(txt)
    bad = check_reference_quality(txt, reg) or []
    if not bad:
        return txt, [], []

    cur, dropped = txt, 0
    for item in bad[:MAX_ITEMS]:
        cur2, ok = _drop_sentence(cur, item.get("sentence"))
        if ok:
            cur, dropped = cur2, dropped + 1
    acts = ([_act("ref_quality", f"删除套话引用{dropped}处",
                  "相关数据如图所示式套话", "已删除")] if dropped else [])
    urs = []
    if dropped < len(bad):
        urs.append(_un("ref_quality", "引用质量不合格",
                       f"{len(bad) - dropped}处套话句定位失败（跨段/超长），未强行删除"))

    # 删完检查是否出现"只有图注、没有正文引用"的孤儿编号
    try:
        _els2, reg2 = _els_and_registry(cur)
        _refs, _caps, (_only_ref, only_cap) = verify_references(cur, reg2)
        # 只补"因为删了套话才变成孤儿"的编号。论文本来就没被引用过的图表不在这里
        # 补——那是正文写作缺口，不是这次删除造成的，硬补等于替用户编分析。
        touched = {str(i.get("ref")) for i in bad if i.get("ref")}
        orphan = sorted(r for r in only_cap if r in touched)[:5]
        if orphan:
            cur, added = _add_orphan_refs(cur, orphan, reg2)
            if added:
                acts.append(_act("ref_quality", f"孤儿图表补引用{added}处",
                                 ",".join(orphan), "已改写为带分析动词的引用句"))
    except Exception as e:
        urs.append(_un("ref_quality", "孤儿图表补引用", f"{type(e).__name__}: {e}"))
    return cur, acts, urs


def _add_orphan_refs(txt, orphan_labels, reg):
    """给"没有任何正文引用"的图表补一句引用（插在标签之后，不打断原句）。"""
    labels = (reg or {}).get("labels") or {}
    kind_by_pos = (reg or {}).get("kind_by_pos") or {}
    # 标签位置 → 编号；按位置从后往前插，避免偏移
    targets = []
    for pos, lab in labels.items():
        key = f"{'表' if kind_by_pos.get(pos) == 'table' else '图'}{lab}"
        if key in orphan_labels:
            targets.append((pos, key, lab))
    targets.sort(key=lambda x: -x[0])
    els = _extract_els(txt)
    end_of = {s: e for s, e, _k, _d in els}
    title_of = {s: _flat((_d or {}).get("title") or "") for s, _e, _k, _d in els}
    n = 0
    for pos, key, _lab in targets:
        end = end_of.get(pos)
        if end is None or end > len(txt):
            continue
        # 带上图表标题，避免补出来的句子又变成"该图所示"式空话
        subject = title_of.get(pos) or "该指标"
        sent = f"\n由{key}可见，{subject[:24]}的构成与分布存在差异。\n"
        txt = txt[:end] + sent + txt[end:]
        n += 1
    return txt, n


# 孤儿图表补引用句的模板。必须同时满足三件事（都是实测踩出来的）：
#   ① 含 figure_registry._ANALYTIC_VERBS 里的分析性词——否则下一轮 _quality_problems
#      又会把它判成"无分析性动词"，修好即报，来回振荡；
#   ② 必须带图表标题里的实质信息，不能是"相关数据如图X所示"式空壳；
#   ③ 只陈述"这张图表讲什么"，不替作者编因果/结论（编结论等于伪造分析）。
_ORPHAN_REF_TEMPLATES = (
    "由{lab}可见，{title}反映了本节所涉数据的具体构成与取值分布。",
    "由{lab}可见，{title}呈现了相关指标之间的对比关系与差异特征。",
    "由{lab}可见，{title}汇总了该部分维度的测算结果与占比情况。",
)


def _repair_orphan_refs(txt):
    """A2. 给"有图注、正文一次都没引用"的图表补一句带标题信息的引用句。

    为什么用确定性模板而不调 LLM（P1-1 的方案选择）：
      ① 闸门每轮都要重渲染，LLM 输出不可复现——同一份稿子两次跑出两种正文，
         回归基线和"修完再验"都没法对账；
      ② 这类句子只需要"指向 + 说清这张图表是什么"，标题本身就是实质信息；让 LLM
         写"分析"，它没有数据可依，只能凭空编因果，等于伪造分析（T2 删套话正是
         为了这个）；
      ③ 模板句必然落在分析性动词表内，不会与引用质量检查互相打架（LLM 版不保证）。
    模板按标题字符和轮换三种措辞，避免整篇都是同一句。
    """
    from figure_registry import verify_references
    els, reg = _els_and_registry(txt)
    if not reg or not els:
        return txt, [], []
    _refs, _caps, (_only_ref, only_cap) = verify_references(_figures_block_masked(txt), reg)
    if not only_cap:
        return txt, [], []
    labels = reg.get("labels") or {}
    kind_by_pos = reg.get("kind_by_pos") or {}
    title_by_pos = {s: _flat((d or {}).get("title") or "") for s, _e, _k, d in els}
    edits, acts, urs = [], [], []
    for pos, lab in sorted(labels.items()):
        if len(edits) >= MAX_ITEMS:
            break
        kind = "表" if kind_by_pos.get(pos) == "table" else "图"
        key = f"{kind}{lab}"
        if key not in only_cap:
            continue
        # 标题里常带"图1-1 "前缀，去掉后再嵌进句子，避免"由图1-1可见，图1-1 …"
        title = re.sub(r"^\s*[图表]\s*\d{1,2}(?:[-–—]\d{1,2})?\s*",
                       "", title_by_pos.get(pos) or "")
        title = title.strip(" 　，,。.；;：:")
        if len(re.findall(r"[\u4e00-\u9fff]", title)) < 4:
            urs.append(_un("orphan_refs", f"图表无人引用({key})",
                           "该标签没有可用标题，补出来的引用句只能是空壳，未补"))
            continue
        tpl = _ORPHAN_REF_TEMPLATES[sum(ord(c) for c in title) % len(_ORPHAN_REF_TEMPLATES)]
        # 标题按词边界截断，避免"…对比的取值与差异汇"这种半截话；
        # 截不到词边界就整条保留（句子略长好过断在词中间）。
        used = title
        if len(title) > 30:
            cut = title[:30]
            m = re.search(r"[\u4e00-\u9fffA-Za-z0-9]{4}$", cut)
            if m and m.start() > 0:
                used = cut[:m.start()]
            else:
                used = title
        sent = tpl.format(lab=key, title=used)
        edits.append((pos, sent, key))
        acts.append(_act("orphan_refs", f"补引用句: {key}", "正文无引用", sent[:36]))
    for pos, sent, key in sorted(edits, key=lambda x: -x[0]):
        # 位置若落在某个标签内部(畸形标签把 `>` 拖到很后面), 插进去会破坏标签属性,
        # 也会被 _mask_tags 当成属性一起抹掉——宁可记不可修, 不插坏文本。
        if txt.rfind("<", 0, pos) > txt.rfind(">", 0, pos):
            urs.append(_un("orphan_refs", f"图表无人引用({key})",
                           "标签位置处在畸形标签内部，未插入引用句以免破坏标签"))
            continue
        lead = "" if pos == 0 or (txt[pos - 1] in "\n") else "\n"
        txt = txt[:pos] + lead + sent + "\n" + txt[pos:]
    return txt, acts, urs


def _repair_self_reference(txt):
    """D. 章节自指"第N章"→"本章"。

    为什么不用 ledger.fix_self_reference：它用 ^第N章 认章头，实测会把正文里
    "第4章分析表明……"这种以章号开头的句子当成章标题（996b 有 2 处），于是把
    合法的跨章引用误改成"本章"。这里改用严格章头判定（figure_registry 同一套：
    样式/短标题/无句内标点），只改真正自指的。
    """
    spans, _heads = _self_ref_spans(txt)
    if not spans:
        return txt, [], []
    chars = list(txt)
    for s, e in reversed(spans):
        chars[s:e] = "本章"
    return "".join(chars), [_act("selfref", f"章节自指改写{len(spans)}处",
                                 f"第N章(自指){len(spans)}处", "本章")], []


def _repair_citations(txt):
    """C. 未标注文献确定性补标：按参考文献标题词命中段落，在句号前补 [N]。

    为什么按标题词而不是"平均撒"：标注要落在真正相关的论述句上，乱撒等于制造
    假引用；命中不了就如实记 unrepairable，不硬凑。
    """
    import ledger
    body, entries = _body_and_entries(txt)
    if not entries:
        return txt, [], []
    v = ledger.validate_citations(body, max(entries))
    uncited = [n for n in (v.get("uncited") or []) if n in entries][:MAX_ITEMS]
    if not uncited:
        return txt, [], []

    acts, failed = [], []
    cur = txt
    body_start = _body_start(txt)
    body_end = _ref_section_start(txt)
    if body_end <= body_start:
        return txt, [], []
    used = set()
    for n in uncited:
        toks = _ref_probe_tokens(entries[n])
        # 只在正文章节里找落点：摘要区没有"论述句"，图/表块里更不能插标注
        span, key = _best_paragraph(cur[body_start:body_end], toks, avoid=used)
        if span is None:
            failed.append(n)
            continue
        s, e = span[0] + body_start, span[1] + body_start
        seg = cur[s:e]
        dot = _last_period_outside_tags(seg)
        pos = s + dot if dot >= 0 else e
        cur = cur[:pos] + f"[{n}]" + cur[pos:]
        body_end += len(f"[{n}]")
        used.add(key)
        acts.append(_act("citations", f"补标文献[{n}]", f"未引用[{n}]",
                         f"已补到: {_flat(seg)[:24]}"))
    urs = []
    if failed:
        # 逐条记会让 unrepairable 变成几十条同义噪声，按"剩余未标注"聚合一条，
        # detail 与下一轮 _citation_problems 的措辞保持一致，便于原因回溯。
        urs.append(_un("citations", f"文献未标注{len(failed)}条(如{_fmt_nums(failed[:6])})",
                       f"{len(failed)}条文献的标题词在正文中找不到对应论述句，"
                       f"拒绝乱撒标注（乱标等于伪造引用）"))
    return cur, acts, urs


def _repair_tables(txt, receipt, state=None, deadline=None):
    """F. 表格残缺：先确定性重建矩阵，重建不了再走"只重排、不造数"的 LLM 定向返修。

    重建后把 rows/data 属性改写回标签——这样磁盘上的 txt 与 docx 一致，
    下一轮渲染不必再靠 core 的临时重建兜底。

    为什么还要 LLM 兜底：管理实跑的两张表(表5-2 22 token/3列、表5-3 17 token/4列)
    行列数除不尽，确定性重建必然错位（宁可错位不如不做）。这类残缺的真相是
    "LLM 把整表压平进 rows，压平时丢/多了分隔符"，只剩重排能救；重排不新增任何
    事实（见 _llm_reflow_table 的强校验），救不回来就如实记 unrepairable。
    """
    failed = (((receipt or {}).get("tables") or {}).get("failed") or [])
    if not failed:
        return txt, [], []
    from core import tolerant_extract_tables, _rebuild_table_matrix

    tables = tolerant_extract_tables(txt) or []
    acts, urs, edits = [], [], []
    for item in failed[:MAX_ITEMS]:
        title = (item.get("title") or "").strip()
        el = _match_table(tables, title)
        if not el:
            urs.append(_un("tables", f"表格“{title[:16]}”渲染失败", "正文里找不到同标题的 <table> 标签"))
            continue
        rb = _rebuild_table_matrix(el.get("header", ""), el.get("rows", ""),
                                   el.get("data", ""))
        rows = (rb or {}).get("rows") or []
        how = "确定性重建矩阵"
        if len(rows) < 2:
            rows = _llm_reflow_table(el, title, state, deadline) or []
            how = "LLM定向重排(仅重排不造数)"
        if len(rows) < 2:
            urs.append(_un("tables", f"表格“{title[:16]}”渲染失败",
                           "header/rows/data 无法重建为多行多列矩阵；LLM 重排也未通过强校验，"
                           "需重新生成该表（判不可修，阻断交付）"))
            continue
        tag = txt[el["start_pos"]:el["end_pos"]]
        new_tag = _rewrite_table_tag(tag, rows)
        if not new_tag:
            urs.append(_un("tables", f"表格“{title[:16]}”渲染失败",
                           "标签缺少可改写的 rows/data 属性，未强改"))
            continue
        edits.append((el["start_pos"], el["end_pos"], new_tag))
        acts.append(_act("tables", f"{how}: {title[:16]}",
                         item.get("error") or "内容残缺", f"{len(rows)}行×{len(rows[0])}列"))
    for s, e, rep in sorted(edits, key=lambda x: -x[0]):
        txt = txt[:s] + rep + txt[e:]
    return txt, acts, urs


def _table_tokens(el):
    """把 header/rows/data 拆成"原始单元格词元"（重排的唯一合法素材）。"""
    cells = [c.strip() for c in re.split(r"[;,，；|｜]+", el.get("header", "") or "")
             if c.strip()]
    toks = [t.strip() for t in re.split(r"[;,，；|｜]+", el.get("rows", "") or "")
            if t.strip()]
    toks += [t.strip() for t in re.split(r"[;,，；|｜]+", el.get("data", "") or "")
             if t.strip()]
    return cells, toks


def _llm_reflow_table(el, title, state=None, deadline=None):
    """LLM 只做"把已有词元重新排成 n 列矩阵"，不做任何内容生成。

    强校验（缺一即弃用，宁可不修也不发错表）：
      ① 每行恰为表头列数；② 至少 2 行；③ 非空单元格必须与原始词元逐一相等
      （多一个字符都算编造）；④ 原始词元必须**全部**用上（不许丢内容）；
      ⑤ 空单元格占比 < 30%。
    """
    state = state if state is not None else {}
    if state.get("table_llm_calls", 0) >= MAX_LLM_CALLS:
        return None
    if _out_of_time(deadline):
        return None
    cells, toks = _table_tokens(el)
    if len(cells) < 2 or len(toks) < len(cells):
        return None
    prompt = (
        f"下面是一张中文论文表格（表名：{title[:30]}）的表头，和它被压平后的全部单元格文本（顺序已乱）。\n"
        f"表头（列数={len(cells)}）：{','.join(cells)}\n"
        f"单元格文本（共{len(toks)}个）：\n"
        + "\n".join(f"- {t}" for t in toks) + "\n"
        "请把它们还原成表格矩阵。硬性要求：\n"
        f"1) 每行恰好 {len(cells)} 个单元格；\n"
        "2) 只能使用上面列出的文本，一个字都不许新增或改写；\n"
        "3) 原本属于同一个单元格的几段文字（原文里用逗号连在一起）请用中文逗号“，”拼回一个"
        "单元格，不要把一句话拆成两列；\n"
        "4) 每行第一列是该行的行名；某个位置确实没有对应文本时填空字符串；\n"
        "5) 只输出 JSON，格式：{\"rows\": [[\"行名\",\"值1\",\"值2\"], ...]}，不要解释。\n"
    )
    state["table_llm_calls"] = state.get("table_llm_calls", 0) + 1
    try:
        from core import call_llm
        out = call_llm(prompt, max_tokens=400, retry=2)
    except Exception:
        return None
    m = re.search(r"\{.*\}", out or "", re.S)
    if not m:
        return None
    try:
        rows = json.loads(m.group(0)).get("rows") or []
    except Exception:
        return None
    from collections import Counter
    got, parts = [], []
    for row in rows:
        if not isinstance(row, list):
            return None
        clean = [str(c or "").strip() for c in row]
        if len(clean) != len(cells):
            return None
        got.append(clean)
        # 单元格允许是"若干原始词元用逗号拼回"（原文单元格内的逗号被压平时会被拆开），
        # 但不许出现词元之外的任何文字——这是"只重排、不造数"的底线。
        for c in clean:
            parts += [t.strip() for t in re.split(r"[;,，；|｜]+", c) if t.strip()]
    if len(got) < 2:
        return None
    if Counter(parts) != Counter(toks):
        return None
    n_empty = sum(1 for row in got for c in row if not c)
    if n_empty / float(len(got) * len(cells)) > 0.3:
        return None
    return got


def _repair_ledger(txt, ptype, ledger_obj):
    """G. 台账数值冲突：台账是唯一事实源，改正文而不是改台账。"""
    import ledger as _ledger
    acts, urs = [], []
    if ledger_obj:
        try:
            if ledger_obj.get("study") or ledger_obj.get("scales"):
                new, n = _ledger.force_survey(txt, ledger_obj)
                if n:
                    txt = new
                    acts.append(_act("ledger", "调研统计量对齐台账", f"{n}处冲突", "已按台账改写"))
            elif ledger_obj.get("params"):
                new, n = _ledger.force_params(txt, ledger_obj)
                if n:
                    txt = new
                    acts.append(_act("ledger", "设计参数对齐台账", f"{n}处冲突", "已按台账改写"))
            elif ledger_obj.get("metrics"):
                urs.append(_un("ledger", "指标台账冲突",
                               "指标台账无确定性改写器（force_*），需定向改写或重生成"))
        except Exception as e:
            urs.append(_un("ledger", "台账对齐失败", f"{type(e).__name__}: {e}"))
    # 跨章数值一致性：渲染时会在内存里自动修正，这里把同样的修正落到 txt 上
    try:
        from tagguard import check_numeric_consistency
        new, rep = check_numeric_consistency(txt)
        fixed = (rep or {}).get("fixed_count") or 0
        if new != txt:
            txt = new
            n_conf = len((rep or {}).get("conflicts") or [])
            acts.append(_act("ledger", "跨章数值一致性改写",
                             f"冲突{n_conf}处", f"自动修正{fixed}处"))
    except Exception as e:
        urs.append(_un("ledger", "跨章数值一致性改写", f"{type(e).__name__}: {e}"))
    return txt, acts, urs


def _repair_abstract(txt, ptype, state, deadline):
    """E. 摘要三段式缺失：LLM 定向补写 + 段后对账；整段缺失则拒接。

    边界：静默改写允许"补一句方法与结论"，不允许"凭空写一篇摘要/拟关键词"。
    """
    import ledger
    acts, urs = [], []
    if not re.search(r"关键词", txt[:6000]):
        urs.append(_un("abstract", "缺关键词",
                       "关键词行缺失：需按选题重新拟定，自动补写会改变选题口径，不静默代写"))
    if not re.search(r"摘\s*要", txt[:4000]):
        urs.append(_un("abstract", "缺摘要",
                       "摘要区整体缺失（前4000字无“摘要”标题）：自动补写等于代写全文摘要，"
                       "超出静默改写边界，交由重生成/人工处理"))
        return txt, acts, urs
    va = ledger.validate_abstract(txt, ptype)
    if va.get("ok"):
        return txt, acts, urs
    missing = va.get("missing") or []
    if state.get("llm_calls", 0) >= MAX_LLM_CALLS:
        urs.append(_un("abstract", "摘要缺" + "/".join(missing),
                       f"本次闸门 LLM 修复次数已达上限({MAX_LLM_CALLS})，未再尝试"))
        return txt, acts, urs
    if _out_of_time(deadline):
        urs.append(_un("abstract", "摘要缺" + "/".join(missing), "单轮超时，未执行 LLM 补写"))
        return txt, acts, urs

    abstract = _abstract_body(txt)
    prompt = (
        f"你是{ptype}本科论文的摘要返修器。下面这段摘要缺少：{'、'.join(missing)}。\n"
        "只补写缺失的信息，硬性要求：\n"
        "1) 只输出2-4句中文，不要标题、不要编号、不要解释、不要markdown；\n"
        "2) 不许出现原文没有的具体数字、机构名、人名，需要数据时用定性表述；\n"
        f"3) 必须分别覆盖：{'、'.join(missing)}。\n\n"
        f"摘要原文：\n{abstract[:1200]}\n"
    )
    state["llm_calls"] = state.get("llm_calls", 0) + 1
    try:
        from core import call_llm
        out = call_llm(prompt, max_tokens=LLM_MAX_TOKENS, retry=2)
    except Exception as e:
        out = ""
        urs.append(_un("abstract", "摘要缺" + "/".join(missing), f"LLM 调用异常: {type(e).__name__}"))
    out = (out or "").strip()
    if len(out) < 20:
        if not urs:
            urs.append(_un("abstract", "摘要缺" + "/".join(missing),
                           "LLM 未返回可用补写内容（空/过短），无法自动修复"))
        return txt, acts, urs

    new_txt = _merge_abstract(txt, out)
    va2 = ledger.validate_abstract(new_txt, ptype)
    if not va2.get("ok"):
        # 段后对账不过就丢弃，绝不把 LLM 噪声写进正文
        urs.append(_un("abstract", "摘要缺" + "/".join(missing),
                       f"LLM 补写后仍缺 {'、'.join(va2.get('missing') or [])}，段后对账未通过，已丢弃"))
        return txt, acts, urs
    acts.append(_act("abstract", "摘要定向补写", "/".join(missing), "已补写并通过对账"))
    return new_txt, acts, urs


# ============================================================
# 结果整理
# ============================================================
def _finalize_unrepairable(final, unrep, reasons):
    """把"最终仍存在的问题"全部记进 unrepairable（带原因），不遗漏不重复。"""
    seen = {u.get("detail") for u in unrep}
    ordered = sorted(final, key=lambda p: 0 if p.get("level") == "hard" else 1)
    for p in ordered:
        detail = p.get("detail") or ""
        if detail in seen:
            continue
        seen.add(detail)
        reason = reasons.get(detail) or (
            "无自动修复手段（需重新生成或人工修订）" if p.get("level") == "hard"
            else "无确定性修复手段，已保留原样")
        unrep.append(_un(p.get("kind") or "docx", detail, reason))
    return unrep


# ============================================================
# 文本层小工具
# ============================================================
def _els_and_registry(txt):
    from figure_registry import build_registry
    els = _extract_els(txt)
    return els, build_registry(txt, els)


def _extract_els(txt):
    from core import tolerant_extract_charts, tolerant_extract_tables, tolerant_extract_drawings
    els = ([(c["start_pos"], c["end_pos"], "chart", c) for c in tolerant_extract_charts(txt)]
           + [(t["start_pos"], t["end_pos"], "table", t) for t in tolerant_extract_tables(txt)]
           + [(d["start_pos"], d["end_pos"], "drawing", d) for d in tolerant_extract_drawings(txt)])
    els.sort(key=lambda x: x[0])
    return els


# 章标题严格判定：复用 figure_registry 的规则（样式之外的文本判定：短、无句内标点、
# 引述动词不算），避免把"第4章分析表明……"当成新章边界。
def _self_ref_spans(txt):
    from figure_registry import _chapter_heads
    heads = _chapter_heads(txt) or []
    if not heads:
        return [], heads
    head_pos = {p for p, _c in heads}
    spans = []
    for m in re.finditer(r"第\s*(\d{1,2})\s*章", txt):
        if m.start() in head_pos:
            continue  # 章标题本身
        cur = None
        for hp, cn in heads:
            if hp < m.start():
                cur = cn
            else:
                break
        if cur is None or cur != int(m.group(1)):
            continue  # 跨章引用，不改
        ctx = txt[max(0, m.start() - 12):m.end() + 12]
        if re.search(r"如第\s*\d+\s*章|参见第\s*\d+\s*章|详见第\s*\d+\s*章|根据第\s*\d+\s*章", ctx):
            continue
        spans.append((m.start(), m.end()))
    return spans, heads


_REF_LINE = re.compile(r"^\s*\[\s*(\d+)\s*\]\s*(\S.*)$")


def _ref_entries(txt):
    """参考文献条目 {序号: 条目正文}；没有参考文献区就返回空。"""
    start = _ref_section_start(txt)
    if start >= len(txt or ""):
        return {}
    out = {}
    for line in (txt or "")[start:].splitlines():
        if re.match(r"^\s*(致谢|谢辞|附录|攻读)", line):
            break
        mm = _REF_LINE.match(line)
        if mm:
            out[int(mm.group(1))] = mm.group(2).strip()
    return out


def _ref_section_start(txt):
    """参考文献区的起点：取正文起点之后的**最后一个**"参考文献"标题行。

    为什么不是第一个：目录里也有一行"参考文献"，取第一个会把整篇正文误判成
    参考文献区（实测 996b 的目录把它钉在第 751 字符，引用对账直接变成空跑）。
    """
    txt = txt or ""
    hits = [m.start() for m in re.finditer(r"^\s*参考文献\s*$", txt, re.M)]
    if not hits:
        return len(txt)
    body = _body_start(txt)
    late = [p for p in hits if p > body]
    return late[-1] if late else len(txt)


# 只滤"出版信息"类噪声；"研究/项目"这类词常出现在真实标题里，滤掉会让整条文献
# 失去可检索词（实测 15 条文献有 12 条因此匹配不上任何正文段落）。
_STOP_TOKENS = ("出版社", "大学学报", "大学", "学院", "年第", "期", "版社",
                "有限公司", "课题")


def _body_and_entries(txt):
    """(正文, {序号: 文献条目})——引用对账只在参考文献区之前的正文里做。"""
    cut = _ref_section_start(txt)
    return (txt or "")[:cut], _ref_entries(txt)


def _ref_probe_tokens(entry):
    """从文献条目里抽可检索的 4 字窗口（作者名之后、[J] 之前的部分）。

    只保留满 4 字的窗口：切片尾巴上的 2 字片段（"研究""分析"）几乎每段正文都有，
    拿它当命中依据等于给随机段落挂引用。
    """
    head = re.split(r"[\[（(]", entry or "")[0]
    head = re.sub(r"^[^，。．.\s]{1,10}[.．，,]\s*", "", head)  # 去作者
    toks = []
    for t in re.findall(r"[\u4e00-\u9fff]{4,}", head):
        if any(s in t for s in _STOP_TOKENS):
            continue
        toks += [t[i:i + 4] for i in range(0, len(t) - 3, 2) if len(t[i:i + 4]) == 4]
    return list(dict.fromkeys(toks))[:12]


def _body_start(txt):
    """正文起点：最后一个"第1章"标题。

    为什么不是第一个：目录里也会列出"第1章 引言"，取第一个会把整个目录当成正文
    （标题短会被下游过滤掉，但文献标注的落点判断会失准）。没有第1章就退到
    第一个严格章标题，再退到"关键词"行末。
    """
    from figure_registry import _chapter_heads
    heads = _chapter_heads(txt) or []
    if heads:
        first = [p for p, c in heads if c == 1]
        return first[-1] if first else heads[0][0]
    m = re.search(r"^\s*关键词.*$", txt or "", re.M)
    return m.end() if m else 0


def _last_period_outside_tags(seg):
    """段落里最后一个"不在标签内部"的句号位置（插标注绝不能插进 <table .../>）。"""
    depth, last = 0, -1
    for i, ch in enumerate(seg):
        if ch == "<":
            depth += 1
        elif ch == ">":
            depth = max(0, depth - 1)
        elif ch == "。" and depth == 0:
            last = i
    return last


def _best_paragraph(body, tokens, min_len=40, avoid=None):
    """在正文里找与文献标题词重叠最多的段落（返回 (span, key)）；命中不了返回 (None, None)。"""
    if not body or not tokens:
        return None, None
    avoid = avoid or set()
    best, best_score, best_key = None, 0, None
    starts = [0] + [m.end() for m in re.finditer(r"\n", body)]
    bounds = list(zip(starts, starts[1:] + [len(body)]))
    for s, e in bounds:
        seg = body[s:e]
        if len(seg.strip()) < min_len:
            continue
        if "<" in seg or "[FIGURES]" in seg or "[/FIGURES]" in seg:
            continue  # 图表标签块不是论述句
        if re.search(r"\[\s*\d+\s*\]", seg):
            continue  # 已经有文献标注的段落不再叠加，避免一句话挂 5 个 [N]
        if re.match(r"^\s*(第\s*\d+\s*章|\d+(\.\d+)+\s|图\s*\d|表\s*\d|摘要|关键词|目录)", seg):
            continue
        key = _flat(seg)[:16]
        if key in avoid:
            continue
        score = sum(1 for t in tokens if t in seg)
        if score > best_score:
            best, best_score, best_key = (s, e), score, key
    return (best, best_key) if best_score >= 1 else (None, None)


def _drop_sentence(text, snippet):
    """按句子片段定位并删掉整句；定位不到就原样返回（宁可漏修，不可误删）。"""
    key = re.sub(r"\s+", "", (snippet or ""))[:12]
    if len(key) < 4:
        return text, False
    pat = re.compile(r"\s*".join(map(re.escape, key)))
    m = pat.search(text)
    if not m:
        return text, False
    start = m.start()
    prev = max(text.rfind(ch, 0, start) for ch in "。！？；\n")
    start = prev + 1
    m2 = re.compile(r"[。！？；\n]").search(text, m.end())
    end = m2.end() if m2 else len(text)
    if end - start > 400:  # 跨了整段，说明片段定位不可靠
        return text, False
    return text[:start] + text[end:], True


def _abstract_body(txt):
    m = re.search(r"摘\s*要\s*\n(.*?)(?:\n\s*关键词|\n\s*目\s*录)", txt or "", re.S)
    if m:
        return m.group(1).strip()
    m = re.search(r"摘\s*要\s*\n(.{80,1500})", txt or "", re.S)
    return m.group(1).strip() if m else ""


def _merge_abstract(txt, addition):
    """把补写段落插到"关键词"之前（没有关键词行就插到摘要段末尾）。"""
    lines = txt.splitlines()
    for i, line in enumerate(lines):
        if re.match(r"^\s*关键词", line):
            return "\n".join(lines[:i] + [addition.strip()] + lines[i:])
    for i, line in enumerate(lines):
        if re.match(r"^\s*(目\s*录|第\s*\d+\s*章)", line):
            return "\n".join(lines[:i] + [addition.strip(), ""] + lines[i:])
    return txt.rstrip() + "\n" + addition.strip() + "\n"


def _match_table(tables, title):
    if not title:
        return None
    for el in tables:
        if (el.get("title") or "").strip() == title:
            return el
    for el in tables:
        t = (el.get("title") or "").strip()
        if t and (t in title or title in t):
            return el
    return None


_ATTR_RE = r'(\b{name}\s*=\s*)(["\u201c\u201d\'])(.*?)\2'


def _set_attr(tag, name, value):
    pat = re.compile(_ATTR_RE.format(name=re.escape(name)), re.S)
    if pat.search(tag):
        return pat.sub(lambda m: f'{m.group(1)}"{value}"', tag, count=1)
    # 属性不存在：补在标签收尾之前
    m = re.search(r"(/?>)\s*$", tag, re.S)
    if not m:
        return None
    return tag[:m.start()] + f' {name}="{value}"' + tag[m.start():]


def _clean_cell(v):
    """单元格写回属性值：去掉会破坏分隔符/引号的字符。"""
    s = str(v or "").strip()
    return re.sub(r'["“”\';；|｜\n\r]', "，", s)


def _rewrite_table_tag(tag, rows):
    if not rows or len(rows[0]) < 2:
        return None
    rows_str = ";".join(_clean_cell(r[0]) for r in rows)
    data_str = ";".join(_clean_cell(c) for r in rows for c in r[1:])
    if not rows_str or not data_str:
        return None
    out = _set_attr(tag, "rows", rows_str)
    if out is None:
        return None
    return _set_attr(out, "data", data_str)


# ============================================================
# 杂项
# ============================================================
def _dedup_problems(probs):
    """同一件事只留一条：docx 审计与文本层检查会重复报同一个缺陷。

    去重键是 detail（"缺摘要"两边措辞一致）；重复时保留 hard 级别，
    否则一个真实阻断项可能被文本层的 warn 版本抵消。
    """
    out, idx = [], {}
    for p in probs or []:
        key = p.get("detail")
        if key in idx:
            if p.get("level") == "hard":
                out[idx[key]]["level"] = "hard"
            continue
        idx[key] = len(out)
        out.append(dict(p))
    return out


def _dedup(items):
    """按 (kind, detail) 去重：同一件没修好的事不该在多轮里重复记账。"""
    out, seen = [], set()
    for it in items or []:
        key = (it.get("kind"), it.get("detail"))
        if key in seen:
            continue
        seen.add(key)
        out.append(it)
    return out


def _p(kind, detail, level="warn"):
    return {"kind": kind, "detail": detail, "level": level}


def _act(kind, detail, before, after):
    return {"kind": kind, "detail": detail, "before": before, "after": after}


def _un(kind, detail, reason):
    return {"kind": kind, "detail": detail, "reason": reason}


def _fmt_nums(nums):
    return "、".join(f"[{n}]" for n in nums)


def _flat(text):
    return re.sub(r"\s+", " ", text or "").strip()


def _emit(update, msg, pct):
    """进度回调必须容错：webapp 的 update 会写数据库，一次抖动不该杀死闸门。"""
    if not update:
        return
    try:
        update(str(msg), max(1, min(99, int(pct))))
    except Exception:
        pass


def _out_of_time(deadline):
    return deadline is not None and time.monotonic() > deadline


def _work_txt_path(docx_path):
    """修复产物落在 docx 旁，绝不覆盖调用方给的原始 txt（现场必须留证）。"""
    stem = os.path.splitext(str(docx_path))[0]
    return stem + ".repaired.txt"


def _read_text(path):
    try:
        with open(path, encoding="utf-8") as f:
            return f.read()
    except FileNotFoundError:
        return ""


def _write_text(path, txt):
    try:
        d = os.path.dirname(os.path.abspath(path))
        if d:
            os.makedirs(d, exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            f.write(txt or "")
    except OSError:
        pass