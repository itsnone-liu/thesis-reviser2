# -*- coding: utf-8 -*-
"""图表编号 registry — 正文引用与标签编号的统一对账/重编号。

解决的问题(2026-09-08实锤): 正文引用"图5-1/表5-1"(章节式), 但标签用
id="1".."12" 顺序编号、title 不含编号 → 渲染出来的图注是"表1/图1",
正文引用全部悬空。两套编号体系没有对账方, 谁也不知道谁错。

契约:
  scheme = "chapter"     正文存在章节式引用(图C-N) → 渲染编号按"所在章+章内序号"
  scheme = "sequential"  正文只有简单式(图N)或无引用 → 维持全篇顺序编号

build_registry(text, els) → dict:
  {
    "scheme": "chapter" | "sequential",
    "labels": {start_pos: "5-1"},        # 每个标签的规范编号(供渲染端图注前缀)
    "kind_by_pos": {start_pos: "chart|table|drawing"},
    "body_refs": {"图": [(5,1),...], "表": [...]},
    "unbound_refs": ["图5-1", ...],      # 引用了但任何章都没有对应标签
    "tag_labels": {"图": ["5-1", ...]},  # 实际分配出的编号
    "heads": [(pos, 章号), ...],         # 章边界(已滤掉散文里的假章头)
  }
纯函数, 只读文本; 渲染端负责消费 labels, 审计端消费 unbound_refs。

引用归一的三层(按顺序, 后者兜底前者):
  ① apply_placeholders  {FIG:fig-2}/{TAB:tbl-3} → 图3-1/表4-2(确定性, 优先)
  ② fix_unbound_refs    章节式悬空引用 + 简单式自由编号 → 该章同类真实编号
  ③ verify_references / check_reference_quality  双向零差集与引用质量自检
"""
import re

_CH_HEAD_RAW = re.compile(r"^第\s*(\d{1,2})\s*章([^\n]*)", re.M)
# 章号后这段若出现句内标点, 说明接的是散文("第4章分析表明，……")而不是章节标题
_SENT_PUNCT = "，,。.；;：:！!？?"
# 引述动词: 正文回指某章("第4章指出…")不是新的章边界
_REPORT_VERBS = ("表明", "指出", "认为", "建议", "提出", "强调", "显示", "说明",
                 "分析认为", "阐述", "论述", "介绍")
_HEAD_TAIL_MAX = 24   # 只看章号后 24 字即可判定标题/散文
_TAG = re.compile(r"<(?:drawing|chart|table|graphic)\b[^>]*/?>", re.S)
_REF_CH = re.compile(r"([图表])\s?(\d{1,2})[-–](\d{1,3})")
_REF_SIMPLE = re.compile(r"([图表])\s?(\d{1,2})(?![\d\-–])")
_PLACEHOLDER = re.compile(r"\{\s*(FIG|TAB)\s*:\s*([A-Za-z0-9_\-]+)\s*\}")


def _body_only(text: str) -> str:
    """剥掉标签内部属性后做引用统计: title里的'图5-1'不是正文引用。"""
    return _TAG.sub(" ", text)


def _mask_tags(text: str) -> str:
    """把标签替换成等长空白: 引用改写/校验只作用于正文, 不碰 title/data 属性。

    等长替换是为了让所有匹配位置可直接回写原文(否则位置全部错位)。
    """
    return _TAG.sub(lambda m: re.sub(r"[^\n]", " ", m.group(0)), text or "")


def _is_chapter_heading(rest: str) -> bool:
    """判断"第N章"后面这段是不是章节标题, 而不是散文里对某章的回指。

    实锤(996b 样本): 正文行首出现"第4章分析表明，旭升建筑公司…", 旧正则
    (re.M 的 ^第N章)把它当第4章边界, 第5章的图表被错编成 4-4/4-5/4-6(跨章倒挂)。
    判据: 章号后要么紧跟空白, 要么整行就是短标题(如"第2章建筑设计");
    标题片段不得含句内标点, 也不得含"表明/指出/认为…"这类引述动词。
    """
    if rest is None:
        return False
    tail = rest.strip()
    if not tail:
        return True                      # 独占一行的"第3章"也算章边界
    if rest[:1] not in (" ", "\t", "\u3000"):
        # 章号后无空白: 只有"整行就是短标题"才认, 长行必是散文
        if len(tail) > 20:
            return False
    seg = rest[:_HEAD_TAIL_MAX]
    if any(p in seg for p in _SENT_PUNCT):
        return False
    if any(v in seg for v in _REPORT_VERBS):
        return False
    if tail[:1] in "、，。；：,.;:":
        return False
    return True


def _chapter_heads(text: str):
    """全篇章边界 [(start_pos, 章号)], 只保留真正的章节标题行。"""
    return [(m.start(), int(m.group(1)))
            for m in _CH_HEAD_RAW.finditer(text or "")
            if _is_chapter_heading(m.group(2))]


def build_registry(text: str, els) -> dict:
    """els: [(start_pos, end_pos, kind, payload)] — tolerant_extract_* 的产物。"""
    body = _body_only(text)
    refs_ch = [(m.group(1), int(m.group(2)), int(m.group(3)))
               for m in _REF_CH.finditer(body)]
    # 章节边界: 每个位置 → 最近的前置章号(散文里的"第4章…"已被 _is_chapter_heading 滤掉)
    heads = _chapter_heads(text)

    # 2026-11-27: 只要文档有"第N章"结构就用章节式编号——正文即使一处图表引用都没写,
    # 也不能退回顺序编号(否则图注写成"图1"、正文/自报却按"图3-1"指称, 全数悬空)。
    # 202612批次: FIGURE_SCHEME=chapter 允许强制章节式(与学院模板 图3-1/表3-1 一致)。
    import os as _os
    _force = _os.getenv("FIGURE_SCHEME", "").strip().lower() == "chapter"
    scheme = "chapter" if (refs_ch or heads or _force) else "sequential"

    def chapter_of(pos: int) -> int:
        ch = 0
        for hp, cn in heads:
            if hp < pos:
                ch = cn
            else:
                break
        return ch

    labels, kind_by_pos = {}, {}
    counters = {}  # (kind_base, chapter) → k
    tag_labels = {"图": [], "表": []}
    for s, _e, kind, _payload in els:
        base = "表" if kind == "table" else "图"
        ch = chapter_of(s)
        if scheme == "chapter" and ch >= 1:
            k = counters.get((base, ch), 0) + 1
            counters[(base, ch)] = k
            lab = f"{ch}-{k}"
        else:
            k = counters.get((base, 0), 0) + 1
            counters[(base, 0)] = k
            lab = str(k)
        labels[s] = lab
        kind_by_pos[s] = kind
        tag_labels[base].append(lab)

    # 未绑定引用: 章节式引用 (C,N) 在分配出的编号中找不到
    unbound = []
    for kind, c, n in refs_ch:
        if f"{c}-{n}" not in tag_labels.get(kind, []):
            unbound.append(f"{kind}{c}-{n}")

    return {
        "scheme": scheme,
        "labels": labels,
        "kind_by_pos": kind_by_pos,
        "body_refs": {"图": sorted({(c, n) for k, c, n in refs_ch if k == "图"}),
                      "表": sorted({(c, n) for k, c, n in refs_ch if k == "表"})},
        "unbound_refs": sorted(set(unbound)),
        "tag_labels": tag_labels,
        # 章边界随 registry 一起返回: 简单式引用(图2/表11)改写要知道"引用写在哪一章",
        # 调用端(regress/T4)只拿到 reg 也必须能算出章号。
        "heads": heads,
    }


def registry_summary(reg: dict) -> str:
    if not reg:
        return ""
    return (f"编号方案={reg['scheme']} 图{len(reg['tag_labels']['图'])}"
            f"/表{len(reg['tag_labels']['表'])}"
            + (f" 未绑定{len(reg['unbound_refs'])}" if reg["unbound_refs"] else ""))


def ensure_refs(text: str, els, reg: dict):
    """【已弃用】不再向正文注入"相关数据如图X所示。"这类零信息量套话。

    旧行为: 给每个没被正文引用的图表在标签前插一句占位引用(实测一篇注入 15 句),
    审计是过了, 但正文多出 15 句废话。现在改为: prompts 的引用协议要求"在有分析
    结论的句子里引用", 质量由 check_reference_quality 检查、T4 修复轮补写。
    保留空实现是因为 regress.py 等既有调用点还在调它(硬纪律: 不删现有调用点)。
    返回 (原文本, []) —— 与旧签名一致, 调用方无需改动。
    """
    return text, []


def _ref_pools(reg: dict):
    """{('图'|'表', 章号字符串): [该章同类编号...]}, 以及每类有图表的章号集合。"""
    by_ch, chs_by_kind = {}, {}
    for kind in ("图", "表"):
        for lab in (reg.get("tag_labels") or {}).get(kind, []):
            lab = str(lab)
            ch = lab.split("-")[0]
            by_ch.setdefault((kind, ch), []).append(lab)
            if "-" in lab:
                chs_by_kind.setdefault(kind, set()).add(int(ch))
    return by_ch, chs_by_kind


def _nearest_pool(by_ch, chs_by_kind, kind, chapter):
    """本章没有该类图表时, 挂到有该类图表的最邻近章(沿用旧逻辑)。"""
    pool = by_ch.get((kind, str(chapter)))
    if pool:
        return pool
    chs = sorted(chs_by_kind.get(kind, ()))
    if not chs:
        return []
    near = min(chs, key=lambda x: abs(x - int(chapter)))
    return by_ch.get((kind, str(near))) or []


def fix_unbound_refs(text: str, reg: dict):
    """把悬空/自由式正文引用改写成"引用所在章"里真实存在的同类图表编号。

    两类引用都要处理:
      ① 章节式 图5-3 —— 本章只有 5-1/5-2 时改成 5-2(原有行为);
      ② 简单式 图2/表11 —— 按引用所在章映射到该章同类编号。同一章内同一数字只
         映射一次(表1出现两次仍指向同一个表), 不同数字按正文出现顺序与本章同类
         编号顺序一一对应, 避免 3 处引用全绑到最后一个图表上。
    为什么启用 ②: _REF_SIMPLE 一直是死代码, LLM 写的"由表11可见"渲染编号却是
    "表4-1", 审计必然报"表引用失配"。
    返回 (新文本, 改写列表["表11->表4-1", ...])。
    """
    if not reg or reg.get("scheme") != "chapter":
        return text, []
    if not (reg.get("tag_labels") or {}).get("图") \
            and not (reg.get("tag_labels") or {}).get("表"):
        return text, []
    by_ch, chs_by_kind = _ref_pools(reg)
    labels = {k: [str(x) for x in v] for k, v in (reg.get("tag_labels") or {}).items()}
    heads = reg.get("heads") or _chapter_heads(text)
    masked = _mask_tags(text)

    def chapter_of(pos: int) -> int:
        ch = 0
        for hp, cn in heads:
            if hp < pos:
                ch = cn
            else:
                break
        return ch

    edits, fixed = [], []      # (start, end, 新引用), 说明
    ch_spans = [(m.start(), m.end(), m.group(1), int(m.group(2)), int(m.group(3)))
                for m in _REF_CH.finditer(masked)]

    # ① 章节式悬空引用: 定位替换(不再 str.replace —— 旧写法会把"表1"替换进"表11")
    for s, e, kind, c, n in ch_spans:
        lab = f"{c}-{n}"
        if lab in labels.get(kind, []):
            continue
        pool = _nearest_pool(by_ch, chs_by_kind, kind, c)
        if not pool:
            continue
        target = pool[-1]
        edits.append((s, e, f"{kind}{target}"))
        fixed.append(f"{kind}{lab}->{kind}{target}")

    # ② 简单式引用: 只在正文里扫(标签属性已 mask), 且跳过章节式引用占用的位置
    occupied = [(s, e) for s, e, _k, _c, _n in ch_spans]
    simple = []
    for m in _REF_SIMPLE.finditer(masked):
        if any(a <= m.start() < b for a, b in occupied):
            continue
        simple.append((m.start(), m.end(), m.group(1), int(m.group(2))))

    num_map, used = {}, {}
    for s, _e, kind, n in simple:
        ch = chapter_of(s)
        key = (kind, ch, n)
        if key in num_map:
            continue
        pool = _nearest_pool(by_ch, chs_by_kind, kind, ch)
        if not pool:
            continue
        idx = used.get((kind, ch), 0)
        target = pool[min(idx, len(pool) - 1)]
        used[(kind, ch)] = idx + 1
        num_map[key] = target

    for s, e, kind, n in simple:
        target = num_map.get((kind, chapter_of(s), n))
        if not target:
            continue
        edits.append((s, e, f"{kind}{target}"))
        fixed.append(f"{kind}{n}->{kind}{target}")

    if not edits:
        return text, []
    new = text
    # 从后往前改, 前面匹配位置才不会因长度变化而错位
    for s, e, rep in sorted(edits, key=lambda x: -x[0]):
        new = new[:s] + rep + new[e:]
    return new, list(dict.fromkeys(fixed))   # 同一处引用出现多次只报一次


def build_placeholder_keys(els) -> dict:
    """占位符 key 规则: 图表在全文中的出现顺序即 key(fig-1/tbl-1…, 图表分别计数)。

    为什么用"全文顺序"而不是章节: LLM 根本不知道最终章号(渲染端才知道),
    但它清楚自己这一章第几个图是第几个标签, 全局顺序号是唯一两端都能算出的量。
    """
    keys, counters = {}, {"FIG": 0, "TAB": 0}
    prefix = {"FIG": "fig", "TAB": "tbl"}
    for s, _e, kind, _payload in els or []:
        k = "TAB" if kind == "table" else "FIG"
        counters[k] += 1
        keys[s] = f"{prefix[k]}-{counters[k]}"
    return keys


def apply_placeholders(text: str, els, reg: dict):
    """把正文里的 {FIG:fig-2}/{TAB:tbl-3} 按 registry 最终编号替换成 图3-1/表4-2。

    为什么: ledger.py 早就要求 LLM 写占位符, 但全代码库没有实现, LLM 只能自由编
    号, 于是"由表11可见"这种悬空引用反复出现。占位符在渲染前一次性确定性归一,
    编号不再依赖 LLM 的算术。
    返回 (新文本, {"replaced": n, "residual": [无法解析的记号], "sample": [...]})。
    residual 非空表示 LLM 写了非法 key, 由调用端整篇回退到自由编号改写路径。
    """
    stats = {"replaced": 0, "residual": [], "sample": []}
    if not text:
        return text, stats
    masked = _mask_tags(text)
    if not _PLACEHOLDER.search(masked):
        # 标签属性里残留的占位符也算残留(渲染出来是字面量), 交给调用端回退
        stats["residual"] = list(dict.fromkeys(
            m.group(0) for m in _PLACEHOLDER.finditer(text)))
        return text, stats
    if not els or not reg:
        stats["residual"] = list(dict.fromkeys(
            m.group(0) for m in _PLACEHOLDER.finditer(masked)))
        return text, stats

    keys = build_placeholder_keys(els)
    kind_of, lab_of = {}, {}
    for s, _e, kind, _p in els:
        key = keys.get(s)
        if not key:
            continue
        kind_of[key] = "表" if kind == "table" else "图"
        lab_of[key] = str((reg.get("labels") or {}).get(s, ""))

    out, last, n = [], 0, 0
    for m in _PLACEHOLDER.finditer(masked):
        tok = text[m.start():m.end()]
        key = m.group(2)
        lab = lab_of.get(key)
        if not lab or lab in ("", "None"):
            stats["residual"].append(tok)
            continue
        out.append(text[last:m.start()])
        rep = f"{kind_of[key]}{lab}"
        # LLM 常写成"如图{FIG:fig-1}所示": 占位符本身自带"图/表"字样,
        # 前面已经写了就只补编号, 避免渲染出"图图3-1"。
        if m.start() > 0 and text[m.start() - 1] == kind_of[key]:
            rep = lab
        out.append(rep)
        last = m.end()
        n += 1
        if len(stats["sample"]) < 6:
            stats["sample"].append(f"{tok}->{rep}")
    stats["residual"] = list(dict.fromkeys(stats["residual"]))
    if not n:
        return text, stats
    out.append(text[last:])
    stats["replaced"] = n
    new_text = "".join(out)
    # 正文里不得残留占位符; 标签属性里的残留也一并记账, 由调用端决定回退
    stats["residual"] += [m.group(0) for m in _PLACEHOLDER.finditer(new_text)]
    stats["residual"] = list(dict.fromkeys(stats["residual"]))
    return new_text, stats


def strip_residual_placeholders(text: str) -> str:
    """无法解析的占位符 → 可读编号退化(图1/表1), 不再清成空串。

    为什么改(2026-12-14 法学实锤): 直接清成空串会把"如{FIG:fig-1}所示"变成"如所示"——
    一个语义断裂的病句(docx 里实测 2 处)。退化成"图1/表1"既不产生断句, 又让审计的
    引用对账能看见它(悬空引用会被报出来), 不会静默消失; 保留字面量 {FIG:fig-1} 则
    审计完全不认, 会把"图根本不存在"的论文判成 ✅(空过)。
    """
    def _repl(m):
        kind = "图" if (m.group(1) or "").upper() == "FIG" else "表"
        num = re.search(r"(\d{1,3})", m.group(2) or "")
        return f"{kind}{num.group(1) if num else 1}"

    return _PLACEHOLDER.sub(_repl, text or "")


def _iter_refs(text: str, masked=None):
    """正文里的全部图表引用 [(start, end, 引用文本)], 章节式优先, 不重复计数。

    masked 可传入调用端已做好的等长掩码(如再抹掉 [FIGURES] 自报清单), 省一次全篇扫描。
    """
    if masked is None:
        masked = _mask_tags(text)
    spans, out = [], []
    for m in _REF_CH.finditer(masked):
        spans.append((m.start(), m.end()))
        out.append((m.start(), m.end(), f"{m.group(1)}{m.group(2)}-{m.group(3)}"))
    for m in _REF_SIMPLE.finditer(masked):
        if any(a <= m.start() < b for a, b in spans):
            continue
        out.append((m.start(), m.end(), f"{m.group(1)}{m.group(2)}"))
    out.sort(key=lambda x: x[0])
    return out


def verify_references(text: str, reg: dict):
    """双向零差集自检: (正文引用集合, 图注编号集合, (仅正文有, 仅图注有))。

    供回归测试断言"引用的都真有图注、图注都被引用"。简单式引用(图2/表11)按原样
    计入正文集合——它们没被改写就会出现在"仅正文有"里, 正是要暴露的失配。
    """
    refs = {r for _s, _e, r in _iter_refs(text or "")}
    caps = set()
    for s, lab in ((reg or {}).get("labels") or {}).items():
        kind = ((reg or {}).get("kind_by_pos") or {}).get(s, "chart")
        caps.add(f"{'表' if kind == 'table' else '图'}{lab}")
    return refs, caps, (refs - caps, caps - refs)


# 引用句里必须出现的分析性动词(与 prompts 里的词表同源, 只能加不能少)
_ANALYTIC_VERBS = ("显示", "表明", "反映", "说明", "对比", "趋势", "验证", "印证",
                   "可见", "看出", "呈现", "揭示", "凸显", "高于", "低于", "优于",
                   "增长", "下降", "提升", "改善", "差异", "波动", "占比",
                   # 下面这些是实测样本里常见的"有分析但没用标准动词"的写法
                   "对应", "汇总", "构成", "分布", "测算", "排序", "分组", "佐证",
                   "支撑", "吻合", "一致", "集中", "过渡", "区间")
# "相关数据如图X所示。"这类零信息量占位引用(ensure_refs 的历史产物形态)
_BOILERPLATE_REF = re.compile(r"相关数据(?:如|见)[图表]|具体结果(?:列|见)于[图表]")
_SENT_BREAK = re.compile(r"[。！？；;!?\n]")


def check_reference_quality(text: str, reg: dict):
    """挑出"没有分析内容"的图表引用句, 供 T4 修复轮重写。

    为什么需要: ensure_refs 过去会给没人引用的图表注入"相关数据如图X所示。",
    审计能过但正文是废话。源头不再注入之后, 还得兜住 LLM 自己写的同类句子。
    判定不合格: 引用句不含分析性动词 / 引用句去掉引用记号后中文不足 8 字 /
    命中占位套话模板。
    reg 只用于接口对称(与 verify_references 同一套入参), 当前判定不需要编号表。
    返回 [{"ref": "图3-1", "sentence": "...", "reason": "..."}]。
    """
    text = text or ""
    # 自报图表清单([FIGURES]…[/FIGURES])里是图注不是引用, 先抹掉再扫(等长, 位置不变)
    masked = re.sub(r"\[FIGURES\].*?(?:\[/FIGURES\]|$)",
                    lambda m: re.sub(r"[^\n]", " ", m.group(0)), _mask_tags(text), flags=re.S)
    all_refs = _iter_refs(text, masked)  # 只算一次, 句子多时避免 O(n²) 重复扫描
    starts = [0] + [m.end() for m in _SENT_BREAK.finditer(masked)]
    bounds = list(zip(starts, starts[1:] + [len(masked)]))
    bad = []
    for a, b in bounds:
        seg = masked[a:b]
        hits = [(s, e, r) for s, e, r in all_refs if a <= s < b]
        if not hits:
            continue
        sent = text[a:b].strip()
        if not sent:
            continue
        # 句子以引用开头且引用后紧跟空白 → 这是图注行("图3-1 标题"), 不是正文引用
        lead = len(seg) - len(seg.lstrip())
        s0, e0, _r0 = hits[0]
        if s0 == a + lead and seg[e0 - a:e0 - a + 1] in (" ", "\t", "\u3000"):
            continue
        reason = ""
        if _BOILERPLATE_REF.search(seg):
            reason = "占位式引用"
        elif not any(v in seg for v in _ANALYTIC_VERBS):
            reason = "无分析性动词"
        else:
            # 去掉引用记号本身后还剩多少中文: 太少说明这句只是"如图X所示"
            bare = re.sub(r"[图表]\s?\d{1,2}(?:[-–]\d{1,3})?", "", seg)
            if len(re.findall(r"[\u4e00-\u9fff]", bare)) < 8:
                reason = "分析内容过短"
        if reason:
            bad.append({"ref": hits[0][2], "sentence": sent[:120], "reason": reason})
    return bad
