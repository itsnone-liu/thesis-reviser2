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
  }
纯函数, 只读文本; 渲染端负责消费 labels, 审计端消费 unbound_refs。
"""
import re

_CH_HEAD = re.compile(r"^第\s*(\d{1,2})\s*章", re.M)
_TAG = re.compile(r"<(?:drawing|chart|table|graphic)\b[^>]*/?>", re.S)
_REF_CH = re.compile(r"([图表])\s?(\d{1,2})[-–](\d{1,3})")
_REF_SIMPLE = re.compile(r"([图表])\s?(\d{1,2})(?![\d\-–])")


def _body_only(text: str) -> str:
    """剥掉标签内部属性后做引用统计: title里的'图5-1'不是正文引用。"""
    return _TAG.sub(" ", text)


def build_registry(text: str, els) -> dict:
    """els: [(start_pos, end_pos, kind, payload)] — tolerant_extract_* 的产物。"""
    body = _body_only(text)
    refs_ch = [(m.group(1), int(m.group(2)), int(m.group(3)))
               for m in _REF_CH.finditer(body)]
    # 章节边界: 每个位置 → 最近的前置章号
    heads = [(m.start(), int(m.group(1))) for m in _CH_HEAD.finditer(text)]

    # 2026-11-27: 只要文档有"第N章"结构就用章节式编号——正文即使一处图表引用都没写,
    # 也不能退回顺序编号(否则图注写成"图1"、正文/自报却按"图3-1"指称, 全数悬空)。
    scheme = "chapter" if (refs_ch or heads) else "sequential"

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
    }


def registry_summary(reg: dict) -> str:
    if not reg:
        return ""
    return (f"编号方案={reg['scheme']} 图{len(reg['tag_labels']['图'])}"
            f"/表{len(reg['tag_labels']['表'])}"
            + (f" 未绑定{len(reg['unbound_refs'])}" if reg["unbound_refs"] else ""))


def ensure_refs(text: str, els, reg: dict):
    """为没有任何正文引用的图表标签补一句引用(插在标签前)。

    只在章节式编号(scheme=chapter)下工作——顺序式编号由渲染端按出现顺序给号,
    正文无法预先引用。返回 (new_text, 被补齐的标签列表)。
    """
    if not reg or reg.get("scheme") != "chapter":
        return text, []
    refs = {
        "图": {(int(c), int(n)) for c, n in reg.get("body_refs", {}).get("图", [])},
        "表": {(int(c), int(n)) for c, n in reg.get("body_refs", {}).get("表", [])},
    }
    inserts = []
    for s, _e, kind, _payload in els:
        base = "表" if kind == "table" else "图"
        lab = reg["labels"].get(s)
        if not lab or "-" not in str(lab):
            continue
        c, n = str(lab).split("-")
        if (int(c), int(n)) in refs[base]:
            continue
        sentence = (f"相关数据如图{lab}所示。" if base == "图" else f"具体结果列于表{lab}。")
        inserts.append((s, sentence, f"{base}{lab}"))
    if not inserts:
        return text, []
    new = text
    for pos, sentence, _lab in sorted(inserts, key=lambda x: -x[0]):
        new = new[:pos] + sentence + new[pos:]
    return new, [lab for _, _, lab in inserts]


def fix_unbound_refs(text: str, reg: dict):
    """把引用了不存在编号的正文引用，改写为该章同类图表的真实编号。

    例: 第5章只有 5-1/5-2 两个图, 正文写"如图5-3所示" → 改为"如图5-2所示"。
    返回 (新文本, 改写列表)。
    """
    if not reg or reg.get("scheme") != "chapter":
        return text, []
    tag_labels = reg.get("tag_labels") or {}
    body_refs = reg.get("body_refs") or {}
    fixed = []
    for kind in ("图", "表"):
        labels = [str(x) for x in tag_labels.get(kind, [])]
        by_ch = {}
        for lab in labels:
            ch = lab.split("-")[0]
            by_ch.setdefault(ch, []).append(lab)
        for c, n in body_refs.get(kind, []):
            lab = f"{c}-{n}"
            if lab in labels:
                continue
            pool = by_ch.get(str(c))
            if not pool:
                # 本章没有该类图表: 挂到有图表的最邻近章
                chs = sorted(int(x) for x in by_ch) or []
                if not chs:
                    continue
                near = min(chs, key=lambda x: abs(x - int(c)))
                pool = by_ch[str(near)]
            target = pool[-1]
            text = text.replace(f"{kind}{lab}", f"{kind}{target}")
            fixed.append(f"{kind}{lab}->{kind}{target}")
    return text, fixed
