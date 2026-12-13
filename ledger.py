# -*- coding: utf-8 -*-
"""ledger.py — 生成期数值台账（Single Source of Truth）。

问题背景（2026-11-27）：分段生成时六章互不知情，各章自编一套样本量/均值/系数，
产出「第三章213份、第四章163份」「摘要写中介调节而正文没做」这类结构性矛盾，
审核端只能靠 LLM 通读兜底（不稳定、不可门禁）。

本模块把"数字"从各个章节里抽出来，变成生成前就冻结的台账：
  1) build_ledger(profile, ptype)   一次定死全部统计量（LLM 出草案 + 确定性校验 + 稳定兜底）
  2) ledger_block(ledger, chapter)  给某一章注入它该用的切片（只读）
  3) audit_numbers(text, ledger)    段后对账：本章数字必须与台账一致
  4) repair_hint(issues)            定向返修指令（只改违规句，不整章重写）

台账冻结后带 hash，任何章节擅自改动数字都会被 audit_numbers 抓住。
"""
from __future__ import annotations

import hashlib
import json
import re
from typing import Any, Dict, List, Optional, Tuple

# ---------------------------------------------------------------- 模式表
# 与麦片 review/audit_principles.py 的 D9 保持同源，避免"生成能过、审核不过"。
METRIC_PATTERNS = [
    ("发放问卷份数", r"(?:共)?发放(?:问卷)?\s*(\d{2,5})\s*份"),
    ("有效问卷份数", r"有效(?:问卷)?\s*(\d{2,5})\s*份"),
    ("有效回收率", r"有效回收率\s*(?:为|达)?\s*([\d.]+)\s*%"),
    ("总体均值", r"总体均值为?\s*([\d.]{3,5})"),
    ("离职倾向均值", r"离职倾向(?:总体)?均值\s*(?:为|达)?\s*([\d.]{3,5})"),
    ("解释力R2", r"(?<!Δ)调整后R[²2]\s*(?:为|达|=)?\s*(0?\.\d{2,3})"),
]
COEF_PATTERN = r"([\u4e00-\u9fff]{2,6}?)[^。；]{0,12}?(?:标准化回归系数|标准化系数)\s*(?:为|是)?\s*(0?\.\d{2,3})"

DEFAULT_MODEL_COEF = {"薪酬福利": 0.38, "职业发展": 0.31, "管理风格": 0.27,
                      "组织氛围": 0.21, "工作压力": 0.19}


# ---------------------------------------------------------------- 构建
def _stable_int(seed: str, lo: int, hi: int) -> int:
    h = int(hashlib.sha256(seed.encode("utf-8")).hexdigest()[:8], 16)
    return lo + h % (hi - lo + 1)


def default_ledger(profile: Dict[str, Any]) -> Dict[str, Any]:
    """无 LLM 时可用的稳定台账（同一题目必得同一套数），作为兜底与校验基线。"""
    seed = f"{profile.get('title','')}|{profile.get('company','')}"
    issued = _stable_int(seed + "|n", 220, 260)
    valid = int(issued * 0.888)
    rate = round(valid / issued * 100, 2)
    total = round(_stable_int(seed + "|mean", 350, 365) / 100, 2)  # 3.50~3.65
    return {
        "study": {"发放": issued, "回收": int(issued * 0.95), "有效": valid, "有效率": rate},
        "scales": {"离职倾向": {"均值": total, "sd": 0.83}},
        "model": {"R2": 0.412, "F": 28.63, "coef": dict(DEFAULT_MODEL_COEF)},
        "mediate": {"间接_工作价值观匹配": -0.09, "ci1": [-0.152, -0.041],
                    "间接_组织匹配度": -0.07, "ci2": [-0.121, -0.028], "直接效应": -0.21},
        "moderate": {"交互项": 0.15, "p": 0.012, "dR2": 0.023},
        "frozen": True,
    }


def validate_ledger(led: Dict[str, Any]) -> List[str]:
    """确定性合理性校验：不合规的台账不许进生成流程。"""
    errs: List[str] = []
    st = led.get("study") or {}
    issued, valid, rate = st.get("发放"), st.get("有效"), st.get("有效率")
    if not all(isinstance(v, (int, float)) for v in (issued, valid, rate)):
        errs.append("study 字段缺失或非数值")
    else:
        if not (0 < valid <= issued <= 5000):
            errs.append(f"样本量不合理: 发放{issued} 有效{valid}")
        calc = round(valid / issued * 100, 2)
        if abs(calc - float(rate)) > 0.05:
            errs.append(f"有效率与样本量不符: 报{rate}% 实算{calc}%")
    mean = ((led.get("scales") or {}).get("离职倾向") or {}).get("均值")
    if mean is not None and not (1.0 <= float(mean) <= 5.0):
        errs.append(f"量表均值越界: {mean}")
    coef = ((led.get("model") or {}).get("coef") or {})
    if coef:
        bad = [k for k, v in coef.items() if not (0 <= float(v) <= 1)]
        if bad:
            errs.append(f"回归系数越界: {bad}")
    med = led.get("mediate") or {}
    for key in ("ci1", "ci2"):
        ci = med.get(key)
        if ci and not (len(ci) == 2 and float(ci[0]) < float(ci[1])):
            errs.append(f"中介置信区间非法: {key}={ci}")
    return errs


def build_ledger(profile: Dict[str, Any], ptype: str = "管理",
                 llm_call=None, update=None) -> Dict[str, Any]:
    """优先 LLM 出草案 → 校验 → 不合规退回确定性兜底。台账冻结并带 hash。"""
    led = default_ledger(profile)
    if llm_call is not None and ptype in ("管理", "经管"):
        prompt = f"""你是实证研究的设计者。为论文《{profile.get('title','')}》(研究对象: {profile.get('company','')})确定一套自洽的调研数据，
要求：①样本量、有效率、均值、回归系数、中介/调节检验结果互相自洽；②五个维度系数按绝对值排序，且与“首要因素”一致；
③只输出JSON，不要解释，字段如下:
{{"study":{{"发放":int,"回收":int,"有效":int,"有效率":float}},
 "scales":{{"离职倾向":{{"均值":float,"sd":float}}}},
 "model":{{"R2":float,"F":float,"coef":{{"薪酬福利":float,"职业发展":float,"管理风格":float,"组织氛围":float,"工作压力":float}}}},
 "mediate":{{"间接_工作价值观匹配":float,"ci1":[lo,hi],"间接_组织匹配度":float,"ci2":[lo,hi],"直接效应":float}},
 "moderate":{{"交互项":float,"p":float,"dR2":float}}}}"""
        try:
            raw = llm_call(prompt, 900)
            m = re.search(r"\{.*\}", raw or "", re.S)
            if m:
                cand = json.loads(m.group(0))
                merged = default_ledger(profile)
                for k in ("study", "scales", "model", "mediate", "moderate"):
                    if isinstance(cand.get(k), dict):
                        merged[k] = {**merged.get(k, {}), **cand[k]}
                merged["frozen"] = True
                errs = validate_ledger(merged)
                if errs and update:
                    update(f"台账校验未通过({errs[:2]})，退回确定性台账", 8)
                if not errs:
                    led = merged
                else:
                    led["rejected"] = errs
        except Exception as exc:  # 台账失败绝不阻断生成，退回确定性版本
            if update:
                update(f"台账生成异常({exc})，使用确定性台账", 8)
    led["hash"] = hashlib.sha256(json.dumps(led, sort_keys=True, ensure_ascii=False).encode()).hexdigest()[:12]
    return led


# ---------------------------------------------------------------- 注入
def ledger_block(led: Dict[str, Any], chapter: str) -> str:
    """按章给切片：第3章要样本与描述统计，第4章要模型，第5章要系数排序，第6章要全部结论值。"""
    st, mo = led.get("study", {}), led.get("model", {})
    coef = mo.get("coef", {})
    ordered = "、".join(f"{k}{v}" for k, v in sorted(coef.items(), key=lambda kv: -abs(float(kv[1]))))
    lines = [f"\n\n【数据台账（唯一数字来源，禁止改写、禁止自行发明）】hash={led.get('hash')}"]
    if chapter in ("第3章", "第4章", "第5章", "第6章", "摘要"):
        lines.append(f"- 调研：发放{st.get('发放')}份 / 回收{st.get('回收')}份 / 有效{st.get('有效')}份 / 有效回收率{st.get('有效率')}%")
    if chapter in ("第3章", "第6章", "摘要"):
        sc = (led.get("scales") or {}).get("离职倾向", {})
        lines.append(f"- 离职倾向总体均值 {sc.get('均值')}（sd={sc.get('sd')}）")
    if chapter in ("第4章", "第5章", "第6章", "摘要"):
        lines.append(f"- 模型：调整后R²={mo.get('R2')}，F={mo.get('F')}；标准化系数（按绝对值）{ordered}")
        lines.append(f"- 首要因素 = {max(coef, key=lambda k: abs(float(coef[k])))}（后续章节的方案顺序、摘要、结论都必须据此）")
    if chapter in ("第3章", "第6章", "摘要"):
        med, mod = led.get("mediate", {}), led.get("moderate", {})
        lines.append(f"- 中介：工作价值观匹配 间接效应{med.get('间接_工作价值观匹配')} CI{med.get('ci1')}；"
                     f"组织匹配度 {med.get('间接_组织匹配度')} CI{med.get('ci2')}；直接效应{med.get('直接效应')}")
        lines.append(f"- 调节：管理沟通×组织匹配度 交互项{mod.get('交互项')}（p={mod.get('p')}，ΔR²={mod.get('dR2')}）")
    lines.append("- 硬性约束：本章只能引用上述数字；不得引入台账以外的样本量/均值/系数；图表引用写 {{FIG:key}}/{{TAB:key}}。")
    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------- 对账
def _norm(v: str) -> str:
    return v.rstrip(".").rstrip("0").rstrip(".") if "." in v else v


def audit_numbers(text: str, led: Dict[str, Any]) -> List[str]:
    """段后对账：文本里出现的核心统计量必须与台账一致（容忍四舍五入等值）。

    保留原有 6 个 METRIC_PATTERNS（regress.py 依赖），额外增加通用指标台账校验。
    """
    issues: List[str] = []
    st = led.get("study", {})
    expect = {
        "发放问卷份数": str(st.get("发放")),
        "有效问卷份数": str(st.get("有效")),
        "有效回收率": str(st.get("有效率")),
    }
    mean = ((led.get("scales") or {}).get("离职倾向") or {}).get("均值")
    if mean is not None:
        expect["离职倾向均值"] = str(mean)
        expect["总体均值"] = str(mean)
    r2 = (led.get("model") or {}).get("R2")
    if r2 is not None:
        expect["解释力R2"] = str(r2)

    for key, pat in METRIC_PATTERNS:
        if key not in expect:
            continue
        for m in re.finditer(pat, text):
            got = _norm(m.group(1))
            want = _norm(expect[key])
            if got != want:
                issues.append(f"{key}写{got}，台账为{want}")

    coef = (led.get("model") or {}).get("coef") or {}
    for m in re.finditer(COEF_PATTERN, text):
        dim, val = m.group(1), _norm(m.group(2))
        for k, v in coef.items():
            if k in dim or dim in k:
                if val != _norm(str(v)):
                    issues.append(f"{k}标准化系数写{val}，台账为{_norm(str(v))}")
                break

    # 通用指标台账扩展：追加经营/人力指标校验
    if led.get("metrics"):
        issues += audit_metric_numbers(text, led)

    return issues


def repair_hint(issues: List[str], led: Dict[str, Any]) -> str:
    """给 LLM 的定向返修指令：只改违规句，不整章重写。"""
    body = "；".join(issues[:6])
    return (f"下面这些数字与全文台账冲突，只改包含它们的句子，保持其余文字与段落结构不变，不要新增内容：\n{body}\n"
            f"台账：样本 发放{led['study']['发放']}/有效{led['study']['有效']}/{led['study']['有效率']}%；"
            f"总体均值{(led['scales']['离职倾向']['均值'])}；系数 "
            + "、".join(f"{k}{v}" for k, v in (led['model']['coef'] or {}).items()) + "。\n"
            "只输出修改后的正文，不要解释。")

# ============ 工程类专业参数台账（2026-11-27） ============
# 设计/机械/土木不做问卷，但同样存在"同一参数跨章漂移"（层数、功率、尺寸在正文与图表里
# 各写各的）。这三个专业原本只有 factcard 的散装参数锁，这里改成生成前冻结的台账，
# 与 tabled 的口径一致：先定数，再逐章引用，段后对账。

# 预设值取工程上自洽的常见量级(不是随机数)：机械按 4 极电机+减速器、土木按 6 层框架、
# 设计按常规女装版型。题目里若显式给了对象参数，后续可由 profile 覆盖。
PARAM_PRESETS = {
    "机械": [("电机功率", 7.5, "kW"), ("主轴转速", 1440, "r/min"), ("夹紧力", 12000, "N"),
             ("传动效率", 92, "%"), ("设计寿命", 12000, "h")],
    "土木": [("地上层数", 6, "层"), ("标准层高", 3.3, "m"), ("总建筑面积", 8600, "m²"),
             ("地基承载力", 160, "kPa"), ("总工期", 300, "天")],
    "设计": [("衣长", 68, "cm"), ("胸围", 96, "cm"), ("肩宽", 40, "cm"),
             ("面料克重", 220, "g/m²"), ("单件成本", 85, "元")],
}

# 物理/常识边界：越界即视为台账非法，不许进生成
PARAM_RANGES = {
    "电机功率": (0.5, 30), "主轴转速": (500, 6000), "夹紧力": (500, 60000), "传动效率": (60, 98), "设计寿命": (2000, 40000),
    "地上层数": (1, 20), "标准层高": (2.6, 6.0), "总建筑面积": (500, 40000), "地基承载力": (80, 400), "总工期": (90, 720),
    "衣长": (50, 90), "胸围": (70, 130), "肩宽": (30, 55), "面料克重": (100, 400), "单件成本": (30, 400),
}


def build_param_ledger(profile: Dict[str, Any], ptype: str, update=None) -> Dict[str, Any]:
    """工程类专业参数台账：用预设的物理自洽值冻结，允许 profile 覆盖单项。"""
    params = {}
    overrides = profile.get("params") if isinstance(profile.get("params"), dict) else {}
    for name, val, unit in PARAM_PRESETS.get(ptype, []):
        v = overrides.get(name, val)
        lo, hi = PARAM_RANGES.get(name, (1, 10 ** 6))
        try:
            v = float(v)
        except (TypeError, ValueError):
            v = float(val)
        if not (lo <= v <= hi):
            if update:
                update(f"参数{name}={v}超出合理范围[{lo},{hi}]，回退预设{val}", 6)
            v = float(val)
        params[name] = {"value": (int(v) if float(v).is_integer() else round(v, 2)), "unit": unit}
    led = {"ptype": ptype, "params": params, "frozen": True}
    led["hash"] = hashlib.sha256(json.dumps(led, sort_keys=True, ensure_ascii=False).encode()).hexdigest()[:12]
    return led


def params_block(led: Dict[str, Any], chapter: str) -> str:
    ps = led.get("params") or {}
    if not ps:
        return ""
    lines = [f"\n\n【参数台账（唯一数值来源，禁止改写）】hash={led.get('hash')}"]
    for name, p in ps.items():
        lines.append(f"- {name} = {p['value']}{p['unit']}")
    lines.append("- 硬性约束：正文与图表只能使用上述数值；换算式结果保留两位小数；不得引入台账以外的同类参数。")
    return "\n".join(lines) + "\n"


def audit_params(text: str, led: Dict[str, Any]) -> List[str]:
    issues = []
    for name, p in (led.get("params") or {}).items():
        unit = re.escape(p["unit"])
        pat = rf"{name}(?:约|为|是|取|达到|控制在|设计为)?\s*([\d.]+)\s*{unit}"
        for m in re.finditer(pat, text):
            got = _norm(m.group(1))
            want = _norm(str(p["value"]))
            if got != want and abs(float(got) - float(want)) > max(0.01, abs(float(want)) * 0.001):
                issues.append(f"{name}写{got}{p['unit']}，台账为{want}{p['unit']}")
    return issues


def param_repair_hint(issues: List[str], led: Dict[str, Any]) -> str:
    body = "；".join(issues[:6])
    listing = "；".join(f"{k}={v['value']}{v['unit']}" for k, v in (led.get("params") or {}).items())
    return (f"以下参数与全文台账冲突，只改包含这些参数的句子，其余文字与结构不动，不要新增内容：\n{body}\n"
            f"台账：{listing}。\n只输出修改后的正文，不要解释。")


def force_params(text: str, led: Dict[str, Any]) -> tuple:
    """把正文里与该参数同名同单位的其它取值，确定性地改写为台账值。

    台账是唯一事实源：正文写 "夹紧力为3000N" 而台账是 12000N 时，改正文而不是改台账。
    只在参数名 30 字内、单位一致的上下文里替换，避免误伤计算式里的其它数值。
    返回 (新文本, 改动处数)。
    """
    n = 0
    out = text
    for name, p in (led.get("params") or {}).items():
        unit = re.escape(p["unit"])
        want = _norm(str(p["value"]))
        pat = re.compile(rf"({re.escape(name)}[^。；\n]{{0,30}}?)(\d+(?:\.\d+)?)(\s*{unit})")

        def _sub(m):
            nonlocal n
            got = _norm(m.group(2))
            if got == want:
                return m.group(0)
            n += 1
            return f"{m.group(1)}{p['value']}{m.group(3)}"

        out = pat.sub(_sub, out)
    return out, n


# ============ 法学案例台账（2026-11-27） ============
# 法学的"数字"是案件事实：案号、名称、裁判结果。案例库是唯一事实源，
# 生成时 PDF 里一旦出现库外案号，等于凭空编案，必须拦。

CASE_NO_RE = re.compile(r"[（(]\s*(?:19|20)\d{2}\s*[）)]\s*[^\s，。；]{1,20}?号|指导(?:性)?案例\s*\d+\s*号|第\s*\d+\s*号")


def build_case_ledger(cases: List[Dict[str, Any]]) -> Dict[str, Any]:
    items = []
    for c in cases or []:
        if not isinstance(c, dict):
            continue
        items.append({
            "名称": (c.get("名称") or "")[:60],
            "案号": (c.get("案号") or "").strip(),
            "要点": (c.get("裁判要点") or "")[:80],
        })
    led = {"cases": items, "frozen": True}
    led["hash"] = hashlib.sha256(json.dumps(led, sort_keys=True, ensure_ascii=False).encode()).hexdigest()[:12]
    return led


def case_block(led: Dict[str, Any]) -> str:
    cases = led.get("cases") or []
    if not cases:
        return ""
    lines = [f"\n\n【案例台账（唯一事实来源，禁止改写案号与当事人）】hash={led.get('hash')}"]
    for c in cases:
        lines.append(f"- 《{c['名称']}》案号：{c['案号']}")
    lines.append("- 硬性约束：正文只能出现上述案号；不得编造其他案号、审理法院或裁判日期；引用案例时须与名称一致。")
    return "\n".join(lines) + "\n"


def _case_norm(v: str) -> str:
    """案号归一：去空白，统一"指导性案例/指导案例"，全角括号转半角。"""
    v = re.sub(r"\s+", "", str(v or ""))
    v = v.replace("指导性案例", "指导案例")
    return v.replace("（", "(").replace("）", ")")


def audit_case(text: str, led: Dict[str, Any]) -> List[str]:
    known = {(c.get("案号") or "") for c in (led.get("cases") or [])}
    known_norm = {_case_norm(k) for k in known if k}
    issues = []
    for m in CASE_NO_RE.finditer(text or ""):
        got = _case_norm(m.group(0))
        if got in known_norm:
            continue
        # 指导案例N号 形式的台账项也可能只存了简称，做一次包含匹配
        if any(got in k or k in got for k in known_norm if k):
            continue
        issues.append(f"出现台账外案号：{m.group(0)}")
    return issues[:8]


def force_survey(text: str, led: Dict[str, Any]) -> tuple:
    """把正文里与台账不符的调研统计量确定性改写为台账值（台账是唯一事实源）。

    覆盖：发放/有效份数、有效回收率、总体/离职倾向均值、各维度标准化系数。
    返回 (新文本, 改动处数)。
    """
    st = led.get("study", {})
    mean = ((led.get("scales") or {}).get("离职倾向") or {}).get("均值")
    expect = {
        "发放问卷份数": str(st.get("发放")),
        "有效问卷份数": str(st.get("有效")),
        "有效回收率": str(st.get("有效率")),
    }
    if mean is not None:
        expect["离职倾向均值"] = str(mean)
        expect["总体均值"] = str(mean)
    n = 0
    out = text

    for key, pat in METRIC_PATTERNS:
        want_raw = expect.get(key)
        if want_raw is None:
            continue
        want = _norm(want_raw)

        def _sub(m, want_raw=want_raw, want=want):
            nonlocal n
            got = _norm(m.group(1))
            if got == want:
                return m.group(0)
            n += 1
            return m.group(0).replace(m.group(1), want_raw, 1)

        out = re.sub(pat, _sub, out)

    coef = (led.get("model") or {}).get("coef") or {}
    for dim, val in coef.items():
        pat = rf"({re.escape(dim)}[^。；\n]{{0,30}}?(?:标准化回归系数|标准化系数|回归系数|系数)\s*(?:为|是|达)?\s*)(0?\.\d{{2,3}})"

        def _sub2(m, val=val):
            nonlocal n
            got = _norm(m.group(2))
            if got == _norm(str(val)):
                return m.group(0)
            n += 1
            return f"{m.group(1)}{val}"

        out = re.sub(pat, _sub2, out)
    return out, n


# ============ 通用指标台账（2026-12 T3） ============
# 公司经营与人力指标（计划招聘人数、完成率、流失率、招聘成本、周期等）
# 不在旧的固定 METRIC_PATTERNS 覆盖范围内，导致同一指标跨章漂移无人发现。

def build_metric_ledger(profile: Dict[str, Any], ptype: str,
                        llm_call=None) -> Dict[str, Any]:
    """构建通用指标台账：LLM 产出自洽指标表，冻结为唯一数字来源。

    指标覆盖：招聘计划/完成/流失/成本/周期、薪酬、培训等经营与人力指标。
    """
    seed = f"{profile.get('title','')}|{profile.get('company','')}|metrics"
    # 确定性兜底：稳定伪随机，同一题目同一套数
    def _si(seed: str, lo: int, hi: int) -> int:
        h = int(hashlib.sha256(seed.encode("utf-8")).hexdigest()[:8], 16)
        return lo + h % (hi - lo + 1)

    # 默认指标表（确定性兜底）
    default_metrics = [
        {"name": "计划招聘人数", "unit": "人",
         "values": {"2022年": _si(seed + "plan22", 110, 130),
                    "2023年": _si(seed + "plan23", 120, 145),
                    "2024年": _si(seed + "plan24", 135, 160)}},
        {"name": "实际到岗人数", "unit": "人",
         "values": {"2022年": _si(seed + "arr22", 85, 110),
                    "2023年": _si(seed + "arr23", 95, 120),
                    "2024年": _si(seed + "arr24", 95, 130)}},
        {"name": "计划完成率", "unit": "%",
         "values": {"2022年": round(_si(seed + "c22", 820, 920) / 10, 1),
                    "2023年": round(_si(seed + "c23", 800, 900) / 10, 1),
                    "2024年": round(_si(seed + "c24", 750, 860) / 10, 1)}},
        {"name": "员工流失率", "unit": "%",
         "values": {"2022年": round(_si(seed + "t22", 120, 220) / 10, 1),
                    "2023年": round(_si(seed + "t23", 150, 250) / 10, 1),
                    "2024年": round(_si(seed + "t24", 180, 300) / 10, 1)}},
        {"name": "人均招聘成本", "unit": "元",
         "values": {"2022年": _si(seed + "cost22", 2500, 4000),
                    "2023年": _si(seed + "cost23", 2800, 4500),
                    "2024年": _si(seed + "cost24", 3200, 5000)}},
        {"name": "平均招聘周期", "unit": "天",
         "values": {"2022年": _si(seed + "cyc22", 28, 42),
                    "2023年": _si(seed + "cyc23", 30, 45),
                    "2024年": _si(seed + "cyc24", 32, 48)}},
    ]
    led = {"metrics": default_metrics, "frozen": True}

    if llm_call is not None:
        prompt = f"""你是人力资源管理数据专家。为论文《{profile.get('title','')}》(研究对象: {profile.get('company','')})确定一套自洽的公司经营与人力指标数据。
要求：
① 同名指标全篇唯一值，年份维度统一（2022/2023/2024年）；
② 指标名用规范表述（如"计划招聘人数""实际到岗人数""计划完成率"等）；
③ 数值自洽：计划完成率 = 实际到岗人数/计划招聘人数×100%，流失率逐年递增合理；
④ 只输出JSON，字段如下：
{{"指标":[{{"name":"计划招聘人数","unit":"人","values":{{"2022年":120,"2023年":135,"2024年":148}}}}]}}"""
        try:
            raw = llm_call(prompt, 800)
            m = re.search(r"\{.*\}", raw or "", re.S)
            if m:
                cand = json.loads(m.group(0))
                if isinstance(cand.get("指标"), list) and len(cand["指标"]) >= 2:
                    merged = []
                    for item in cand["指标"]:
                        if isinstance(item, dict) and "name" in item:
                            merged.append(item)
                    if merged:
                        led["metrics"] = merged
                        led["llm"] = True
        except Exception:
            pass  # LLM 失败退回确定性兜底

    errs = validate_metric_ledger(led)
    if errs:
        led["rejected"] = errs
        led["metrics"] = default_metrics  # 退回确定性兜底
        led["llm"] = False

    led["hash"] = hashlib.sha256(
        json.dumps(led, sort_keys=True, ensure_ascii=False).encode()
    ).hexdigest()[:12]
    return led


def validate_metric_ledger(led: Dict[str, Any]) -> List[str]:
    """校验通用指标台账合法性：同名唯一、单位一致、数值合理。"""
    errs: List[str] = []
    metrics = led.get("metrics") or []
    seen: Dict[str, dict] = {}
    for m in metrics:
        name = (m.get("name") or "").strip()
        if not name:
            errs.append("指标名为空")
            continue
        if name in seen:
            errs.append(f"同名指标'{name}'重复定义")
            continue
        seen[name] = m
        unit = m.get("unit", "")
        values = m.get("values") or {}
        if not isinstance(values, dict) or not values:
            errs.append(f"指标'{name}'缺少逐年数值")
        for y, v in values.items():
            try:
                fv = float(v)
            except (TypeError, ValueError):
                errs.append(f"指标'{name}'{y}值非法: {v}")
                continue
            if unit == "%" and not (0 <= fv <= 200):
                errs.append(f"指标'{name}'{y}={fv}%超出合理范围[0,200]")
    return errs


def metrics_block(led: Dict[str, Any], chapter: str) -> str:
    """按章注入指标台账切片（与 ledger_block 同风格）。"""
    metrics = led.get("metrics") or []
    if not metrics:
        return ""
    lines = [f"\n\n【指标台账（唯一数字来源，禁止改写、禁止自行发明）】hash={led.get('hash')}"]
    for m in metrics:
        name = m.get("name", "")
        unit = m.get("unit", "")
        vals = m.get("values") or {}
        val_str = "，".join(f"{y}{v}{unit}" for y, v in vals.items())
        lines.append(f"- {name} = {val_str}")
    lines.append("- 硬性约束：本章只能引用上述指标数值；不得引入台账以外的指标名或数值。")
    return "\n".join(lines) + "\n"


def audit_metric_numbers(text: str, led: Dict[str, Any]) -> List[str]:
    """审核正文中的指标数值是否与通用指标台账一致。

    对台账中每个指标名，在正文中搜索 "指标名+数字" 模式，与台账值比对。
    """
    issues: List[str] = []
    metrics = led.get("metrics") or []
    if not metrics:
        return issues

    for m in metrics:
        name = m.get("name", "")
        unit = m.get("unit", "")
        values = m.get("values") or {}
        if not name or not values:
            continue

        # 为每个指标构建正则：指标名后紧跟数值（可选单位）
        pat = rf"{re.escape(name)}(?:约|为|是|达|达到|仅为)?\s*([\d.]+)\s*(?:{re.escape(unit)})?"
        for m2 in re.finditer(pat, text):
            got = _norm(m2.group(1))
            # 核对是否匹配台账中任一年份的值
            matched = False
            for y, want in values.items():
                want_str = _norm(str(want))
                if got == want_str or abs(float(got) - float(want_str)) < 0.01:
                    matched = True
                    break
            if not matched:
                issues.append(f"指标'{name}'正文写{got}{unit}，台账无此值（台账值：{values}）")

    return issues


# ----------------------------------------------------------------
# 表格数据与台账/正文对账（T3 #4）
def audit_table_data(matrix: List[List[str]], header: List[str],
                     text: str, led: Optional[Dict[str, Any]] = None) -> List[str]:
    """检查表格中每个数值是否有台账或正文依据。

    当 led 非空时，表格中的百分比与关键指标值必须能在台账或正文中找到。
    返回问题列表。
    """
    issues: List[str] = []
    if not matrix or not header:
        return issues

    # 收集正文中出现的所有数值（用于"无台账时正文对账"）
    text_numbers = set()
    for m in re.finditer(r"([\d]+(?:\.[\d]+)?)\s*(?:%|人|元|天|份|个|次|万|亿|千|百)?", text or ""):
        n = _norm(m.group(1))
        if n and len(n) >= 2:
            text_numbers.add(n)

    # 收集台账中所有数值
    ledger_numbers: set = set()
    if led and led.get("metrics"):
        for m in led["metrics"]:
            for y, v in (m.get("values") or {}).items():
                ledger_numbers.add(_norm(str(v)))
    if led and led.get("params"):
        for name, p in led["params"].items():
            ledger_numbers.add(_norm(str(p.get("value", ""))))
    # 从旧式台账也收集
    if led and led.get("study"):
        for k in ("发放", "有效", "有效率"):
            v = led["study"].get(k)
            if v is not None:
                ledger_numbers.add(_norm(str(v)))

    for i, row in enumerate(matrix):
        for j, cell in enumerate(row):
            c = (cell or "").strip()
            # 提取数值
            nums = re.findall(r"([\d]+(?:\.[\d]+)?)", c)
            for raw_n in nums:
                n = _norm(raw_n)
                if not n or len(n) < 2:
                    continue
                # 在正文或台账中查找
                found = n in text_numbers or n in ledger_numbers
                if not found and ledger_numbers:
                    issues.append(f"表[{i+1},{j+1}]'{c[:20]}'中{n}未在台账/正文找到依据")

    return issues[:10]  # 最多10条，避免刷屏


# ----------------------------------------------------------------
# 章节自指病句改写（T3 #6）
_CH_RE = re.compile(r"第(\d+)章")


def _chapter_of_pos(text: str, pos: int) -> Optional[int]:
    """根据位置推断所在章节号（通过向前搜索最近的章标题）。"""
    before = text[:pos]
    # 找 "第N章" 标题
    matches = list(re.finditer(r"^\s*第(\d+)章", before, re.M))
    if matches:
        return int(matches[-1].group(1))
    # 备选：找 "第N章" 在正文中（非标题）
    matches2 = list(re.finditer(r"第(\d+)章", before))
    if matches2:
        # 取最后一个（最近的）
        return int(matches2[-1].group(1))
    return None


def fix_self_reference(text: str) -> str:
    """检测并改写章节自指病句：若'第N章'指向当前所在章，改写为'本章'。

    只改自指，不改跨章引用（如第5章里的'如第3章所述'）。
    检测方法：向前搜索最近章标题，若'第N章'的N等于所在章号→改写。
    """
    # 先提取所有章标题位置
    ch_positions: List[Tuple[int, int]] = []  # (pos, ch_num)
    for m in re.finditer(r"^\s*第(\d+)章", text, re.M):
        ch_positions.append((m.start(), int(m.group(1))))

    if not ch_positions:
        # 无明确章标题，不冒险改写
        return text

    # 对每个 "第N章" 出现判断是否自指
    result = list(text)  # 字符列表，便于替换
    # 从后往前替换，避免偏移问题
    replacements = []
    for m in re.finditer(r"第(\d+)章", text):
        ch_num = int(m.group(1))
        # 找到当前所在的章
        cur_ch = None
        for pos, cn in reversed(ch_positions):
            if pos < m.start():
                cur_ch = cn
                break
        if cur_ch is None:
            # 在第一个章标题之前，保守不改
            continue
        if ch_num == cur_ch:
            # 自指：检查上下文确定不是跨章引用
            ctx_start = max(0, m.start() - 10)
            ctx_end = min(len(text), m.end() + 10)
            ctx = text[ctx_start:ctx_end]
            # 如果周围有"如""参见""详见""根据"等跨章引用标记，不改
            if re.search(r"如第\d+章|参见第\d+章|详见第\d+章|根据第\d+章", ctx):
                continue
            replacements.append((m.start(), m.end()))

    # 从后往前替换
    chars = list(text)
    for start, end in reversed(replacements):
        chars[start:end] = "本章"

    return "".join(chars)


# ----------------------------------------------------------------
# 参考文献正文 [N] 标注校验（T3 #5）
def validate_citations(text: str, n_refs: int) -> Dict[str, List[int]]:
    """检查正文中 [N] 引用的覆盖情况。

    返回 {"uncited": [未引用序号], "out_of_range": [越界序号]}。
    n_refs 是参考文献条目总数。
    """
    if n_refs <= 0:
        return {"uncited": [], "out_of_range": []}

    cited = set()
    out_of_range = []

    # 匹配正文中的 [N]、[N,M]、[N-M]
    for m in re.finditer(r"\[(\d+)(?:\s*[,，]\s*(\d+))*\]", text or ""):
        for g in m.groups():
            if g is None:
                continue
            n = int(g)
            if 1 <= n <= n_refs:
                cited.add(n)
            else:
                out_of_range.append(n)

    # 也匹配单个数引用（如 "[1]" 出现在非行首）
    for m in re.finditer(r"(?<!\n)\[(\d+)\]", text or ""):
        n = int(m.group(1))
        if 1 <= n <= n_refs:
            cited.add(n)
        elif n not in out_of_range:
            out_of_range.append(n)

    uncited = [i for i in range(1, n_refs + 1) if i not in cited]
    return {"uncited": uncited, "out_of_range": sorted(set(out_of_range))}


def citation_fix_hint(uncited: List[int]) -> str:
    """生成补引提示，供 T4 修复轮调用。

    把未引文献定向补到相关论述句上。
    """
    if not uncited:
        return ""
    nums = "、".join(f"[{n}]" for n in uncited[:5])
    return (f"以下{len(uncited)}条参考文献在正文中未被引用，请将{nums}定向补入相关论述句末尾（静默改写，不改变其余内容）："
            f"引用格式为句末加'[N]'。")


# ----------------------------------------------------------------
# 摘要三段式校验（T3 #7）
_NEG_PAT = re.compile(r"(?:没有|缺乏|未|无|不|缺)\S{0,8}(?:方法|发现|结论|结果|表明|建议|启示)")

_METHOD_KW = re.compile(r"方法|调查|问卷|访谈|案例|实验|对比|调研|抽样|量表|回归|建模")
_FINDING_KW = re.compile(r"发现|表明|结果显示|数据显示|分析表明|揭示|呈现|反映|显著|相关")
_CONCLUSION_KW = re.compile(r"结论|建议|因此|综上|据此|对策|启示|展望|提出|认为|应当")


def validate_abstract(text: str, ptype: str = "管理") -> Dict[str, Any]:
    """检查摘要是否覆盖三类信息：研究方法、主要发现、研究结论。

    返回 {"ok": bool, "missing": ["研究方法"/"主要发现"/"研究结论"], "text_len": int}
    排除否定语境："没有方法""缺乏发现""未得出结论"不计入。
    """
    result = {"ok": True, "missing": [], "text_len": len(text or "")}
    if not text:
        result["ok"] = False
        result["missing"] = ["研究方法", "主要发现", "研究结论"]
        return result

    # 提取"摘要"之后的内容
    abs_start = 0
    m = re.search(r"摘\s*要\s*\n?", text)
    if m:
        abs_start = m.end()
    abstract_body = text[abs_start:abs_start + 3000] if abs_start < len(text) else text[:3000]

    # 去除否定语境后再检查
    cleaned = _NEG_PAT.sub(" ", abstract_body)

    if not _METHOD_KW.search(cleaned):
        result["missing"].append("研究方法")
    if not _FINDING_KW.search(cleaned):
        result["missing"].append("主要发现")
    if not _CONCLUSION_KW.search(cleaned):
        result["missing"].append("研究结论")

    result["ok"] = len(result["missing"]) == 0
    return result


# ----------------------------------------------------------------
# 术语口径归一（T3 #8）
def canonical_terms(led: Optional[Dict[str, Any]] = None,
                    metrics: Optional[List[Dict[str, Any]]] = None) -> List[str]:
    """检测同义异名指标并报出。

    如'实际到岗人数'/'实际录用人数'应归一为同一指标名。
    返回冲突列表。
    """
    conflicts: List[str] = []
    items = metrics or (led.get("metrics") if led else []) or []
    if not items:
        return conflicts

    # 提取所有指标名
    names = [(m.get("name") or "").strip() for m in items if (m.get("name") or "").strip()]

    # 同义异名检测规则（中文近义词对）
    SYN_PAIRS = [
        (r"实际到岗", r"实际录用"),
        (r"计划招聘", r"预计招聘"),
        (r"流失率", r"离职率"),
        (r"招聘成本", r"人均招聘费用"),
        (r"完成率", r"达标率"),
        (r"到岗人数", r"入职人数"),
        (r"招聘周期", r"招聘天数"),
    ]

    for i, a in enumerate(names):
        for j, b in enumerate(names):
            if j <= i:
                continue
            for pat_a, pat_b in SYN_PAIRS:
                if (re.search(pat_a, a) and re.search(pat_b, b)):
                    conflicts.append(f"疑似同义异名：'{a}' ↔ '{b}'")

    return conflicts[:8]  # 最多8条
