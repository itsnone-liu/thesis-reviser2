# -*- coding: utf-8 -*-
"""论文终版 docx-only 审计器(无过程文件场景)。
从 docx 本体直读: 封面/摘要/关键词/目录/章节字数/图片(空白检测)/表格(占比分组)/
图X引用与编号/参考文献/占位残留。输出结构化结果供批量驱动。

用法(单篇): python3 audit_final.py --file X.docx --type 管理
用法(批量): python3 audit_final.py --root 论文终版 --csv 报告.csv
"""
import os, re, sys, io, csv, json, zipfile, argparse
from docx import Document

TYPE_DIR = {"土木": "土木", "机械": "机械", "经管": "管理", "设计": "设计", "法学": "法学"}
WORD_MIN = {"管理": 800, "机械": 800, "土木": 800, "设计": 900, "法学": 900}
WORD_MIN_SPECIAL = 500  # 绪论/结论/总结/参考文献章
CH_HEAD = re.compile(r"^(第[一二三四五六七八九十\d]+章)\s*(\S.{0,28})$")
# 裸序号式章头 "2 建筑设计" —— 只在段落本身是标题样式时才认。
# 2026-12-14 实测：土木正文里 LLM 会在"第2章建筑设计"下一行再写一行"2 建筑设计"
# (重复标题)。若文本规则无条件认它，章节数被算成 8(真实 6)，还会把真章切成两半
# → 报出"第2章建筑设字数过短(7<800)"这种根本不存在的章节。
AR_CH_HEAD = re.compile(r"^(\d{1,2})(?:([^\d.\s].{0,40})|\s+([^\d].{0,40})|\.\s+([^\d].{0,40}))$")
# "第N章标题"(章号后无空格) —— 真章节标题, 必须与带空格的一样被认出来。
CH_HEAD_NOSPACE = re.compile(r"^第[一二三四五六七八九十\d]+章\s*\S")


def is_chapter_head(text):
    s = text.strip()
    return bool(CH_HEAD.match(s) or AR_CH_HEAD.match(s))


def is_chapter_head_strict(text):
    """只认"第N章…"形态 —— 用于排除裸序号式重复标题行。"""
    s = text.strip()
    return bool(CH_HEAD.match(s) or CH_HEAD_NOSPACE.match(s))


CH_HEAD.match  # noqa


def _chapter_title_hit(para, text):
    """章标题双判: 段落样式是 Heading 1, 或文本形如"第N章 X"。

    为什么双判: 新渲染器会给标题设 Heading 样式, 但历史产物/第三方 docx 全是
    Normal。只认样式 → 章节数恒 0, 字数检查一次都不执行; 只认文本 → 目录行
    (带 \\t 页码) 会被当成正文章节。两者互为兜底, 且都必须排除 \\t 行。

    裸序号式("2 建筑设计")只在段落是 Heading 样式时才认 —— 见 AR_CH_HEAD 注释。
    """
    raw = text or ""
    s = raw.strip()
    if not s or "\t" in raw:
        return False
    is_heading = para is not None and para.style.name == "Heading 1"
    if is_heading:
        return True
    # 无样式兜底：只认"第N章…"形态。
    # 裸序号式("2 建筑设计")**不认** —— 它既可能是子标题(2.1/2.2)的误配，也可能是
    # LLM 在真章标题下重复写的标题行；两种情况都会把章节数算错。
    # 代价：第三方 docx（无 Heading 样式）里"2 建筑设计"这种无"第"字的章头认不出，
    # 但那种文档本来就无法可靠区分章与节，宁可少认也不要算错。
    return is_chapter_head_strict(s)


CAPT_RE = {"图": re.compile(r"^(图\s*(\d{1,2}))[  \u3000]*\S"), "表": re.compile(r"^(表\s*(\d{1,2}))[  \u3000]*\S")}
REF_RE = re.compile(r"[如见]?[图表]\s*(\d{1,2})")
PLACEHOLDER_RE = re.compile(r"占位|图缺(?!少|失)|此处插入|请替换|XXX+|\[待补充\]|\[待完善\]|【待补充】")


def _img_blank(b: bytes) -> bool:
    try:
        from PIL import Image
        im = Image.open(io.BytesIO(b)).convert("L")
        if im.size[0] < 60 or im.size[1] < 60:
            return True
        g = im.resize((64, 64))
        px = list(g.getdata())
        mean = sum(px) / len(px)
        var = sum((p - mean) ** 2 for p in px) / len(px)
        return var < 40
    except Exception:
        return False


def load_docx(path):
    d = Document(path)
    paras = [p.text for p in d.paragraphs]
    tables = [[[c.text.strip() for c in row.cells] for row in t.rows] for t in d.tables]
    z = zipfile.ZipFile(path)
    imgs = []
    for n in sorted(z.namelist()):
        if n.startswith("word/media/"):
            imgs.append((n, z.read(n)))
    return paras, tables, imgs


def _pct_check(tbl, warn_prefix):
    """占比列分组检查(复用audit_docx规则: DP分组+行向豁免+变化率列排除)"""
    if not tbl or len(tbl) < 2:
        return None
    headers = [h for h in tbl[0]]
    body = tbl[1:]
    RATE = re.compile(r"提升|增长|同比|变化|降幅|涨幅|增速|增幅|提高|降低|下降|波动")
    # 每行独立指标语义(如"中度以上占比"逐行 61.4/54.2/49.7): 列内各行不是同一
    # 构成的分量, 求和到 100% 无意义 → 跳过构成和校验, 避免假阳性。
    INDEP = re.compile(r"中度以上|均值|平均|达标率|合格率|单项|比例均值|比率|中位数|标准差|指数|得分|满意度")
    for off in (0, 1):
        eff = headers[off:]
        # 仅构成语义表头(占比/构成/比重/份额)才要求和=100; 率类指标列(毛利率/达标率)是每行独立指标
        # 年份列表头(如"2021年股权融资占比")是跨年时间序列, 不做构成检查
        if any(re.search(r"\d{4}年", h) for i, h in enumerate(eff) if h and re.search(r"占比|构成|比重|份额", h)):
            return None
        if any(h and re.search(r"占比|构成|比重|份额", h) and INDEP.search(h) for h in eff):
            return None
        pct_idx = [i for i, h in enumerate(eff) if h
                   and re.search(r"占比|构成|比重|份额", h) and not RATE.search(h)]
        if not pct_idx:
            continue
        if len(pct_idx) >= 2:  # 行向构成豁免: 仅汇总占比语义列(如 原材料占比+在产品占比+产成品占比=100)
            n_rows = row_ok = 0
            for row in body:
                vals = []
                for c_i in pct_idx:
                    if c_i < len(row):
                        m = re.search(r"([\d.]+)", row[c_i] or "")
                        if m: vals.append(float(m.group(1)))
                if len(vals) >= 2:
                    n_rows += 1
                    if 90 <= sum(vals) <= 110:
                        row_ok += 1
            if n_rows and row_ok >= n_rows * 0.8:
                return None
        # 年份行豁免: 行名列过半为年份(如2019/2020年) → 占比是时间序列而非构成
        namecol = 0 if off == 0 else None
        yearish = 0
        if namecol == 0:
            for row in body:
                nm = (row[0] if row else "") or ""
                yearish += bool(re.match(r"^\d{4}", nm) or re.search(r"[年月季度]", nm) and re.search(r"\d", nm))
            if body and yearish >= len(body) * 0.5:
                return None
        col = pct_idx[0]
        # 混合语义列豁免：列名同时含"占比/构成"与"数值/金额/成本/倍率"，或列内出现
        # 非百分比单位(元/倍/天/人/个/m/次)时，这一列不是纯构成比，求和到 100% 无意义。
        # 2026-12-14 实测：设计论文列名"占比或数值"，列内混着 18%/54%/28%/85元/3.5至4.5倍，
        # 被当构成比校验 → 误报"合计348.5%"。
        _hdr = (eff[col] or "")
        _col_vals = [(row[col] if col < len(row) else "") or "" for row in body]
        _mixed_header = bool(re.search(r"数值|金额|成本|倍率|价格|费用", _hdr)) and not re.fullmatch(
            r"[^\d]*(?:占比|构成|比重|份额)[^\d]*", _hdr)
        # 判"这一列是不是纯比率"：纯比率 = 纯数字(可带%)。带单位(元/倍/天/人/米/次)、
        # 带区间(3.5至4.5)、带文字的都不是比率。
        # 注意不能用"缺 % 号"当判据 —— 真实构成比表常把单位写在表头，数值本身不带 %。
        _filled = [v.strip() for v in _col_vals if v.strip()]
        _pure_ratio = [v for v in _filled if re.fullmatch(r"[-+]?\d+(?:\.\d+)?%?", v)]
        _impure = len(_filled) - len(_pure_ratio)
        if _mixed_header or (_filled and _impure >= max(1, len(_filled) * 0.3)):
            continue
        vals = []
        for row in body:
            if col < len(row):
                m = re.search(r"([\d.]+)", row[col] or "")
                if m:
                    vals.append(float(m.group(1)))
        if len(vals) < 3:
            continue
        # DP: 可否切成组内和∈[90,110]的连续段
        dp = {0: True}
        for i in range(1, len(vals) + 1):
            dp[i] = False
            for j in range(i):
                if dp.get(j) and 90 <= sum(vals[j:i]) <= 110:
                    dp[i] = True
                    break
        if not dp.get(len(vals)):
            # DP 失败时宽松兜底：总合≈k×100±15k（k=1,2,3...）→ 不报误
            total = sum(vals)
            if total < 30:
                continue  # 值太小，显然不是占比列
            # 试除法：找最接近的 k 使得 k×100 ≈ total
            relaxed = False
            for k in range(1, max(1, len(vals) // 2) + 1):
                target = k * 100
                if abs(total - target) <= 15 * k:
                    relaxed = True
                    break
            if relaxed:
                return None
            return f"{warn_prefix}{eff[col]}\"占比列无法按100%分组(合计{sum(vals):g}%)"
        return None
    return None


def _declared_counts(declared):
    """[FIGURES] 自报清单(如 ["图5-1","表3-1"]) → {"图": n, "表": m}。

    为什么按"个数"而不是按编号比对: 自报编号是 LLM 自己排的, 渲染端按章重排后
    编号本来就允许不同(机械/土木实跑都出现自报号≠成品号), 拿编号逐一对账会产生
    大量假阳性。但"自报了却没有成品"是硬事实, 个数比对足够抓住它。
    """
    out = {}
    for d in declared or []:
        m = re.match(r"^\s*([图表])", str(d or ""))
        if m:
            out[m.group(1)] = out.get(m.group(1), 0) + 1
    return out


def _declared_from_receipt(path):
    """从 docx 旁的渲染回执里取自报清单（core 渲染时写, 键名 figures_declared）。

    为什么要走回执: [FIGURES] 自报块渲染前就被剥掉了, docx 本体里根本看不到它;
    只靠调用方传参的话, CLI 单独重审计一篇法学论文仍然会因为"0 图注 = 0 图片"判 ✅。
    回执缺失(第三方/旧产物)时返回 None, 由调用方决定。
    """
    try:
        with open(str(path) + ".report.json", encoding="utf-8") as f:
            return json.load(f).get("figures_declared")
    except Exception:
        return None


def audit_docx_only(path, ptype, declared=None):
    if declared is None:
        declared = _declared_from_receipt(path)
    paras, tables, imgs = load_docx(path)
    from docx import Document
    doc = Document(path)
    _doc = Document(path)
    text = "\n".join(paras)
    res = {"file": path, "type": ptype, "problems": [], "verdict": "✅",
           "stats": {}, "checked": {}, "fixes": []}

    # ---- 封面(前10段应含关键字段) ----
    head = "\n".join(paras[:10])
    for fld in ("姓", "学", "专", "层", "指导教师"):
        if fld not in head:
            res["problems"].append(f"封面缺字段[{fld}]")

    # ---- 摘要/关键词/目录 ----
    if not re.search(r"摘\s*要", text[:4000]):
        res["problems"].append("缺摘要")
    else:
        m = re.search(r"摘\s*要\s*\n(.{80,})", text, re.S)
        if not m:
            res["problems"].append("摘要过短")
    if not re.search(r"关键词", text[:6000]):
        res["problems"].append("缺关键词")
    if not re.search(r"目\s*录", text[:8000]):
        res["problems"].append("缺目录")

    # ---- 章节(剥离目录区: 首个正文章头之前带\t页码的行) ----
    # 双判: 样式(Heading 1) 或 文本(第N章/N 标题); 只认样式会让历史产物章节数恒 0
    body_start = next((i for i, para in enumerate(_doc.paragraphs)
                       if _chapter_title_hit(para, paras[i] if i < len(paras) else para.text)
                       and is_chapter_head(para.text)), None)
    if body_start is None:
        body_start = 0
    body = paras[body_start:]
    toc_zone = "\n".join(paras[:body_start])
    chs = []  # (title, start_idx)
    for i, p in enumerate(body):
        s = p.strip()
        original = _doc.paragraphs[body_start + i] if body_start + i < len(doc.paragraphs) else None
        if _chapter_title_hit(original, p) and len(s) < 80 \
                and not re.search(r"[。；]", s):
            chs.append((s, i))
    res["stats"]["chapters"] = len(chs)
    # checked: 每类检查"实际执行次数"。没有它就无法区分"检查通过"与"检查从未执行"
    # (此前 chapters 恒 0, 外部无从分辨是 0 章还是没查)。
    res["checked"]["chapters"] = len(chs)
    for k, (title, si) in enumerate(chs):
        ei = chs[k + 1][1] if k + 1 < len(chs) else len(body)
        wc = sum(len(x) for x in body[si:ei])
        t = title[:6]
        if re.search(r"绪论|引言|结论|总结|参考文献|致谢", title):
            need = WORD_MIN_SPECIAL
        else:
            need = WORD_MIN.get(ptype, 800)
        if wc < need * 0.6:
            res["problems"].append(f"{t}字数过短({wc}<{need})")
        if wc > 20000:
            res["problems"].append(f"{t}字数异常({wc})")

    # ---- 图片与空白检测(内嵌drawing计数; media文件可能被复用) ----
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    n_img = len(_doc.element.body.findall(f".//{W}drawing")) + len(_doc.element.body.findall(f".//{W}pict"))
    blanks = [os.path.basename(n) for n, b in imgs if _img_blank(b)]
    res["stats"]["images"] = n_img
    res["stats"]["blank_images"] = len(blanks)
    res["checked"]["blank_images"] = len(imgs)  # 实际做过空白检测的媒体文件数
    if blanks:
        res["problems"].append(f"空白图{len(blanks)}张")

    # ---- 图/表 编号(兼容简单式图1..N与章节式图C-N)与引用 ----
    capt_line = re.compile(r"^([图表])")
    _tok = re.compile(r"([图表])\s*(\d{1,2})(?:\s*[-–—]\s*(\d{1,2}))?(?=\s|$)")
    _REF_SENT = re.compile(r"显示|如下|所示|可知|可以看出|中可|给出|列出|反映了|表明")
    n_figcaps = 0   # 识别到的图注条数
    n_figrefs = 0   # 正文/表格里出现的图编号引用条数(去重)
    n_caps_by_kind = {}  # 各类型图注条数(自报对账用)
    for kind in ("图", "表"):
        caps = []          # [(line_idx, C, N_or_None, full)]
        for i, p in enumerate(paras):
            s = p.strip()
            if _REF_SENT.search(s[:20]) and not re.match(r'^图\s*\d', s):
                continue  # 明显引用句排除；带图号的长图注仍必须识别
            found = []
            if capt_line.match(s):
                for m in _tok.finditer(s[:44]):
                    if m.group(1) != kind:
                        continue
                    found.append((int(m.group(2)), int(m.group(3)) if m.group(3) else None))
            if found:
                caps.append((i, found, s[:30]))
        # 同一注行出现多个同类编号即报告，不能只取最后一个掩盖重复/双重编号。
        dbl = [s for _, f, s in caps if len(f) > 1]
        if dbl:
            res["problems"].append(f"{kind}注双重编号{len(dbl)}处(如\"{dbl[0][:18]}\")")
        # 保留每个编号并检测重复；每行第一个/最后一个都不能静默吞掉。
        nums = [f[-1] for _, f, _ in caps]
        from collections import Counter
        dup_nums = [n for n, count in Counter(nums).items() if count > 1]
        if dup_nums:
            res["problems"].append(f"{kind}注编号重复{len(dup_nums)}个({dup_nums[:5]})")
        simple = [c for c, n in nums if n is None]
        chapter = [(c, n) for c, n in nums if n is not None]
        # 引用集合(全文)
        ref_re = re.compile(rf"[如见]?([图表])\s*(\d{{1,2}})(?:\s*[-–—]\s*(\d{{1,2}}))?")
        refs = set()
        # 引用扫描范围=正文段落+表格单元格("详见表2-1"可能写在表内)
        _corpus = list(body) + [c for tbl in tables for row in tbl for c in row if c]
        for p in _corpus:
            for m in ref_re.finditer(p):
                if m.group(1) != kind:
                    continue
                refs.add((int(m.group(2)), int(m.group(3)) if m.group(3) else None))
        cap_set = set(nums)
        bad_refs = sorted(r for r in refs if r not in cap_set)
        # 裸"图K"引用在章节式论文中若存在章节K也视为合法
        if chapter:
            ch_first = {c for c, _ in chapter}
            bad_refs = [r for r in bad_refs if not (r[1] is None and r[0] in ch_first)]
        if bad_refs:
            fmt = ",".join(f"{kind}{c}-{n}" if n else f"{kind}{c}" for c, n in bad_refs[:4])
            res["problems"].append(f"{kind}引用失配{len(bad_refs)}处(如{fmt})")
        # 简单式连续性(仅当无章节式)
        if not chapter and simple:
            if sorted(simple) != list(range(1, len(simple) + 1)):
                res["problems"].append(f"{kind}注编号不连续{sorted(simple)[:8]}")
        # 章节式: 各章内N连续
        if chapter:
            by_ch = {}
            for c, n in chapter:
                by_ch.setdefault(c, []).append(n)
            gaps = [f"{kind}{c}-{ns}" for c, ns in by_ch.items()
                    if sorted(ns) != list(range(1, len(ns) + 1))]
            if gaps:
                res["problems"].append(f"{kind}注章节编号不连续({';'.join(gaps[:3])})")
        # 图注数与图片数匹配
        if kind == "图":
            n_figcaps = len(caps)
            n_figrefs = len(refs)
            if n_figcaps and abs(n_figcaps - n_img) > 0:
                res["problems"].append(f"图注{n_figcaps}个vs图片{n_img}张不匹配")
        n_caps_by_kind[kind] = len(caps)
    res["stats"]["tables"] = len(tables)
    # 图检查覆盖条目=图片对象+图注行+图引用: 旧产物图注是裸标题(无"图N"编号)时
    # cap 与 ref 都可能为 0, 但 6 张图仍被逐张核对过; 只记图注数会伪装成"没检查"。
    res["checked"]["figures"] = n_img + n_figcaps + n_figrefs
    res["checked"]["tables"] = len(tables)

    # ---- 自报图表对账(P1-3, 2026-12-14 法学实锤) ----
    # 法学自报"图5-1/表5-1/表3-1", 正文一个标签都没有, 图注0=图片0 被判 ✅——这是
    # "0=0"的空过, 不是通过。只要自报了某类图表而该类成品图注为 0, 就必须报出来。
    dec = _declared_counts(declared)
    for kind in ("图", "表"):
        if dec.get(kind) and not n_caps_by_kind.get(kind):
            res["problems"].append(f"自报{kind}{dec[kind]}个但成品无任何{kind}注")
    if dec:
        res["checked"]["declared"] = sum(dec.values())

    # ---- 表格截断检测(P0-2, 2026-12-14 管理实锤) ----
    # 管理 2/8 张表渲染后只剩"表头+1行"(表5-2/表5-3), 旧审计只查单列/占比/引用,
    # 判 ✅ 照样交付。这里补两条最稳的形态判据: ①行数<=2 且列数>=2(只剩表头+1行);
    # ②空占位率>30%(列塌陷)。只报问题、不直接判死——2 行表在"单一维度两行对照"时
    # 是合法的(manage 样稿表2), 真正确凿的"渲染残缺"证据是渲染回执 tables.failed,
    # 由 quality_gate 判 hard 阻断。宁可多报一条让人看见, 不静默放过。
    for ti, tbl in enumerate(tables):
        if not tbl:
            continue
        nrows, ncols = len(tbl), len(tbl[0] or [])
        cells = [c for row in tbl[1:] for c in row]
        empty = sum(1 for c in cells if not (c or "").strip())
        rate = (100.0 * empty / len(cells)) if cells else 0.0
        title = ((tbl[0][0] if tbl[0] else "") or f"表{ti+1}")[:14]
        # 只有"行少 **且** 有空洞"才算截断。
        # 2026-12-14 实测误报：管理论文"指标/薪酬福利/职业发展/管理风格/组织氛围/工作压力"
        # + 一行"标准化影响系数 0.38…0.19" —— 2 行 × 6 列、单元格全满，
        # 是标准的"单指标×多维度"对照表，合法的。原判据只看行数≤2 就报截断，
        # 把这种正常表判成 ⚠️ → 闸门 passed=false 拒绝交付。
        if nrows <= 2 and ncols >= 2 and (rate > 20 or empty > 0):
            res["problems"].append(f"表格疑似截断{title}(仅{nrows}行×{ncols}列,空缺{rate:.0f}%)")
        elif nrows >= 3 and rate > 30:
            res["problems"].append(f"表格空占位率过高{title}({rate:.0f}%>30%)")

    # ---- 表格占比 ----
    n_pct = 0
    for ti, tbl in enumerate(tables):
        t = tbl[0][0] if tbl and tbl[0] and tbl[0][0] else f"表{ti+1}"
        w = _pct_check(tbl, f"表\"")
        n_pct += 1
        if w:
            res["problems"].append(w)
    res["checked"]["pct_tables"] = n_pct

    # ---- 参考文献：仅在标题到致谢/附录等范围内识别真实条目 ----
    ref_lines = []
    ref_start = next((i for i, line in enumerate(paras) if re.fullmatch(r"\s*参考文献\s*", line)), None)
    if ref_start is not None:
        for line in paras[ref_start + 1:]:
            if re.match(r"^\s*(致谢|谢辞|附录|攻读)", line):
                break
            t = line.strip()
            if not t or len(t) < 12:
                continue
            if re.match(r"^(?:\[\s*\d+\s*\]|［\s*\d+\s*］|\d+[.．、])", t):
                ref_lines.append(t)
            elif re.search(r"[，。；：,.;《》]", t) and (re.search(r"\b(?:19|20)\d{2}\b", t) or re.search(r"出版社|人民法院|人民检察院|法规|法条|公报|条例|司法解释|法律\s*出版社", t)):
                ref_lines.append(t)
    n_refs = len(set(ref_lines))
    res["stats"]["refs"] = n_refs
    res["checked"]["refs"] = n_refs
    if n_refs < 10:
        res["problems"].append(f"参考文献不足({n_refs}<10)")
    if ref_start is not None and ref_lines and not any(re.match(r"^(?:\[\s*\d+|［\s*\d+|\d+[.．、])", x) for x in ref_lines):
        res["problems"].append("文献条目未编号，需核对学校格式")

    # ---- 占位残留 ----
    ph = PLACEHOLDER_RE.findall(text)
    if ph:
        res["problems"].append(f"占位残留{len(ph)}处")

    # ---- 法学专项(评阅必达项) ----
    if ptype == "法学":
        res["stats"].update(_law_checks(paras, text, res))

    # ---- 判级: 结构性缺陷阻断, 版式类警告 ----
    # "自报…但成品无"是"自报与实际不符"的硬事实(法学空过), 必须阻断;
    # "表格疑似截断/空占位率过高"只判 ⚠️(形态可疑, 确凿证据在渲染回执)。
    hard = re.search(r"空白图|缺摘要|缺关键词|缺目录|参考文献不足|占位残留|封面缺字段|"
                     r"引用失配|编号不连续|双重编号|无法解析|"
                     r"自报图|自报表|"
                     r"法学正文不足|法学摘要字数|法学关键词数|缺案例来源|缺案号", ";".join(res["problems"]))
    if hard:
        res["verdict"] = "❌"
    elif res["problems"]:
        res["verdict"] = "⚠️"
    return res


def _law_checks(paras, text, res):
    """法学本科论文评阅必达项: 正文≥8000 / 摘要300-500 / 关键词3-5 / 文献≥10 / 案例真实+标注来源"""
    st = {}
    body_start = 0
    for i, p in enumerate(paras):
        s = p.strip()
        if re.match(r"^第[一二三四五六七八九十\d]+章", s) and "\t" not in s:
            body_start = i
            break
    head = paras[body_start] if body_start < len(paras) else ""
    m_ref = re.search(r"^参考文献$", text, re.M)
    core = text[text.find(head):m_ref.start()] if (m_ref and head) else text
    n = len(re.sub(r"\s|第[一二三四五六七八九十\d]+章[^\n]{0,30}|\d+\.\d+(\.\d+)?[^\n]{0,30}", "", core))
    st["law_body_words"] = n
    if n < 8000:
        res["problems"].append(f"法学正文不足({n}<8000)")
    m = re.search(r"摘要\s*\n(.+?)\n", text, re.S)
    if m:
        na = len(re.sub(r"\s", "", m.group(1)))
        st["law_abstract"] = na
        if not (300 <= na <= 500):
            res["problems"].append(f"法学摘要字数({na}不在300-500)")
    m = re.search(r"关键词\s*\n(.+)", text)
    if m:
        nk = len([k for k in re.split(r"[;；]", m.group(1)) if k.strip()])
        st["law_keywords"] = nk
        if not (3 <= nk <= 5):
            res["problems"].append(f"法学关键词数({nk}不在3-5)")
    case_titles = re.findall(r"(?:以|——|：|:|《)([^，。；：:（）()]{2,36}(?:案|纠纷案|事件))", text)
    has_source = bool(re.search(r"指导性案例|指导案例\s*\d+\s*号|检例第\s*\d+\s*号|裁判文书网|北大法宝|人民法院案例库|法院公报|最高人民法院公报|最高人民检察院", text))
    has_case_number = bool(re.search(r"(?:指导案例\s*\d+\s*号|检例第\s*\d+\s*号|（?\d{4}）?[\w省市区法院刑民行赔执再终初字第号\-]{6,30})", text))
    if not case_titles:
        res["problems"].append("案例核查：未识别到具体案例名称，请补充可识别案例名称")
    if not has_source:
        res["problems"].append("案例核查：未见可追溯的案例出处标注（如指导性案例批次/案例库/裁判文书来源）")
    if not has_case_number:
        res["problems"].append("案例核查：未见可识别案号/案例编号；请逐案补充（仅有案例名称不等于案号）")
    # 有案名及可识别出处标注即满足本项；程序不承担外部真实性核验。
    return st


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", help="论文终版根目录(含25/26)")
    ap.add_argument("--file", help="单篇审计")
    ap.add_argument("--type", default="管理")
    ap.add_argument("--csv", help="输出CSV")
    ap.add_argument("--skip", help="跳过学号清单文件(JSON数组, 归一化无前导0)")
    args = ap.parse_args()

    results = []
    if args.file:
        results.append(audit_docx_only(args.file, args.type))
    else:
        skip = set(json.load(open(args.skip))) if args.skip else set()
        for year in ("25", "26"):
            for tdir, ptype in TYPE_DIR.items():
                d = os.path.join(args.root, year, tdir)
                if not os.path.isdir(d):
                    continue
                for fn in sorted(os.listdir(d)):
                    if not fn.endswith(".docx"):
                        continue
                    m = re.search(r"_0*(\d+)\.docx$", fn)
                    sid = (m.group(1).lstrip("0") or m.group(1)) if m else None
                    if sid in skip:
                        results.append({"file": os.path.join(d, fn), "type": ptype,
                                        "problems": ["SKIP(已用新生成版替换)"], "verdict": "⏭️",
                                        "stats": {}, "fixes": []})
                        continue
                    try:
                        results.append(audit_docx_only(os.path.join(d, fn), ptype))
                    except Exception as e:
                        results.append({"file": os.path.join(d, fn), "type": ptype,
                                        "problems": [f"无法解析: {e}"], "verdict": "❌",
                                        "stats": {}, "fixes": []})
    # 汇总
    from collections import Counter
    c = Counter(r["verdict"] for r in results)
    print(f"审计 {len(results)} 篇: " + " ".join(f"{k}{v}" for k, v in c.most_common()))
    for r in results:
        if r["verdict"] in ("❌", "⚠️"):
            print(f"  {r['verdict']} {os.path.relpath(r['file'], args.root or '.')[:46]} {('; '.join(r['problems']))[:90]}")
    if args.csv:
        with open(args.csv, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["文件", "类型", "终审", "章数", "图", "空白图", "表", "文献", "问题"])
            for r in results:
                s = r["stats"]
                w.writerow([os.path.relpath(r["file"], args.root or "."), r["type"], r["verdict"],
                            s.get("chapters", ""), s.get("images", ""), s.get("blank_images", ""),
                            s.get("tables", ""), s.get("refs", ""), "; ".join(r["problems"])])
        print(f"CSV: {args.csv}")


if __name__ == "__main__":
    main()
