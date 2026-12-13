# -*- coding: utf-8 -*-
"""论文系统 V2：账号、持久化任务、法学出题、自动审计。
部署入口：python webapp.py；生产由 systemd/uvicorn 启动。
"""
from __future__ import annotations
import os, sys, json, time, uuid, queue, sqlite3, hashlib, secrets, threading, subprocess
from pathlib import Path
from datetime import datetime, timezone
from typing import Optional

ROOT = Path(__file__).resolve().parent
os.chdir(ROOT)
sys.path.insert(0, str(ROOT))
DB = ROOT / "data" / "webapp.db"
OUT = ROOT / "data" / "outputs"
DB.parent.mkdir(exist_ok=True); OUT.mkdir(parents=True, exist_ok=True)

# 兼容 systemd/非交互 shell：导入 core 前显式加载仓库 .env；绝不打印 key
_env = ROOT / ".env"
if _env.exists():
    for _line in _env.read_text(encoding="utf-8").splitlines():
        _line = _line.strip()
        if _line.startswith("export "): _line = _line[7:].strip()
        if _line and not _line.startswith("#") and "=" in _line:
            _k, _v = _line.split("=", 1)
            os.environ.setdefault(_k.strip(), _v.strip().strip('\\\"').strip("'"))

from fastapi import FastAPI, HTTPException, Request, UploadFile, File, Form
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel
from generator import generate
from renderer import render
from audit_final import audit_docx_only
import quality_gate
import caselib
from law_pilot import polish_title, polish_title_t2, law_audit
from profile import generate_profile
from core import extract_drawings_from_text

app = FastAPI(title="个人论文生成系统 V2")
app.mount("/static", StaticFiles(directory=str(ROOT / "static")), name="static")
templates = Jinja2Templates(directory=str(ROOT / "templates"))
COOKIE = "thesis_sid"
# 不限制每日生成次数；仅保留全局单任务并行保护。
TASK_Q: queue.Queue[str] = queue.Queue()
STOP = object()
# 任务终态约定（tasks.status）:
#   queue/running/waiting_quota  进行中
#   done                         已通过质量闸门并交付（可下载）
#   blocked_quality              已渲染但质量闸门未通过：保留现场文件，不提供成品下载
#   error                        生成失败（含配额以外的异常）
#   interrupted                  服务重启中断
STATUS_BLOCKED_QUALITY = "blocked_quality"


def now(): return datetime.now(timezone.utc).isoformat(timespec="seconds")

def db():
    c = sqlite3.connect(DB, timeout=30)
    c.row_factory = sqlite3.Row
    c.execute("PRAGMA journal_mode=WAL")
    return c

def init_db():
    # tasks.status 取值见文件头 STATUS_BLOCKED_QUALITY 处的约定；blocked_quality
    # 是新增终态，与 error 分开是为了让前端能显示"质量未通过"而不是"生成失败"。
    with db() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS users(
          id INTEGER PRIMARY KEY, username TEXT UNIQUE NOT NULL, password_hash TEXT NOT NULL,
          role TEXT NOT NULL DEFAULT 'user', status TEXT NOT NULL DEFAULT 'active',
          created_at TEXT NOT NULL, last_login_at TEXT);
        CREATE TABLE IF NOT EXISTS sessions(
          token TEXT PRIMARY KEY, user_id INTEGER NOT NULL, expires_at REAL NOT NULL);
        CREATE TABLE IF NOT EXISTS tasks(
          id TEXT PRIMARY KEY, user_id INTEGER NOT NULL, kind TEXT NOT NULL,
          paper_type TEXT NOT NULL, title TEXT, profile_json TEXT, cover_json TEXT,
          status TEXT NOT NULL, progress INTEGER NOT NULL DEFAULT 0, message TEXT,
          files_json TEXT, audit_json TEXT, created_at TEXT NOT NULL,
          started_at TEXT, finished_at TEXT, error TEXT);
        CREATE TABLE IF NOT EXISTS topics(
          id TEXT PRIMARY KEY, user_id INTEGER NOT NULL, payload_json TEXT NOT NULL,
          created_at REAL NOT NULL, expires_at REAL NOT NULL, confirmed_task_id TEXT);
        CREATE TABLE IF NOT EXISTS usage(
          id INTEGER PRIMARY KEY, user_id INTEGER, task_id TEXT, event TEXT, created_at TEXT);
        CREATE INDEX IF NOT EXISTS idx_tasks_user ON tasks(user_id, created_at);
        """)
        if not c.execute("SELECT 1 FROM users WHERE username='admin'").fetchone():
            c.execute("INSERT INTO users(username,password_hash,role,created_at) VALUES(?,?,?,?)",
                      ("admin", hash_password("123456"), "admin", now()))
            print("[WARN] 已创建默认管理员 admin/123456，请上线后立即修改密码")

def hash_password(p: str) -> str:
    salt = secrets.token_bytes(16)
    return "pbkdf2$" + salt.hex() + "$" + hashlib.pbkdf2_hmac("sha256", p.encode(), salt, 180000).hex()

def check_password(p: str, encoded: str) -> bool:
    try:
        _, sh, hh = encoded.split("$", 2)
        got = hashlib.pbkdf2_hmac("sha256", p.encode(), bytes.fromhex(sh), 180000).hex()
        return secrets.compare_digest(got, hh)
    except Exception: return False

def user_from_request(request: Request, admin=False):
    sid = request.cookies.get(COOKIE)
    if not sid: raise HTTPException(401, "请先登录")
    with db() as c:
        r = c.execute("SELECT u.* FROM sessions s JOIN users u ON u.id=s.user_id WHERE s.token=? AND s.expires_at>?", (sid, time.time())).fetchone()
    if not r or r["status"] != "active": raise HTTPException(401, "登录已失效")
    if admin and r["role"] != "admin": raise HTTPException(403, "需要管理员权限")
    return dict(r)

def task_row(r):
    if not r: return None
    d = dict(r)
    for k in ("profile_json", "cover_json", "files_json", "audit_json"):
        if d.get(k):
            try: d[k[:-5] if k.endswith("_json") else k] = json.loads(d[k])
            except Exception: pass
        d.pop(k, None)
    return d

def update_task(tid, **fields):
    allowed = {"status","progress","message","files_json","audit_json","started_at","finished_at","error","title"}
    fields = {k:v for k,v in fields.items() if k in allowed}
    if not fields: return
    with db() as c:
        c.execute("UPDATE tasks SET " + ",".join(f"{k}=?" for k in fields) + " WHERE id=?", (*fields.values(), tid))

def enqueue_existing():
    with db() as c:
        c.execute("UPDATE tasks SET status='error', error='服务重启中断' WHERE status IN ('running','waiting_quota')")
        ids = [r["id"] for r in c.execute("SELECT id FROM tasks WHERE status='queue' ORDER BY created_at")]
    for tid in ids: TASK_Q.put(tid)

def is_quota_error(e):
    s = str(e).lower()
    return "1308" in s or "5小时" in s or "使用上限" in s

def _repair_civil_figure_declarations(txt: str) -> str:
    """补齐土木正文引用但生成器漏报的图表声明；只补确定性标签，不改正文事实。

    2026-09-09 验收教训：LLM 常把"表2-1 标准层主要功能房间一览表"写成孤立
    注行却不产出 <table> 标签；旧逻辑在首个引用前另插通用占位表"表N-M 土木
    工程计算表"，孤立注行原样保留 → 同号表注×2 → 审计"表注编号重复"❌。
    2026-12-14(T8) 内容真实收口：给表"补声明"只能补出
    header="项目,数值" rows="正文已引用项目,详见正文计算" 的空壳——它的字面意思
    就是"这张表没有数据，去正文看"，审计判"表格空占位率过高"，读者拿到的是
    形式主义。正文没有这张表的数据，说明 LLM 本来就产不出它（真有数据它会带
    data 属性）；从散落句子里硬凑，只会把不相干的数值塞进错误的表头，比缺一张表
    更糟。故表一律不注入：孤立表注行删除、正文"见表X-N"改写为纯叙述、[FIGURES]
    自报清单同步删行（自报=实产，否则渲染对账又报"自报缺标签"绕回补表）。
    图仍按原方式补确定性 drawing 声明（图纸图像由渲染端生成/占位，不在本函数）。
    局部工具函数刻意定义在函数内：验收用 AST 只抽本函数单独执行，外部依赖会 NameError。
    """
    import re
    if "土木" not in txt[:3000] and "<drawing" not in txt:
        return txt

    # ---- 局部工具(见上方 docstring 末句) ----
    _SHELL_HINTS = ("详见正文计算", "正文已引用项目", "见正文计算", "详见正文", "同正文")

    def _strip_shell_tables(s: str) -> str:
        """拆掉"没有数据"的表标签：rows/data 只有占位话术，或表头之外全空。

        判据刻意窄到只认占位话术/空载荷：定性对照表(优点/缺点)也是真内容，
        不能因为"没有数字"就删。历史 repair 空壳表也在此一并清除。
        """
        def _one(m):
            tag = m.group(0)
            vals = " ".join(x.group(1) for x in re.finditer(r'(?:rows|data)="([^"]*)"', tag))
            drop = any(h in vals for h in _SHELL_HINTS)
            if not drop and not re.sub(r"[\s,，;；]", "", vals):
                drop = True          # 除表头外一个单元格都没有
            return "" if drop else tag
        return re.sub(r"<table\b[^>]*/>", _one, s)

    def _split_tags(seg: str):
        """正文/标签分段：只改标签外的文字，绝不碰 title/rows 属性里的编号。"""
        return re.split(r"(<[^>]*>)", seg)

    def _rewrite_table_refs(s: str, nums) -> str:
        """把"见表X-N"改写成纯叙述：不补假表，也不写"详见正文"这类空话。

        直接删表号会留下"…配置见表5-1。"(审计=表引用失配)，连"见"一起删又会剩
        "，。"，所以按"见/如/参见+表号[+所示]"整段删，再收标点与行尾悬空的连接词。
        只做减法，不新增任何事实陈述。
        """
        labels = []
        for num in nums:
            mm = re.match(r"\s*(\d{1,2})\s*[-–—]\s*(\d{1,3})\s*$", str(num))
            if mm:
                labels.append((mm.group(1), mm.group(2)))
        if not labels:
            return s

        def _pat(c, n):
            return rf"表\s*{c}\s*[-–—]\s*{n}(?!\d)"

        def _fix(chunk: str) -> str:
            for c, n in labels:
                p = _pat(c, n)
                # ① "见表5-1(所示)" / "如表5-1所示" / "详见表5-1所列" 整段删
                chunk = re.sub(rf"[，、；：]?\s*(?:如|详见|见|参见)\s*{p}\s*(?:所示|所列|中)?",
                               "", chunk)
                # ② 只剩表号的"表5-1所示/所列"
                chunk = re.sub(rf"[，、；：]?\s*{p}\s*(?:所示|所列)", "", chunk)
                # ③ "表5-1中给出了…" → "正文中给出了…"(保留句子骨架，不加新事实)
                chunk = re.sub(rf"{p}\s*中", "正文中", chunk)
                # ④ 兜底 "表5-1给出了…" → "正文给出了…"
                chunk = re.sub(p, "正文", chunk)
            for a, b in (("，。", "。"), ("；。", "。"), ("、。", "。"), ("：。", "。"),
                         ("，；", "；"), ("；，", "；"), ("，，", "，"), ("、，", "，"),
                         ("，、", "、"), ("。。", "。")):
                while a in chunk:
                    chunk = chunk.replace(a, b)
            chunk = re.sub(r"[，、；：]\s*$", "", chunk)          # 行尾悬空标点
            chunk = re.sub(r"(?:参见|详见|见|如)\s*$", "", chunk)  # 行尾悬空连接词
            return chunk

        out = []
        # [FIGURES] 里"表5-1 标题"是自报行，不是正文引用；改它会毁掉清单格式
        for seg in re.split(r"(\[FIGURES\]\s*.*?\[/FIGURES\])", s, flags=re.S):
            if seg.startswith("[FIGURES]"):
                out.append(seg)
                continue
            # 按整段(而不是逐行)改写：删掉注入标签后引用会跨行残留
            # ("…配置见\n\n表5-1。")，逐行处理会把"见"和表号拆开，只剩悬空的"见"。
            parts = _split_tags(seg)
            for i, piece in enumerate(parts):
                if piece.startswith("<"):
                    continue
                if any(re.search(_pat(c, n), piece) for c, n in labels):
                    parts[i] = _fix(piece)
            new = "".join(parts)
            # 只带标点的残行并回上一行，别把句号单独留成一段
            new = re.sub(r"[ \t]*\n[ \t]*\n[ \t]*(?=[。，；：])", "", new)
            new = "\n".join(
                "" if (ln.strip() and not re.search(r"[\u4e00-\u9fa5A-Za-z0-9]", ln)) else ln
                for ln in new.split("\n"))
            out.append(new)
        return "".join(out)

    def _drop_manifest_lines(s: str, nums) -> str:
        """[FIGURES] 自报清单同步删掉被放弃的表：自报=实产。

        不删的话渲染对账会报"自报但无标签"，闸门再走一轮补表，又绕回空壳表。
        """
        want = set()
        for num in nums:
            mm = re.match(r"\s*(\d{1,2})\s*[-–—]\s*(\d{1,3})\s*$", str(num))
            if mm:
                want.add(f"{int(mm.group(1))}-{int(mm.group(2))}")
        if not want:
            return s

        def _blk(m):
            keep = []
            for ln in m.group(2).split("\n"):
                mm = re.match(r"^\s*表\s*(\d{1,2})\s*[-–—]\s*(\d{1,3})\s", ln)
                if mm and f"{int(mm.group(1))}-{int(mm.group(2))}" in want:
                    continue
                keep.append(ln)
            return m.group(1) + "\n".join(keep) + m.group(3)
        return re.sub(r"(\[FIGURES\])(.*?)(\[/FIGURES\])", _blk, s, flags=re.S)

    # 清理旧版本追加的自描述补丁，避免历史正文在重试时累积双重编号。
    txt = re.sub(r'<drawing[^>]*id="repair-[^"]+"[^>]*/>', "", txt)
    txt = re.sub(r'<table[^>]*id="repair-[^"]+"[^>]*/>', "", txt)
    txt = _strip_shell_tables(txt)
    declared = set(re.findall(r'<drawing[^>]*title=["\']图(\d+-\d+)', txt))
    declared_tables = set(re.findall(r'<table[^>]*title=["\']表(\d+-\d+)', txt))

    def _table_exists(num: str) -> bool:
        """该编号的表到底有没有产出。三种情况都算"有"：
        ① 标签标题带编号(declared_tables)；② 标题里含该编号；③ 标签标题与
        [FIGURES] 自报清单里"表C-N 标题"的标题部分一致(渲染端会补编号)。
        判"有"必须保守：删掉一张真表的正文引用，会留下无人引用的孤儿表；
        而多留一条引用只是 warn，闸门还能补。"""
        if num in declared_tables:
            return True
        mm = re.match(r"(\d+)-(\d+)$", str(num))
        if not mm:
            return False
        if re.search(rf'<table\b[^>]*title="[^"]*?(?<!\d){mm.group(1)}\s*[-–—]\s*{mm.group(2)}(?!\d)',
                     txt):
            return True
        want = re.sub(r"\s+", "", manifest_titles.get(f"表{num}") or "")
        if not want:
            return False
        for tm in re.finditer(r'<table\b[^>]*title="([^"]*)"', txt):
            got = re.sub(r"\s+", "", tm.group(1))
            if got and (got == want or got.endswith(want) or want.endswith(got)):
                return True
        return False

    # [FIGURES]自报清单在渲染时整块剥离(core.py 0908修复)，绝不能把标签转进去；
    # 但它是"真实标题"的矿藏——插入补齐标签时优先用清单里的原名，不再用通用占位名。
    manifest_titles = {}   # "图1-1" -> "建筑效果示意图"
    for blk in re.findall(r'\[FIGURES\]\s*(.*?)\[/FIGURES\]', txt, re.S):
        for ln in blk.split("\n"):
            m = re.match(r"^\s*([图表])\s*(\d{1,2}-\d{1,3})\s+(\S.{1,38}\S)\s*$", ln.strip())
            if m:
                manifest_titles[f"{m.group(1)}{m.group(2)}"] = m.group(3)

    # --- 正文孤立注行治理(仅正文；[FIGURES]清单块内的不算) ---
    cap_re = re.compile(r'^([图表])\s*(\d{1,2}-\d{1,3})\s+(\S.{1,38}\S)\s*$')
    ref_sent = re.compile(r'显示|如下|所示|可知|可以看出|列出|给出|反映了|表明|中可')
    masked = re.sub(r'\[FIGURES\]\s*.*?\[/FIGURES\]', lambda m: "\n" * m.group(0).count("\n"), txt, flags=re.S)
    lines = masked.split("\n")   # 与txt行号对齐(用空行占位保持行号)
    converted = []
    drop_idx = set()
    dropped_tables = set()   # 正文无数据可支撑、就地放弃的表号(引用/自报清单稍后同步清)
    for i, ln in enumerate(lines):
        s = ln.strip()
        if not s or s.startswith("<") or s.endswith(("。", "，", "；", "：", "！", "？")):
            continue
        m = cap_re.match(s)
        if not m or ref_sent.search(s):
            continue
        kind, num, title_body = m.group(1), m.group(2), m.group(3)
        declared_set = declared if kind == "图" else declared_tables
        if num in declared_set:
            drop_idx.add(i)          # 重复注行：已声明同号标签，标签渲染自带注
        elif kind == "表":
            # 表注行背后没有数据：删注行，不补假表(T8 判据: 宁可少一张表)
            drop_idx.add(i)
            if not _table_exists(num):
                dropped_tables.add(num)
        else:
            converted.append((i, kind, num, f"{kind}{num} {title_body}"))
            declared_set.add(num)
    next_id = 100
    for i, kind, num, real_title in converted:
        lines[i] = (f'<drawing id="repair-{next_id}" type="civil" title="{real_title}" '
                    f'description="根据正文孤立注行补齐图纸声明；具体工程参数沿用正文已确立值。"/>')
        next_id += 1
    for i in drop_idx:
        # 旧版本只 add 索引却没有清行，"重复注行删除/孤立注行转标签"的后半句从未生效
        lines[i] = ""
    if drop_idx or converted:
        txt = "\n".join(lines)

    # 以正文引用为准，自动发现本批次缺失的任意章节式图/表声明。
    # 插入位置必须避开[FIGURES]清单块(渲染时整块剥离，标签插进去=白插)。
    _fig_spans = [m.span() for m in re.finditer(r'\[FIGURES\]\s*.*?\[/FIGURES\]', txt, re.S)]
    def _first_ref_pos(kind_char: str, num: str):
        for m in re.finditer(rf'{kind_char}\s*{re.escape(num)}', txt):
            if any(a <= m.start() < b for a, b in _fig_spans):
                continue
            return m.start()
        return None
    ref_figs = set(re.findall(r'(?<![简插附纸样意标流路线效])图\s*(\d+-\d+)', txt))
    ref_tables = set(re.findall(r'表\s*(\d+-\d+)', txt))
    def _title_for(kind_char: str, num: str) -> str:
        real = manifest_titles.get(f"{kind_char}{num}")
        return f"{kind_char}{num} {real}" if real else f"{kind_char}{num} 土木工程{'示意图' if kind_char == '图' else '计算表'}"
    missing_figs = [(num, _title_for("图", num)) for num in sorted(ref_figs) if num not in declared]
    # 表不再补声明：正文引用了但没有任何 <table>，等于该表所需数据在正文里根本不存在，
    # 补出来的只能是"详见正文计算"式空壳。这些表号转成"放弃"，正文引用随后改写。
    dropped_tables |= {num for num in sorted(ref_tables)
                       if num not in declared_tables and not _table_exists(num)}
    # 标签必须插在对应正文引用之前，不能统一追加到文末；否则 registry 会把它归到末章。
    inserts = []
    for num, title in missing_figs:
        tag = f'<drawing id="repair-{next_id}" type="civil" title="{title}" description="根据正文已引用的{title}补齐图纸声明；具体工程参数沿用正文已确立值。"/>\n'
        pos = _first_ref_pos("图", num)
        if pos is not None: inserts.append((pos, tag))
        next_id += 1
    for pos, tag in sorted(inserts, reverse=True):
        txt = txt[:pos] + tag + txt[pos:]
    if dropped_tables:
        # 先删自报行再改正文引用：顺序反了会把清单行当正文引用改写成"正文 标题"
        txt = _drop_manifest_lines(txt, dropped_tables)
        txt = _rewrite_table_refs(txt, dropped_tables)
        print(f"  [土木修复] 正文无数据可支撑，不补表 {sorted(dropped_tables)}："
              f"已删表注行/正文引用/自报清单行")
    return txt

_CIVIL_CANON_REFS = [
    "中华人民共和国住房和城乡建设部. 混凝土结构设计规范: GB 50010—2010[S]. 北京: 中国建筑工业出版社, 2011.",
    "中华人民共和国住房和城乡建设部. 建筑抗震设计规范: GB 50011—2010[S]. 北京: 中国建筑工业出版社, 2010.",
    "中华人民共和国住房和城乡建设部. 建筑结构荷载规范: GB 50009—2012[S]. 北京: 中国建筑工业出版社, 2012.",
    "中华人民共和国住房和城乡建设部. 建筑地基基础设计规范: GB 50007—2011[S]. 北京: 中国建筑工业出版社, 2012.",
    "中华人民共和国住房和城乡建设部. 建筑设计防火规范: GB 50016—2014(2018年版)[S]. 北京: 中国建筑工业出版社, 2015.",
    "中华人民共和国住房和城乡建设部. 混凝土结构工程施工质量验收规范: GB 50204—2015[S]. 北京: 中国建筑工业出版社, 2015.",
    "中华人民共和国住房和城乡建设部. 建筑工程施工质量验收统一标准: GB 50300—2013[S]. 北京: 中国建筑工业出版社, 2014.",
    "中华人民共和国住房和城乡建设部. 建筑施工安全检查标准: JGJ 59—2011[S]. 北京: 中国建筑工业出版社, 2011.",
    "中华人民共和国住房和城乡建设部. 建筑施工组织设计规范: GB/T 50502—2009[S]. 北京: 中国建筑工业出版社, 2009.",
    "中华人民共和国住房和城乡建设部. 高层建筑混凝土结构技术规程: JGJ 3—2010[S]. 北京: 中国建筑工业出版社, 2011.",
    "中华人民共和国住房和城乡建设部. 建筑制图标准: GB/T 50105—2010[S]. 北京: 中国建筑工业出版社, 2010.",
    "中华人民共和国住房和城乡建设部. 工程结构通用规范: GB 55001—2021[S]. 北京: 中国建筑工业出版社, 2021.",
]


def _ensure_civil_references(txt: str) -> str:
    """LLM偶尔漏写参考文献章(2026-09-09验收: refs=0)。确定性兜底：不足10条时
    补真实土木规范清单(皆为现行国家/行业标准，土木论文通用引用，不属编造)。"""
    import re
    m = re.search(r"参考文献\s*\n((?:\[?\d+\]?[^\n]+\n?)+)", txt)
    existing = []
    if m:
        existing = re.findall(r"^\s*\[?\s*(\d+)\s*\]?\.?\s*\S[^\n]*$", m.group(1), re.M)
    if len(existing) >= 10:
        return txt
    # 去掉空壳参考文献段(有标题没条目)，重建整段
    txt = re.sub(r"\n?参考文献\s*\n(?:\[?\d+\]?[^\n]*\n?)*$", "\n", txt)
    add = _CIVIL_CANON_REFS[: max(0, 12 - len(existing))]
    block = "\n参考文献\n" + "\n".join(f"[{i+1}] {r}" for i, r in enumerate(add)) + "\n"
    return txt.rstrip("\n") + "\n" + block


def _similar(a: str, b: str) -> bool:
    """标题近似判定：完全一致或一方为另一方前缀(≥4字)。"""
    if a == b:
        return True
    return len(a) >= 4 and len(b) >= 4 and (a.startswith(b) or b.startswith(a))


def _normalize_civil_numbering(txt: str) -> str:
    """图表编号治理(2026-09-09验收两起)：
    ① LLM偶发同号双标签(表3-2×2同标题) → 标题基本相同删后者；
    ② 章内跳号(图3-[1,3]) → 就地压实：第k个标签改为图C-k，标签标题与正文引用
       同步改写。只把编号往下压(k≤原号)，按目标号升序应用避免连锁错写。"""
    import re
    for kind, tag_re in (("图", r'<drawing[^>]*title="图\s*(\d+)-(\d+)[^"]*"[^>]*/>'),
                         ("表", r'<table[^>]*title="表\s*(\d+)-(\d+)[^"]*"[^>]*/>')):
        tags = [(m.start(), m.end(), int(m.group(1)), int(m.group(2)), m.group(0)) for m in re.finditer(tag_re, txt)]
        if not tags:
            continue
        # ① 同号近似同标题去重(保留先出现的)
        seen = {}
        drop_spans = []
        for st, en, c, n, raw in tags:
            title = re.search(r'title="([^"]*)"', raw).group(1)
            norm = re.sub(r"\s+", "", title.split(" ", 1)[-1])
            key = (c, n)
            if key in seen and _similar(seen[key], norm):
                drop_spans.append((st, en))
            else:
                seen[key] = norm
        for st, en in sorted(drop_spans, reverse=True):
            txt = txt[:st] + txt[en:]
        tags = [(m.start(), m.end(), int(m.group(1)), int(m.group(2))) for m in re.finditer(tag_re, txt)]
        # ② 章内压实映射(仅变更项)
        by_ch = {}
        for st, en, c, n in tags:
            by_ch.setdefault(c, []).append(n)
        mapping = []   # (old_n, new_n, c) 需要改的
        for c, nums in by_ch.items():
            if sorted(nums) == list(range(1, len(nums) + 1)) and len(set(nums)) == len(nums):
                continue
            ordered = sorted(nums)
            for k, old in enumerate(ordered, 1):
                if k != old:
                    mapping.append((old, k, c))
        # 目标号升序应用；同章内目标号互不相同且≤未处理原号，无连锁错写
        for old, new, c in sorted(mapping, key=lambda x: (x[2], x[1])):
            pat = re.compile(rf"{kind}\s*{c}\s*-\s*{old}(?![\d])")
            txt = pat.sub(f"{kind}{c}-{new}", txt)
    return txt

def run_generation(tid, profile, ptype, cover):
    folder = OUT / str(profile.get("user_id", "0")) / tid; folder.mkdir(parents=True, exist_ok=True)
    def progress(msg, pct): update_task(tid, message=msg, progress=int(pct))
    quote = {}  # 渲染子进程回报的生图额度告警（要并进 audit_json）

    def delivered_text(gate_obj, docx_path, fallback):
        """交付 txt 的唯一真相源：docx 实际排版用的那份文本(core 落的 .rendered.txt)。

        闸门返回的 txt_path 正常就是这份文本的副本；但"闸门跑过"不等于"渲染成功"
        ——超时或子进程失败时它只是修复草稿，可能还带 {FIG:}/{TAB:} 占位符。
        直接下发就成了"txt 是草稿、docx 是成品"的不同源交付，故优先读 docx 旁的
        .rendered.txt，读不到才退回闸门修复稿，最后才是本轮生成稿。
        """
        for cand in (str(docx_path) + ".rendered.txt",
                     str((gate_obj or {}).get("txt_path") or "")):
            try:
                if cand and os.path.isfile(cand):
                    with open(cand, encoding="utf-8") as f:
                        txt_cand = f.read()
                    if txt_cand.strip():
                        return txt_cand
            except OSError:
                continue
        return (gate_obj or {}).get("txt") or fallback

    def render_in_subprocess(txt_file, docx_file, paper_type, cover_info, drawing_folder, cb):
        """渲染仍走独立子进程：3.8G 小机上渲染峰值不能留在生成进程里。

        质量闸门每修一轮都要重渲染，所以这里是"一次调用一个子进程、用完即退"，
        绝不在渲染进程内部再 fork——进程模型与原来保持一致，只是调用次数变多。
        """
        spec = folder / "render_spec.json"
        spec.write_text(json.dumps({"txt": str(txt_file), "docx": str(docx_file),
                                    "ptype": paper_type,
                                    "cover": cover_info if paper_type == "法学" else None},
                                   ensure_ascii=False), encoding="utf-8")
        proc = subprocess.Popen([sys.executable, str(ROOT / "render_task.py"), str(spec)],
                                cwd=str(ROOT), stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)
        # 渲染挂死兜底：质量闸门的单轮超时是"软截止"（不能在步骤中途杀线程），
        # 真正能兜住 LibreOffice/matplotlib 卡死的只有子进程。
        # 2026-12-14 实测修正：固定 180 秒会误杀设计/机械/土木论文 —— 它们要调
        # 外部生图 API（单张约 60 秒，5 张就是 5 分钟），子进程被 SIGKILL(rc=-9)
        # 表现为"渲染失败"，用户拿到的是生成失败而不是论文。改为按图纸数量估算：
        # 每张图 90 秒 + 排版固定 120 秒，下限 300 秒。
        _n_draw = 0
        try:
            _t = Path(txt_file).read_text(encoding="utf-8", errors="ignore")
            _n_draw = _t.count("<drawing") + _t.count("<graphic")
        except OSError:
            pass
        _render_timeout = max(300, 120 + 90 * _n_draw)
        killer = threading.Timer(_render_timeout, proc.kill)
        killer.start()
        tail = []  # 子进程的非 JSON 输出（traceback），失败时带进报错便于定位
        for line in proc.stdout:
            line = (line or "").rstrip()
            parsed = False
            try:
                event = json.loads(line)
                parsed = True
                if event.get("message"):
                    cb(event["message"], event.get("progress", 90))
                if event.get("done"):
                    done_audit = event.get("audit") or {}
                    if done_audit.get("image_quota_exhausted"):
                        quote["image_quota_exhausted"] = done_audit["image_quota_exhausted"]
            except Exception:
                pass
            if not parsed and line:
                tail = (tail + [line])[-3:]
        try:
            rc = proc.wait()
        finally:
            killer.cancel()
        if rc != 0:
            detail = " | ".join(tail)[-300:]
            raise RuntimeError(f"独立渲染进程失败(rc={rc})" + (f"：{detail}" if detail else ""))
        if not Path(docx_file).exists():
            raise RuntimeError("独立渲染进程未产出 docx")
    update_task(tid, status="running", started_at=now(), message="开始生成", progress=1)
    try:
        txt = generate(profile, ptype, progress)
        if ptype == "土木":
            txt = _repair_civil_figure_declarations(txt)
            txt = _normalize_civil_numbering(txt)
            txt = _ensure_civil_references(txt)
        txtpath = folder / "00_完整论文.txt"; txtpath.write_text(txt, encoding="utf-8")
        docx = folder / "论文终稿.docx"
        # 审计不过先修复再交付：闸门内部完成 审计→修复→重渲染→复审，
        # 只有最终仍不通过才落到 blocked_quality（现场文件保留、成品不给下载）。
        gate = quality_gate.audit_and_repair_until_pass(
            str(txtpath), str(docx), ptype, cover=cover,
            max_rounds=3, update=progress, render_fn=render_in_subprocess)
        audit = gate.get("audit") or {}
        audit.update({"rounds": gate.get("rounds", 0),
                      "repaired": gate.get("repaired") or [],
                      "unrepairable": gate.get("unrepairable") or [],
                      "final_problems": gate.get("final_problems") or []})
        audit.setdefault("checked", {})
        if quote.get("image_quota_exhausted"):
            audit["image_quota_exhausted"] = quote["image_quota_exhausted"]
        # 交付的 txt 必须与 docx 同源：以 docx 实际排版用的文本(.rendered.txt)为准，
        # 回写正本 00_完整论文.txt。闸门修复稿只作兜底(见 delivered_text)。
        if gate.get("passed"):
            try:
                txt = delivered_text(gate, docx, txt)
                txtpath.write_text(txt, encoding="utf-8")
                # 同源自检：成品 txt 不该再有图表占位符，有就说明 docx 与 txt 不是同一版
                if "{FIG:" in txt or "{TAB:" in txt:
                    print("[WARN] 交付 txt 仍含图表占位符，与 docx 可能不同源")
            except OSError as exc:
                print(f"[WARN] 修复后正文回写失败: {exc}")
        if ptype == "法学":
            cases = profile.get("cluster") or ([profile.get("case")] if profile.get("case") else [])
            audit["law"] = law_audit(txt, cases)
        if not gate.get("passed"):
            problems = "；".join(str(p.get("detail")) for p in (gate.get("final_problems") or [])[:6]) \
                or str(gate.get("verdict"))
            reasons = "；".join(f"{u.get('detail')}：{u.get('reason')}"
                               for u in (gate.get("unrepairable") or [])[:6])
            # 渲染失败是基础设施故障（不是"质量不达标"），仍然落到 error；
            # 其余未通过才是 blocked_quality（质量未通过）。
            if any(str(p.get("detail") or "").startswith("渲染失败")
                   for p in (gate.get("final_problems") or [])):
                update_task(tid, status="error", progress=100,
                            message=f"生成失败：{problems}",
                            error=reasons or "渲染未通过，已保留现场文件",
                            audit_json=json.dumps(audit, ensure_ascii=False), finished_at=now())
                return
            # 现场文件（txt/docx/渲染回执）都留在 folder 供排查；但 files_json 不放成品，
            # 否则用户能下载到未通过质量闸门的 docx。
            update_task(tid, status=STATUS_BLOCKED_QUALITY, progress=100,
                        message=f"质量检查未通过：{problems}",
                        error=reasons or "质量检查未通过，且没有可自动修复的项",
                        audit_json=json.dumps(audit, ensure_ascii=False), finished_at=now())
            return
        files = [str(txtpath.relative_to(folder)), str(docx.relative_to(folder))]
        n_fixed = len(gate.get("repaired") or [])
        msg = "生成完成，审计已完成"
        if gate.get("rounds"):
            msg += f"（修复{gate.get('rounds')}轮，自动修复{n_fixed}项）"
        update_task(tid, status="done", progress=100, message=msg,
                    files_json=json.dumps(files, ensure_ascii=False),
                    audit_json=json.dumps(audit, ensure_ascii=False), finished_at=now())
    except Exception as e:
        if is_quota_error(e):
            update_task(tid, status="waiting_quota", message="百炼配额达到5小时上限，等待重置后重试", error=str(e))
            time.sleep(900)
            TASK_Q.put(tid)
        else:
            update_task(tid, status="error", message="生成失败", error=str(e), finished_at=now())

def worker():
    while True:
        tid = TASK_Q.get()
        if tid is STOP: return
        try:
            with db() as c: r = c.execute("SELECT * FROM tasks WHERE id=?", (tid,)).fetchone()
            if not r or r["status"] not in ("queue", "waiting_quota"): continue
            profile = json.loads(r["profile_json"]); profile["user_id"] = r["user_id"]
            run_generation(tid, profile, r["paper_type"], json.loads(r["cover_json"] or "{}"))
        finally: TASK_Q.task_done()

_START_LOCK = threading.Lock()   # start_task查-插竞态防护(全局单任务规则)

def start_task(user_id, ptype, profile, cover=None, title=""):
    with _START_LOCK, db() as c:
        # 全局单任务：3.8G小机不能并行生成（曾因并行峰值叠加触发OOM）。
        # 任何用户的任务进行中，新提交一律提示等待。(2026-09-09用户要求)
        active = c.execute("SELECT paper_type, progress, message FROM tasks WHERE status IN ('queue','running','waiting_quota') ORDER BY created_at LIMIT 1").fetchone()
        if active:
            raise HTTPException(409, f"当前有任务正在生成中（{active['paper_type']} {active['progress']}%），请等待完成后再提交")
        tid = uuid.uuid4().hex
        c.execute("INSERT INTO tasks(id,user_id,kind,paper_type,title,profile_json,cover_json,status,message,created_at) VALUES(?,?,?,?,?,?,?,?,?,?)",
                  (tid,user_id,"generate",ptype,title,json.dumps(profile,ensure_ascii=False),json.dumps(cover or {},ensure_ascii=False),"queue","排队中",now()))
        c.execute("INSERT INTO usage(user_id,task_id,event,created_at) VALUES(?,?,?,?)", (user_id,tid,"generate",now()))
    TASK_Q.put(tid); return tid

class Credentials(BaseModel): username: str; password: str
class GenerateRequest(BaseModel):
    type: str = "管理"; profile: dict = {}; cover: dict = {}
class ProfileRequest(BaseModel):
    type: str = "管理"; title: str = ""; target: str = ""; major: str = ""; context: str = ""
class TopicRequest(BaseModel): mode: str = "mix"; domain: str = ""
class ConfirmRequest(BaseModel):
    topic_id: str
    index: int = 0
    cover: dict = {}

@app.on_event("startup")
def startup():
    init_db(); enqueue_existing(); threading.Thread(target=worker, daemon=True, name="thesis-worker").start()

@app.post("/api/register")
def register(x: Credentials):
    if not (3 <= len(x.username) <= 32) or len(x.password) < 6: raise HTTPException(400,"用户名3-32字符，密码至少6位")
    try:
        with db() as c: c.execute("INSERT INTO users(username,password_hash,created_at) VALUES(?,?,?)", (x.username,hash_password(x.password),now()))
    except sqlite3.IntegrityError: raise HTTPException(409,"用户名已存在")
    return {"ok": True}

@app.post("/api/login")
def login(x: Credentials):
    with db() as c: r=c.execute("SELECT * FROM users WHERE username=?",(x.username,)).fetchone()
    if not r or r["status"] != "active" or not check_password(x.password,r["password_hash"]): raise HTTPException(401,"用户名或密码错误")
    token=secrets.token_urlsafe(32)
    with db() as c:
        c.execute("INSERT INTO sessions VALUES(?,?,?)",(token,r["id"],time.time()+7*86400)); c.execute("UPDATE users SET last_login_at=? WHERE id=?",(now(),r["id"]))
    from fastapi.responses import JSONResponse
    out=JSONResponse({"ok":True,"username":r["username"],"role":r["role"]}); out.set_cookie(COOKIE,token,max_age=7*86400,httponly=True,samesite="lax"); return out

@app.post("/api/logout")
def logout(request: Request):
    sid=request.cookies.get(COOKIE)
    if sid:
        with db() as c: c.execute("DELETE FROM sessions WHERE token=?",(sid,))
    from fastapi.responses import JSONResponse
    out=JSONResponse({"ok":True}); out.delete_cookie(COOKIE); return out

@app.get("/health")
def health():
    return {"ok": True, "service": "thesis-web-v2"}

@app.get("/api/me")
def me(request: Request):
    u=user_from_request(request); return {"id":u["id"],"username":u["username"],"role":u["role"]}

@app.get("/api/law/domains")
def law_domains(request: Request):
    user_from_request(request)
    counts={}
    for x in caselib.load_library():
        if x.get("verified"):
            d=x.get("领域") or x.get("domain") or "其他"; counts[d]=counts.get(d,0)+1
    return {"domains":[{"name":k,"count":v} for k,v in sorted(counts.items(),key=lambda z:-z[1])]}

def topic_candidate(kind, domain, lib, offset=0):
    verified=[x for x in lib if x.get("verified") and (not domain or domain in str(x.get("领域",x.get("domain",""))))]
    if kind == "T1":
        if not verified: verified=[x for x in lib if x.get("verified")]
        case=verified[offset % len(verified)]; title=polish_title(case)
        return {"law_type":"T1","title":title,"domain":case.get("领域",""),"cases":[case],"case_names":[case.get("名称","")]}
    domains=[domain] if domain else list({str(x.get("领域","")) for x in lib if x.get("verified") and x.get("领域")})
    d=domains[offset % len(domains)] if domains else ""
    cluster=caselib.cluster(d,n=4,rotate=offset) if d else []
    if len(cluster)<3: raise HTTPException(400,"所选领域没有足够的 verified 案例")
    return {"law_type":"T2","title":polish_title_t2(cluster,d),"domain":d,"cases":cluster,"case_names":[x.get("名称","") for x in cluster]}

@app.post("/api/law/topics")
def law_topics(x: TopicRequest, request: Request):
    u=user_from_request(request); lib=caselib.load_library(); kinds=["T1","T1","T2"] if x.mode=="mix" else [x.mode]*3
    arr=[topic_candidate(k,x.domain,lib,i) for i,k in enumerate(kinds)]
    tid=uuid.uuid4().hex
    with db() as c: c.execute("INSERT INTO topics VALUES(?,?,?,?,?,NULL)",(tid,u["id"],json.dumps(arr,ensure_ascii=False),time.time(),time.time()+900))
    return {"topic_id":tid,"topics":[{k:v for k,v in a.items() if k not in ("cases",)} for a in arr]}

@app.post("/api/law/topics/refresh")
def law_topics_refresh(x: TopicRequest, request: Request):
    # 候选批次有15分钟有效期；刷新直接生成新的批次并由前端替换旧批次。
    return law_topics(x, request)

@app.post("/api/law/confirm")
def law_confirm(x: ConfirmRequest, request: Request):
    u=user_from_request(request)
    with db() as c: r=c.execute("SELECT * FROM topics WHERE id=? AND user_id=? AND expires_at>?",(x.topic_id,u["id"],time.time())).fetchone()
    if not r: raise HTTPException(404,"题目已过期，请重新出题")
    arr=json.loads(r["payload_json"])
    if not (0 <= x.index < len(arr)): raise HTTPException(400,"候选题目序号无效")
    chosen=arr[x.index]
    # topic_id 对应一批候选；确认时锁定选中的案例与题目
    profile={"title":chosen["title"],"law_type":chosen["law_type"],"domain":chosen.get("domain","")}
    if chosen["law_type"]=="T1": profile["case"]=chosen["cases"][0]
    else: profile["cluster"]=chosen["cases"]
    cover={"title":chosen["title"],"name":x.cover.get("name",u["username"]),"student_id":x.cover.get("student_id",""),"major":"法学","level":x.cover.get("level","本科"),"advisor":x.cover.get("advisor",""),"year":x.cover.get("year",str(datetime.now().year)),"month":x.cover.get("month",str(datetime.now().month)),"day":x.cover.get("day","")}
    tid=start_task(u["id"],"法学",profile,cover,chosen["title"])
    with db() as c: c.execute("UPDATE topics SET confirmed_task_id=? WHERE id=?",(tid,x.topic_id))
    return {"task_id":tid,"title":chosen["title"]}

@app.post("/api/profile")
def make_profile(x: ProfileRequest, request: Request):
    user_from_request(request)
    if x.type not in ("管理", "设计", "机械", "土木"):
        raise HTTPException(400, "画像接口支持管理、设计、机械、土木")
    p = generate_profile(x.type, x.title, x.target, x.major, x.context)
    if not p.get("core_problems"): p["core_problems"] = ["待补充研究问题"]
    return p

@app.post("/api/start_gen")
def start_gen(x: GenerateRequest, request: Request):
    u=user_from_request(request)
    if x.type not in ("管理","设计","机械","土木"): raise HTTPException(400,"该接口支持管理、设计、机械、土木；法学请使用出题确认")
    tid=start_task(u["id"],x.type,x.profile,x.cover,x.profile.get("title","")); return {"task_id":tid,"status":"queue"}

@app.get("/api/system/status")
def system_status(request: Request):
    user_from_request(request)
    with db() as c:
        r = c.execute("SELECT paper_type,progress,message FROM tasks WHERE status IN ('queue','running','waiting_quota') ORDER BY created_at LIMIT 1").fetchone()
    if not r: return {"busy": False}
    return {"busy": True, "paper_type": r["paper_type"], "message": "当前有任务正在生成"}

@app.get("/api/status/{tid}")
def status(tid: str, request: Request):
    u=user_from_request(request)
    with db() as c:r=c.execute("SELECT * FROM tasks WHERE id=? AND user_id=?",(tid,u["id"])).fetchone()
    if not r: raise HTTPException(404,"任务不存在")
    return task_row(r)

@app.get("/api/tasks")
def my_tasks(request: Request):
    u=user_from_request(request)
    with db() as c: rows=c.execute("SELECT * FROM tasks WHERE user_id=? ORDER BY created_at DESC LIMIT 50",(u["id"],)).fetchall()
    return {"tasks":[task_row(x) for x in rows]}

@app.get("/download/{tid}/{filename}")
def download(tid: str, filename: str, request: Request):
    u=user_from_request(request)
    with db() as c:r=c.execute("SELECT * FROM tasks WHERE id=? AND (user_id=? OR ?='admin')",(tid,u["id"],u["role"])).fetchone()
    if not r: raise HTTPException(404,"任务不存在")
    base=(OUT/str(r["user_id"])/tid).resolve(); path=(base/filename).resolve()
    if base not in path.parents or not path.exists(): raise HTTPException(404,"文件不存在")
    return FileResponse(path,filename=path.name)

@app.get("/api/admin/users")
def admin_users(request: Request):
    user_from_request(request,True)
    with db() as c: rows=c.execute("SELECT u.id,u.username,u.role,u.status,u.created_at,u.last_login_at,COUNT(t.id) tasks FROM users u LEFT JOIN tasks t ON t.user_id=u.id GROUP BY u.id ORDER BY u.id").fetchall()
    return {"users":[dict(x) for x in rows]}

class UserStatusRequest(BaseModel):
    status: str

@app.post("/api/admin/users/{user_id}/status")
def admin_user_status(user_id: int, x: UserStatusRequest, request: Request):
    user_from_request(request, True)
    if x.status not in ("active", "disabled"): raise HTTPException(400, "状态只能是 active 或 disabled")
    with db() as c:
        if not c.execute("SELECT 1 FROM users WHERE id=?", (user_id,)).fetchone(): raise HTTPException(404, "用户不存在")
        c.execute("UPDATE users SET status=? WHERE id=?", (x.status, user_id))
        if x.status == "disabled": c.execute("DELETE FROM sessions WHERE user_id=?", (user_id,))
    return {"ok": True, "user_id": user_id, "status": x.status}

@app.get("/api/admin/tasks")
def admin_tasks(request: Request):
    user_from_request(request,True)
    with db() as c: rows=c.execute("SELECT t.*,u.username FROM tasks t JOIN users u ON u.id=t.user_id ORDER BY t.created_at DESC LIMIT 500").fetchall()
    return {"tasks":[task_row(x) for x in rows]}

@app.get("/api/admin/stats")
def admin_stats(request: Request):
    user_from_request(request,True)
    with db() as c:
        total=c.execute("SELECT COUNT(*) n FROM users").fetchone()["n"]; tasks=c.execute("SELECT COUNT(*) n FROM tasks").fetchone()["n"]
        by=[dict(x) for x in c.execute("SELECT paper_type,COUNT(*) count FROM tasks GROUP BY paper_type")]
        q=c.execute("SELECT COUNT(*) n FROM tasks WHERE status IN ('queue','running','waiting_quota')").fetchone()["n"]
    return {"users":total,"tasks":tasks,"by_type":by,"queue":q}

def page(request: Request, page_name: str, **context):
    return templates.TemplateResponse(request=request, name="base.html", context={"page": page_name, **context})

@app.get("/", response_class=HTMLResponse)
def home(request: Request): return page(request, "dashboard")
@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request): return page(request, "login", title="登录 · 知稿")
@app.get("/create/law", response_class=HTMLResponse)
@app.get("/law", response_class=HTMLResponse)
def law_page(request: Request): return page(request, "law", title="创建法学论文 · 知稿")
@app.get("/create/{paper_type}", response_class=HTMLResponse)
def create_page(paper_type: str, request: Request): return page(request, "create", paper_type=paper_type, title="创建论文 · 知稿")
@app.get("/tasks", response_class=HTMLResponse)
def tasks_page(request: Request): return page(request, "tasks", title="我的任务 · 知稿")
@app.get("/tasks/{task_id}", response_class=HTMLResponse)
def task_page(task_id: str, request: Request): return page(request, "task", task_id=task_id, title="任务详情 · 知稿")
@app.get("/admin", response_class=HTMLResponse)
def admin_page(request: Request): return page(request, "admin", title="管理控制台 · 知稿")

PAGE = r'''<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>论文生成系统</title><style>body{font-family:Arial,"Microsoft Yahei";max-width:980px;margin:30px auto;padding:0 18px;color:#243247}nav{display:flex;gap:16px;margin-bottom:24px}button,a{padding:9px 14px;border:0;border-radius:6px;background:#2563eb;color:white;text-decoration:none;cursor:pointer}input,select,textarea{display:block;width:100%;padding:9px;margin:6px 0 12px;box-sizing:border-box}section{background:#f8fafc;border:1px solid #dbe3ee;border-radius:10px;padding:18px;margin:14px 0}.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px}.major{min-height:100px;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:8px;font-size:28px}.major strong{font-size:17px}.card{padding:20px;border-radius:9px;background:white;border:1px solid #dbe3ee}.muted{color:#64748b}.err{color:#b91c1c}.warn{color:#92400e;background:#fef3c7;padding:8px;border-radius:6px}.ok{color:#047857;white-space:pre-wrap}.task{background:white;border:1px solid #dbe3ee;border-radius:9px;padding:14px;margin:10px 0}.task-head{display:flex;justify-content:space-between}.task-title{color:#475569}.badge{padding:3px 9px;border-radius:12px;background:#e2e8f0;font-size:13px}.badge.done{background:#dcfce7;color:#166534}.badge.error{background:#fee2e2;color:#991b1b}.badge.running{background:#dbeafe;color:#1d4ed8}.progress{height:8px;background:#e2e8f0;border-radius:6px;overflow:hidden}.progress i{display:block;height:100%;background:#2563eb}.downloads{margin:10px 0}.download{display:inline-block;margin-right:8px;font-size:13px}</style></head><body><nav><a href="/">工作台</a><a href="/law">法学智能出题</a><a href="/admin">管理端</a><button onclick="logout()">退出</button></nav><div id="app"></div><script>
const $=id=>document.getElementById(id), api=async(u,o={})=>{let r=await fetch(u,{credentials:'include',...o});let d=await r.json().catch(()=>({}));if(!r.ok)throw Error(d.detail||'请求失败');return d};
async function logout(){await api('/api/logout',{method:'POST'});location='/login'}
function login(){ $('app').innerHTML='<section><h2>登录 / 注册</h2><input id="un" placeholder="用户名"><input id="pw" type="password" placeholder="密码"><button onclick="doLogin()">登录</button> <button onclick="doReg()">注册</button><p id="msg"></p></section>' }
async function doLogin(){try{let d=await api('/api/login',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({username:un.value,password:pw.value})});location='/'}catch(e){msg.textContent=e.message;msg.className='err'}}
async function doReg(){try{await api('/api/register',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({username:un.value,password:pw.value})});msg.textContent='注册成功，请登录'}catch(e){msg.textContent=e.message;msg.className='err'}}
function esc(s){return String(s??'').replace(/[&<>\"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',"'":'&#39;'}[c]))}
function statusText(t){let m={queue:'等待生成',running:'正在生成',waiting_quota:'等待模型额度恢复',done:'已完成',error:'生成失败',interrupted:'已中断',blocked_quality:'质量未通过'};return m[t]||t}
function taskCard(t){let files=(t.files||[]).map(f=>'<a class="download" href="/download/'+encodeURIComponent(t.id)+'/'+encodeURIComponent(f)+'" target="_blank">下载 '+(f.endsWith('.docx')?'DOCX':'TXT')+'</a>').join(' ');let audit=t.audit||{};let warn=(audit.problems||[]).filter(x=>String(x).includes('⚠️')).join('；');return '<article class="task"><div class="task-head"><b>'+esc(t.paper_type)+'论文</b><span class="badge '+esc(t.status)+'">'+statusText(t.status)+'</span></div><p class="task-title">'+esc(t.title||'未填写题目')+'</p><div class="progress"><i style="width:'+Math.max(0,Math.min(100,t.progress||0))+'%"></i></div><p class="task-msg">'+esc(t.message||'等待开始')+'（'+(t.progress||0)+'%）</p>'+(t.error?'<p class="err">原因：'+esc(t.error)+'</p>':'')+(warn?'<p class="warn">'+esc(warn)+'</p>':'')+((audit.repaired||[]).length?'<p class="ok">已自动修复 '+audit.repaired.length+' 项</p>':'')+(files?'<div class="downloads">'+files+'</div>':'')+'<small>创建时间：'+esc(t.created_at||'')+'</small></article>'}
async function home(){try{let m=await api('/api/me'),d=await api('/api/tasks');$('app').innerHTML='<h1>个人论文工作台</h1><p>当前用户：'+esc(m.username)+'　角色：'+esc(m.role)+'</p><div class="grid"><button class="major" onclick="simple(\'管理\')">📊<strong>经管论文</strong></button><button class="major" onclick="simple(\'设计\')">🎨<strong>设计论文</strong></button><button class="major" onclick="simple(\'机械\')">⚙️<strong>机械论文</strong></button><button class="major" onclick="simple(\'土木\')">🏗️<strong>土木论文</strong></button><a class="major" href="/law">⚖️<strong>法学论文</strong></a></div><section><h3>我的任务</h3><p class="muted">历史任务会保留；生成完成后可下载 TXT 和 DOCX。</p><div id="tasks">'+(d.tasks.length?d.tasks.map(taskCard).join(''):'<p class="muted">暂无任务</p>')+'</div></section>'}catch(e){login()}}
async function law(){try{await api('/api/me')}catch(e){return login()}$('app').innerHTML='<h1>法学智能出题</h1><section><select id="mode"><option value="mix">系统推荐</option><option value="T1">案例分析型</option><option value="T2">规范分析型</option></select><input id="domain" placeholder="可选法律领域，如劳动法"><button onclick="topics()">生成候选题目</button></section><section id="choices"></section>'}
async function topics(){try{let d=await api('/api/law/topics',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({mode:mode.value,domain:domain.value})});choices.innerHTML='<h3>请选择题目</h3>'+d.topics.map((x,i)=>'<div class="card"><b>'+x.title+'</b><p>'+x.law_type+'｜'+x.domain+'<br>'+x.case_names.join('、')+'</p><button onclick="confirmLaw(\''+d.topic_id+'\','+i+')">确认此题</button></div>').join('')}catch(e){choices.innerHTML='<p class=err>'+e.message+'</p>'}}
async function confirmLaw(tid,i){try{let d=await api('/api/law/confirm',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({topic_id:tid,index:i,cover:{}})});location='/'}catch(e){alert(e.message)}}
async function simple(t){
 try{await api('/api/start_gen',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({type:t,profile:{title:prompt('请输入论文题目（'+t+'）')||'个人论文',major:t,company:'',industry:''},cover:{}})});location='/'}catch(e){alert(e.message)}
}
async function admin(){try{await api('/api/me');let [u,t,s]=await Promise.all([api('/api/admin/users'),api('/api/admin/tasks'),api('/api/admin/stats')]);let rows=t.tasks.map(x=>'<div class="card"><b>'+x.username+' / '+(x.paper_type||'')+'</b><p>'+ (x.title||'') +'｜'+x.status+'｜'+x.progress+'%</p><p>'+((x.files||[]).map(f=>'<a href="/download/'+x.id+'/'+encodeURIComponent(f)+'" target="_blank">下载 '+f+'</a>').join('　'))+'</p><pre>'+JSON.stringify(x.audit||{},null,2)+'</pre></div>').join('');$('app').innerHTML='<h1>管理员控制台</h1><section><pre>'+JSON.stringify(s,null,2)+'</pre></section><section><h3>用户</h3><pre>'+JSON.stringify(u.users,null,2)+'</pre></section><section><h3>生成结果与任务</h3>'+rows+'</section>'}catch(e){$('app').innerHTML='<p class=err>'+e.message+'</p>'}}
let p=location.pathname;if(p=='/login')login();else if(p=='/law')law();else if(p=='/admin')admin();else home();
</script></body></html>'''

if __name__ == "__main__":
    import uvicorn
    init_db(); uvicorn.run(app, host="0.0.0.0", port=int(os.getenv("PORT","8000")))
