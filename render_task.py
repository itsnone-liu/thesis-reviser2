# -*- coding: utf-8 -*-
"""Isolated DOCX render/audit worker for the web service."""
import hashlib, json, os, re, sys
from renderer import render
from audit_final import audit_docx_only


def _drawings_signature(txt_path):
    """所有 <drawing> 标签的语义指纹（seq/type/title）。

    不用"原始行哈希"：tagguard 每轮会重序列化标签（属性顺序/空格可能变），
    原始行一变指纹就变，等于永远不复用。这里只取决定图片内容的三个字段，
    与序列化细节无关。
    """
    try:
        with open(txt_path, encoding="utf-8", errors="ignore") as f:
            txt = f.read()
    except OSError:
        return ""
    items = []
    for m in re.finditer(r"<drawing\b([^>]*)/?>", txt, re.S):
        attrs = m.group(1)
        def _g(k):
            mm = re.search(k + r'\s*=\s*"([^"]*)"', attrs)
            return (mm.group(1) if mm else "").strip()
        items.append((_g("seq") or _g("id"), _g("type"), _g("title")))
    return hashlib.sha256(
        json.dumps(items, ensure_ascii=False, sort_keys=True).encode("utf-8")
    ).hexdigest()[:16]


def _existing_drawings_dir(docx_path, txt_path):
    """复用已生成的图纸目录（质量闸门每轮重渲染时必须复用，否则每次删库重生）。

    renderer.render 的语义：drawing_folder 存在 → 只加载已有的、仅补生缺失；
    drawing_folder 为 None → 先 shutil.rmtree 整个目录再全量重生成。
    闸门最多跑 4 轮，每轮全量重生等于把生图 API 调用放大 4 倍
    （设计 4 张 × 60s × 4 轮 ≈ 16 分钟），实测 设计 单篇 574s 里 484s 花在这上面。

    安全前提：图纸标签内容没变才复用。标签变了（描述/数量改动）仍走全量重生，
    避免拿旧图配新文。指纹存 `.drawing_sig`。
    """
    folder = os.path.join(
        os.path.dirname(docx_path) or ".",
        "drawings_" + os.path.splitext(os.path.basename(docx_path))[0],
    )
    if not (os.path.isdir(folder) and any(
            n.startswith("drawing_") and n.endswith(".png") for n in os.listdir(folder))):
        return None
    sig_file = os.path.join(folder, ".drawing_sig")
    want = _drawings_signature(txt_path)
    try:
        with open(sig_file, encoding="utf-8") as f:
            got = f.read().strip()
    except OSError:
        got = ""
    if want and got and want == got:
        return folder
    return None


def _stamp_sig(docx_path, txt_path):
    """渲染成功后记下本次图纸指纹，供下一轮判断能否复用。"""
    folder = os.path.join(
        os.path.dirname(docx_path) or ".",
        "drawings_" + os.path.splitext(os.path.basename(docx_path))[0],
    )
    sig = _drawings_signature(txt_path)
    if sig and os.path.isdir(folder):
        try:
            with open(os.path.join(folder, ".drawing_sig"), "w", encoding="utf-8") as f:
                f.write(sig)
        except OSError:
            pass


def main():
    spec=json.load(open(sys.argv[1],encoding='utf-8'))
    def progress(msg,pct): print(json.dumps({'message':msg,'progress':int(pct)},ensure_ascii=False),flush=True)
    drawings_dir = _existing_drawings_dir(spec['docx'], spec['txt'])
    if drawings_dir:
        progress(f"复用已生成图纸目录: {os.path.basename(drawings_dir)}", 6)
    render(spec['txt'], spec['docx'], spec['ptype'], spec.get('cover'), drawings_dir, progress)
    _stamp_sig(spec['docx'], spec['txt'])
    audit=audit_docx_only(spec['docx'],spec['ptype'])
    # 生图额度告警持久化进审计报告（renderer.render 已实时推过进度消息；
    # 这里让任务完成后的 audit_json 也带警告，用户端/管理端报告可见）
    try:
        from core import image_quota_warning
        meta_path = spec['docx'] + '.render_meta.json'
        if os.path.exists(meta_path):
            meta = json.load(open(meta_path, encoding='utf-8'))
            info = image_quota_warning(meta.get('drawings_dir') or '')
            if info:
                audit.setdefault('problems', []).append(
                    f"⚠️ 生图额度已满（{info.get('reason','')}｜{info.get('time','')}）："
                    f"GPT图纸已用本地确定性工程图兜底，额度恢复后重跑可换回GPT图")
                audit['image_quota_exhausted'] = info
    except Exception as exc:
        print(json.dumps({'message': f'额度告警读取失败: {exc}', 'progress': 95}, ensure_ascii=False), flush=True)
    print(json.dumps({'done':True,'audit':audit},ensure_ascii=False),flush=True)
if __name__=='__main__': main()
