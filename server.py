# -*- coding: utf-8 -*-
"""图书智能编辑助手 - 本地服务
仅使用 Python 标准库。托管网页界面，转发请求到本机 Ollama，并管理本地私有词表。
所有数据只在本机流转，不访问任何外部服务。
"""
import json
import os
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

ROOT = os.path.dirname(os.path.abspath(__file__))
OLLAMA = os.environ.get("OLLAMA_URL", "http://127.0.0.1:11434")
PORT = int(os.environ.get("EDITOR_PORT", "8090"))
DEFAULT_MODEL = "qwen3:30b-a3b"

KNOW_DIR = os.path.join(ROOT, "knowledge")
os.makedirs(KNOW_DIR, exist_ok=True)
KB_FILES = {
    "sensitive": os.path.join(KNOW_DIR, "sensitive-words.txt"),
    "idiom": os.path.join(KNOW_DIR, "idioms.txt"),
}


def read_words(kind):
    path = KB_FILES.get(kind)
    if not path or not os.path.exists(path):
        return []
    seen, out = set(), []
    with open(path, encoding="utf-8") as f:
        for line in f:
            w = line.strip()
            if not w or w.startswith("#"):
                continue
            if w not in seen:
                seen.add(w)
                out.append(w)
    return out


def write_words(kind, words):
    path = KB_FILES[kind]
    seen, clean = set(), []
    for w in words:
        w = str(w).strip()
        if w and not w.startswith("#") and w not in seen:
            seen.add(w)
            clean.append(w)
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(clean) + ("\n" if clean else ""))
    return len(clean)


# ---------- 项目管理（一本书=一个项目，全流程状态，本机 JSON 存储） ----------
import time
import uuid
import threading

DATA_DIR = os.path.join(ROOT, "data")
os.makedirs(DATA_DIR, exist_ok=True)
PROJECTS_FILE = os.path.join(DATA_DIR, "projects.json")
_PROJECTS_LOCK = threading.Lock()

DEFAULT_STAGES = [
    "选题申报", "组稿约稿", "初审", "复审", "终审",
    "发稿排版", "一校", "二校", "三校", "核红通读",
    "封面设计", "ISBN/CIP", "下厂付印", "样书上市",
]
STAGE_STATUS = {"todo": "未开始", "doing": "进行中", "done": "已完成", "back": "退回"}


def _now():
    return time.strftime("%Y-%m-%d %H:%M:%S")


def load_projects():
    if not os.path.exists(PROJECTS_FILE):
        return {"stages": list(DEFAULT_STAGES), "projects": []}
    try:
        with open(PROJECTS_FILE, encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        return {"stages": list(DEFAULT_STAGES), "projects": []}
    if not isinstance(data, dict):
        data = {}
    stages = data.get("stages")
    if not stages or not isinstance(stages, list):
        stages = list(DEFAULT_STAGES)
    projects = data.get("projects")
    if not isinstance(projects, list):
        projects = []
    return {"stages": stages, "projects": projects}


def save_projects(data):
    with open(PROJECTS_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _reconcile_stages(project, stages):
    """确保项目的 stages 字典覆盖当前所有流程环节。"""
    cur = project.get("stages") or {}
    new = {}
    for s in stages:
        new[s] = cur.get(s) or {"status": "todo", "date": "", "owner": "", "note": ""}
    # 保留已不在模板中的历史环节（避免数据丢失），标 status
    for s, v in cur.items():
        if s not in new:
            new[s] = v
    project["stages"] = new
    return project


def compute_stats(data):
    stages = data["stages"]
    projects = data["projects"]
    today = time.strftime("%Y-%m-%d")
    total = len(projects)
    finished = 0
    overdue = 0
    in_progress = 0
    stage_counts = {s: {"todo": 0, "doing": 0, "done": 0, "back": 0} for s in stages}
    for p in projects:
        ps = p.get("stages") or {}
        done_cnt = sum(1 for s in stages if (ps.get(s) or {}).get("status") == "done")
        if stages and done_cnt == len(stages):
            finished += 1
        # 当前阶段 = 第一个未完成的环节
        cur_stage = None
        for s in stages:
            if (ps.get(s) or {}).get("status") != "done":
                cur_stage = s
                break
        if cur_stage:
            in_progress += 1
        for s in stages:
            st = (ps.get(s) or {}).get("status", "todo")
            if st in stage_counts[s]:
                stage_counts[s][st] += 1
        dl = p.get("deadline") or ""
        if dl and dl < today and cur_stage:
            overdue += 1
    return {
        "total": total,
        "finished": finished,
        "in_progress": in_progress,
        "overdue": overdue,
        "stages": stages,
        "stage_counts": stage_counts,
    }


# ---------- 文件文本提取（docx / pdf / 图片 / txt，全部本地） ----------
import io
import base64
import zipfile

_OCR = None


def get_ocr():
    global _OCR
    if _OCR is None:
        from rapidocr_onnxruntime import RapidOCR
        _OCR = RapidOCR()
    return _OCR


def ocr_array(arr):
    res, _ = get_ocr()(arr)
    if not res:
        return ""
    return "\n".join(r[1] for r in res)


def extract_docx(data):
    from xml.etree import ElementTree as ET
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    z = zipfile.ZipFile(io.BytesIO(data))
    root = ET.fromstring(z.read("word/document.xml"))
    paras = []
    for p in root.iter(W + "p"):
        line = "".join(t.text or "" for t in p.iter(W + "t"))
        paras.append(line)
    text = "\n".join(paras).strip()
    return text, "Word 解析", 0


def extract_pdf(data):
    import pymupdf
    import numpy as np
    doc = pymupdf.open(stream=data, filetype="pdf")
    parts, ocr_pages = [], 0
    for page in doc:
        t = page.get_text().strip()
        if len(t) < 20:  # 文本极少，视为扫描页，走本地 OCR
            pix = page.get_pixmap(dpi=200)
            arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
            if pix.n == 4:
                arr = arr[:, :, :3]
            parts.append(ocr_array(arr))
            ocr_pages += 1
        else:
            parts.append(t)
    n = len(doc)
    doc.close()
    method = "PDF 文本提取" + ("（含 %d 页扫描 OCR）" % ocr_pages if ocr_pages else "")
    return "\n\n".join(p for p in parts if p).strip(), method, ocr_pages


def extract_image(data):
    from PIL import Image
    import numpy as np
    img = Image.open(io.BytesIO(data)).convert("RGB")
    return ocr_array(np.array(img)), "图片本地 OCR", 1


def extract_file(filename, data):
    ext = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""
    if ext == "docx":
        return extract_docx(data)
    if ext == "pdf":
        return extract_pdf(data)
    if ext in ("png", "jpg", "jpeg", "bmp", "webp", "tif", "tiff"):
        return extract_image(data)
    if ext in ("txt", "md"):
        return data.decode("utf-8", errors="replace").strip(), "纯文本", 0
    if ext == "doc":
        raise ValueError("暂不支持旧版 .doc，请先另存为 .docx 再导入")
    raise ValueError("不支持的文件类型：." + ext + "（支持 docx / pdf / 图片 / txt）")


# ---------- 审核意见标注与导出（Word 批注/高亮 + PDF 标注） ----------
import re
import time
import uuid

EXPORT_DIR = os.path.join(ROOT, "exports")
os.makedirs(EXPORT_DIR, exist_ok=True)
ORIG_DIR = os.path.join(EXPORT_DIR, "_orig")
os.makedirs(ORIG_DIR, exist_ok=True)


def save_original(ext, data):
    oid = uuid.uuid4().hex[:12]
    with open(os.path.join(ORIG_DIR, oid + "." + ext), "wb") as f:
        f.write(data)
    return oid


def load_original(oid):
    if not oid or not re.fullmatch(r"[0-9a-f]{12}", oid):
        return None, None
    for ext in ("pdf", "docx"):
        fp = os.path.join(ORIG_DIR, oid + "." + ext)
        if os.path.isfile(fp):
            with open(fp, "rb") as f:
                return f.read(), ext
    return None, None

_ORIG_L = r"(?:原文|引文|位置或引文)"
_SUG_L = r"(?:建议|统一建议|复核建议|不一致之处)"
_REA_L = r"(?:理由|风险类别)"
_FIND_PAT = re.compile(
    r"【" + _ORIG_L + r"】\s*(.*?)\s*【" + _SUG_L + r"】\s*(.*?)\s*(?:【" + _REA_L + r"】\s*(.*?))?(?=【" + _ORIG_L + r"】|$)",
    re.S,
)


def _clean(s):
    s = (s or "").strip()
    s = s.replace("**", "").strip()
    s = re.sub(r"[\s→]+$", "", s).strip()
    s = re.sub(r"^[\s→]+", "", s).strip()
    return s


def parse_findings(result):
    out, seen = [], set()
    for m in _FIND_PAT.finditer(result or ""):
        orig = _clean(m.group(1))
        sug = _clean(m.group(2))
        rea = _clean(m.group(3))
        if not orig or not sug or orig in seen:
            continue
        seen.add(orig)
        out.append({"orig": orig, "suggestion": sug, "reason": rea})
    return out


_REV_ID = [1000]
REV_AUTHOR = "智能编辑助手"


def _rev_date():
    return time.strftime("%Y-%m-%dT%H:%M:%SZ")


def _isolate_runs(p, start, end):
    """拆分 run 使 [start,end) 恰好落在若干连续 run 上，保留原格式，返回这些 run 元素。"""
    import copy
    from docx.oxml.ns import qn
    pos = 0
    matched = []
    for run in list(p.runs):
        rtext = run.text
        rlen = len(rtext)
        rstart = pos
        pos += rlen
        if rlen == 0:
            continue
        ov_s, ov_e = max(start, rstart), min(end, rstart + rlen)
        if ov_s >= ov_e:
            continue
        ls, le = ov_s - rstart, ov_e - rstart
        r_elem = run._element
        parent = r_elem.getparent()
        idx = parent.index(r_elem)
        pieces = []
        if ls > 0:
            pieces.append((rtext[:ls], False))
        pieces.append((rtext[ls:le], True))
        if le < rlen:
            pieces.append((rtext[le:], False))
        parent.remove(r_elem)
        for off, (txt, is_match) in enumerate(pieces):
            new_r = copy.deepcopy(r_elem)
            for t in new_r.findall(qn("w:t")):
                new_r.remove(t)
            t = new_r.makeelement(qn("w:t"), {})
            t.text = txt
            t.set(qn("xml:space"), "preserve")
            new_r.append(t)
            parent.insert(idx + off, new_r)
            if is_match:
                matched.append(new_r)
    return matched


def _highlight_range(p, start, end):
    from docx.oxml.ns import qn
    from docx.text.run import Run
    matched = _isolate_runs(p, start, end)
    out = []
    for r in matched:
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            rPr = r.makeelement(qn("w:rPr"), {})
            r.insert(0, rPr)
        hl = rPr.find(qn("w:highlight"))
        if hl is None:
            hl = rPr.makeelement(qn("w:highlight"), {})
            rPr.append(hl)
        hl.set(qn("w:val"), "yellow")
        out.append(Run(r, p))
    return out


def _tracked_replace(doc, p, start, end, suggestion, note):
    """真人编辑式修订：把 [start,end) 标记为删除(w:del)，紧随插入建议(w:ins)，并加批注。"""
    import copy
    from docx.oxml.ns import qn
    from docx.text.run import Run
    matched = _isolate_runs(p, start, end)
    if not matched:
        return False
    first, last = matched[0], matched[-1]
    parent = first.getparent()
    idx = parent.index(first)
    date = _rev_date()
    del_el = parent.makeelement(qn("w:del"), {
        qn("w:id"): str(_REV_ID[0]), qn("w:author"): REV_AUTHOR, qn("w:date"): date})
    _REV_ID[0] += 1
    for r in matched:
        parent.remove(r)
        for t in r.findall(qn("w:t")):
            t.tag = qn("w:delText")
            t.set(qn("xml:space"), "preserve")
        del_el.append(r)
    parent.insert(idx, del_el)
    ins_el = parent.makeelement(qn("w:ins"), {
        qn("w:id"): str(_REV_ID[0]), qn("w:author"): REV_AUTHOR, qn("w:date"): date})
    _REV_ID[0] += 1
    new_r = copy.deepcopy(first)
    for t in new_r.findall(qn("w:delText")):
        new_r.remove(t)
    for t in new_r.findall(qn("w:t")):
        new_r.remove(t)
    t = new_r.makeelement(qn("w:t"), {})
    t.text = suggestion
    t.set(qn("xml:space"), "preserve")
    new_r.append(t)
    ins_el.append(new_r)
    parent.insert(idx + 1, ins_el)
    doc.add_comment(Run(new_r, p), text=note, author=REV_AUTHOR, initials="AI")
    return True


def _is_concrete_replace(orig, sug):
    if not sug or sug == orig:
        return False
    if len(orig) > 80 or len(sug) > 80:
        return False
    bad = ("核对", "检查", "建议", "删除", "补充", "调整", "确认", "是否", "考虑")
    return not any(k in sug for k in bad)


def annotate_docx(text, docx_bytes, findings, overall_text=None):
    from docx import Document
    if docx_bytes:
        doc = Document(io.BytesIO(docx_bytes))
    else:
        doc = Document()
        for line in text.split("\n"):
            doc.add_paragraph(line)
    for f in findings:
        f["_done"] = False
    paras = list(doc.paragraphs)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                paras.extend(cell.paragraphs)
    for p in paras:
        ptext = p.text
        spans = []
        for f in findings:
            if f["_done"]:
                continue
            orig = f["orig"].strip()
            if not orig:
                continue
            idx = ptext.find(orig)
            if idx >= 0:
                spans.append((idx, idx + len(orig), f))
        if not spans:
            continue
        spans.sort(key=lambda s: s[0])
        chosen, last_end = [], -1
        for s in spans:
            if s[0] >= last_end:
                chosen.append(s)
                last_end = s[1]
        for (s, e, f) in chosen:
            note = "建议：%s" % f["suggestion"]
            if f.get("reason"):
                note += "\n理由：%s" % f["reason"]
            if _is_concrete_replace(f["orig"].strip(), f["suggestion"]):
                ok = _tracked_replace(doc, p, s, e, f["suggestion"], note)
            else:
                hl_runs = _highlight_range(p, s, e)
                ok = bool(hl_runs)
                if hl_runs:
                    doc.add_comment(hl_runs, text=note, author=REV_AUTHOR, initials="AI")
            f["_done"] = ok
    matched = [f for f in findings if f["_done"]]
    unmatched = [f for f in findings if not f["_done"]]
    general = []
    for f in unmatched:
        n = "【%s】建议：%s" % (f["orig"], f["suggestion"])
        if f.get("reason"):
            n += "\n理由：%s" % f["reason"]
        general.append(n)
    if not findings and overall_text and overall_text.strip():
        general.append(overall_text.strip())
    if general:
        first = doc.paragraphs[0] if doc.paragraphs else doc.add_paragraph("")
        if not first.runs:
            first.add_run("")
        for n in general:
            doc.add_comment(first.runs[0], text=n, author=REV_AUTHOR, initials="AI")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue(), matched, unmatched


def _pdf_font():
    for p in ("C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simsun.ttc"):
        if os.path.exists(p):
            return p
    return None


def make_pdf(text, findings, title):
    import pymupdf
    doc = pymupdf.open()
    W, H, margin, fs = 595, 842, 56, 11
    ff = _pdf_font()
    fk = {"fontname": "cjk", "fontfile": ff} if ff else {"fontname": "china-s"}
    page = doc.new_page(width=W, height=H)
    y = margin

    def new_page():
        nonlocal page, y
        page = doc.new_page(width=W, height=H)
        y = margin

    page.insert_text((margin, y), title, fontsize=16, **fk)
    y += 30
    for para in text.split("\n"):
        if not para.strip():
            y += 10
            if y > H - margin:
                new_page()
            continue
        rect = pymupdf.Rect(margin, y, W - margin, H - margin)
        rc = page.insert_textbox(rect, para, fontsize=fs, lineheight=1.5, **fk)
        if rc < 0:
            new_page()
            rect = pymupdf.Rect(margin, y, W - margin, H - margin)
            rc = page.insert_textbox(rect, para, fontsize=fs, lineheight=1.5, **fk)
        y += (rect.height - rc if rc >= 0 else rect.height) + 6
        if y > H - margin:
            new_page()
    for idx, f in enumerate(findings, 1):
        orig = f["orig"].strip()
        if not orig:
            continue
        for pg in doc:
            rects = pg.search_for(orig)
            if rects:
                try:
                    ha = pg.add_highlight_annot(rects)
                    ha.set_colors(stroke=(1, 0.85, 0))
                    ha.update()
                except Exception:
                    pass
                r0 = rects[0]
                pg.insert_text((r0.tr.x + 1, r0.tl.y + 3), str(idx), fontsize=7,
                               fontname="helv", color=(0.75, 0, 0))
                break
    new_page()
    page.insert_text((margin, y), "审核意见汇总", fontsize=14, **fk)
    y += 22
    page.insert_text((margin, y), "（正文黄色高亮处右上角的数字对应下列意见）", fontsize=9, **fk)
    y += 20
    for i, f in enumerate(findings, 1):
        block = "%d. 原文：%s\n   建议：%s%s" % (
            i, f["orig"], f["suggestion"], ("\n   理由：" + f["reason"]) if f.get("reason") else "")
        rect = pymupdf.Rect(margin, y, W - margin, H - margin)
        rc = page.insert_textbox(rect, block, fontsize=10, lineheight=1.4, **fk)
        y += (rect.height - rc if rc >= 0 else rect.height) + 8
        if y > H - margin:
            new_page()
    try:
        doc.subset_fonts()
    except Exception:
        pass
    data = doc.tobytes()
    doc.close()
    return data


# ---------- 通用结果导出（Word / PDF） ----------
import difflib

RED = (0.78, 0.10, 0.20)
GREEN = (0.02, 0.55, 0.35)
BLACK = (0.12, 0.16, 0.22)


def _docx_text(title, text):
    from docx import Document
    from docx.shared import Pt
    doc = Document()
    doc.add_heading(title, 0)
    for line in text.split("\n"):
        doc.add_paragraph(line)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _pdf_lines(title, lines):
    import pymupdf
    doc = pymupdf.open()
    W, H, margin, fs = 595, 842, 56, 11
    ff = _pdf_font()
    fk = {"fontname": "cjk", "fontfile": ff} if ff else {"fontname": "china-s"}
    page = doc.new_page(width=W, height=H)
    y = margin

    def new_page():
        nonlocal page, y
        page = doc.new_page(width=W, height=H)
        y = margin

    page.insert_text((margin, y), title, fontsize=16, **fk)
    y += 30
    for txt, color in lines:
        if not txt.strip():
            y += 8
            if y > H - margin:
                new_page()
            continue
        rect = pymupdf.Rect(margin, y, W - margin, H - margin)
        rc = page.insert_textbox(rect, txt, fontsize=fs, lineheight=1.45, color=color or BLACK, **fk)
        if rc < 0:
            new_page()
            rect = pymupdf.Rect(margin, y, W - margin, H - margin)
            rc = page.insert_textbox(rect, txt, fontsize=fs, lineheight=1.45, color=color or BLACK, **fk)
        y += (rect.height - rc if rc >= 0 else rect.height) + 4
        if y > H - margin:
            new_page()
    try:
        doc.subset_fonts()
    except Exception:
        pass
    data = doc.tobytes()
    doc.close()
    return data


def _redline_changes(orig, new):
    a, b = orig.split("\n"), new.split("\n")
    sm = difflib.SequenceMatcher(None, a, b)
    changes, delc, insc, hunks = [], 0, 0, 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        hunks += 1
        dels, inss = a[i1:i2], b[j1:j2]
        for k in range(max(len(dels), len(inss))):
            d = dels[k] if k < len(dels) else None
            n = inss[k] if k < len(inss) else None
            changes.append((d, n))
            if d is not None:
                delc += len(d)
            if n is not None:
                insc += len(n)
    return changes, delc, insc, hunks


def _docx_redline(title, orig, new):
    from docx import Document
    from docx.shared import RGBColor
    doc = Document()
    doc.add_heading(title, 0)
    changes, delc, insc, hunks = _redline_changes(orig, new)
    doc.add_paragraph("删除 %d 字 · 新增 %d 字 · 改动 %d 块" % (delc, insc, hunks))
    a, b = orig.split("\n"), new.split("\n")
    sm = difflib.SequenceMatcher(None, a, b)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for ln in a[i1:i2]:
                doc.add_paragraph(ln)
        elif tag == "delete":
            for ln in a[i1:i2]:
                r = doc.add_paragraph().add_run(ln)
                r.font.color.rgb = RGBColor(0xC4, 0x1A, 0x33)
                r.font.strike = True
        elif tag == "insert":
            for ln in b[j1:j2]:
                r = doc.add_paragraph().add_run(ln)
                r.font.color.rgb = RGBColor(0x05, 0x8C, 0x5A)
        else:  # replace
            dels, inss = a[i1:i2], b[j1:j2]
            for k in range(max(len(dels), len(inss))):
                p = doc.add_paragraph()
                d = dels[k] if k < len(dels) else None
                n = inss[k] if k < len(inss) else None
                if d is not None and n is not None:
                    cs = difflib.SequenceMatcher(None, list(d), list(n))
                    for t, x1, x2, y1, y2 in cs.get_opcodes():
                        if t == "equal":
                            p.add_run(d[x1:x2])
                        else:
                            if t in ("delete", "replace") and x2 > x1:
                                r = p.add_run(d[x1:x2])
                                r.font.color.rgb = RGBColor(0xC4, 0x1A, 0x33)
                                r.font.strike = True
                            if t in ("insert", "replace") and y2 > y1:
                                r = p.add_run(n[y1:y2])
                                r.font.color.rgb = RGBColor(0x05, 0x8C, 0x5A)
                elif d is not None:
                    r = p.add_run(d)
                    r.font.color.rgb = RGBColor(0xC4, 0x1A, 0x33)
                    r.font.strike = True
                else:
                    r = p.add_run(n)
                    r.font.color.rgb = RGBColor(0x05, 0x8C, 0x5A)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _pdf_redline(title, orig, new):
    changes, delc, insc, hunks = _redline_changes(orig, new)
    lines = [("删除 %d 字 · 新增 %d 字 · 改动 %d 块" % (delc, insc, hunks), BLACK),
             ("──── 修改明细（红删绿增）────", BLACK)]
    for i, (d, n) in enumerate(changes, 1):
        if d is not None:
            lines.append(("%d. 删：%s" % (i, d), RED))
        if n is not None:
            lines.append(("    增：%s" % n, GREEN))
    lines.append(("──── 改后稿全文 ────", BLACK))
    for ln in new.split("\n"):
        lines.append((ln, BLACK))
    return _pdf_lines(title, lines)


def export_result(title, text, kind, orig, new):
    if kind == "redline" and (orig or new):
        return _docx_redline(title, orig or "", new or ""), _pdf_redline(title, orig or "", new or "")
    return _docx_text(title, text), _pdf_lines(title, [(ln, BLACK) for ln in text.split("\n")])


# ---------- 在原 PDF 排版文件上高亮 + 批注（不改动原排版） ----------
def _category(f):
    r = (f.get("reason") or "") + (f.get("suggestion") or "")
    if "重复" in r:
        return "上下文重复"
    if "错别字" in r or "字词" in r:
        return "字词错误"
    if "标点" in r:
        return "标点错误"
    if "语病" in r or "语法" in r:
        return "语法错误"
    return "审核意见"


def _ocr_find(pg, orig, cache, pno):
    import pymupdf
    import numpy as np
    if pno not in cache:
        pix = pg.get_pixmap(dpi=150)
        arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
        if pix.n == 4:
            arr = arr[:, :, :3]
        res, _ = get_ocr()(arr)
        cache[pno] = (res or [], pix.width, pix.height, pg.rect.width, pg.rect.height)
    res, W, H, pw, ph = cache[pno]
    sx, sy = pw / W, ph / H
    for box, txt, score in res:
        if orig in txt:
            xs = [p[0] for p in box]
            ys = [p[1] for p in box]
            return [pymupdf.Rect(min(xs) * sx, min(ys) * sy, max(xs) * sx, max(ys) * sy)]
    return []


def _locate_rects(pg, orig):
    """按字符坐标定位 orig（支持跨行），返回每行一个高亮矩形。"""
    import pymupdf
    rd = pg.get_text("rawdict")
    chars = []
    for blk in rd["blocks"]:
        for ln in blk.get("lines", []):
            for sp in ln["spans"]:
                for c in sp["chars"]:
                    chars.append((c["c"], c["bbox"]))
    text = "".join(c for c, _ in chars)
    idx = text.find(orig)
    if idx < 0:
        return []
    sel = chars[idx:idx + len(orig)]
    rects, cur = [], None
    for ch, bb in sel:
        y = round(bb[1], 1)
        if cur is None or abs(y - cur[0]) > 2:
            if cur:
                rects.append(pymupdf.Rect(cur[1]))
            cur = [y, list(bb)]
        else:
            cur[1][0] = min(cur[1][0], bb[0])
            cur[1][1] = min(cur[1][1], bb[1])
            cur[1][2] = max(cur[1][2], bb[2])
            cur[1][3] = max(cur[1][3], bb[3])
    if cur:
        rects.append(pymupdf.Rect(cur[1]))
    return rects


def annotate_pdf_original(pdf_bytes, findings, overall_text=None):
    import pymupdf
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    has_text = any(len(pg.get_text().strip()) > 0 for pg in doc)
    placed, unmatched, ocr_cache = 0, [], {}
    stack = [0]  # 右侧批注卡片纵向堆叠计数

    def add_card(pg, anchor, note, cat, color, leader=True):
        W = pg.rect.width
        cw = 152
        cx0 = W - cw - 3
        if leader and anchor is not None:
            cy = anchor.y0
        else:
            cy = 36 + (stack[0] % 10) * 64
            stack[0] += 1
        ch = 58
        if cy + ch > pg.rect.height - 4:
            cy = max(4, pg.rect.height - 4 - ch)
        box = pymupdf.Rect(cx0, cy, cx0 + cw, cy + ch)
        fa = pg.add_freetext_annot(box, note, fontsize=7.5, text_color=(0.10, 0.10, 0.12),
                                   fill_color=(1.0, 1.0, 0.93), align=0)
        fa.set_info(title="智能编辑助手", subject=cat)
        fa.set_border(width=1)
        fa.update()
        if leader and anchor is not None:
            try:
                la = pg.add_line_annot(pymupdf.Point(anchor.x1, anchor.y0 + anchor.height * 0.5),
                                       pymupdf.Point(cx0, cy + ch * 0.5))
                la.set_colors(stroke=color)
                la.set_line_ends(pymupdf.PDF_ANNOT_LE_NONE, pymupdf.PDF_ANNOT_LE_OPEN_ARROW)
                la.set_border(width=1)
                la.update()
            except Exception:
                pass

    for f in findings:
        orig = f["orig"].strip()
        if not orig:
            continue
        cat = _category(f)
        color = (0.85, 0.10, 0.10) if cat == "字词错误" else (
            (0.10, 0.60, 0.30) if cat == "上下文重复" else (1.0, 0.85, 0.0))
        note = "%s\n建议：%s" % (cat, f["suggestion"])
        if f.get("reason"):
            note += "\n解析：%s" % f["reason"]
        done = False
        for pno, pg in enumerate(doc):
            rects = _locate_rects(pg, orig) if has_text else []
            if not rects and has_text:
                rects = pg.search_for(orig)
            if not rects and not has_text:
                rects = _ocr_find(pg, orig, ocr_cache, pno)
            if not rects:
                continue
            if _is_concrete_replace(orig, f["suggestion"]):
                ha = pg.add_strikeout_annot(rects)
                ha.set_colors(stroke=(0.85, 0.10, 0.10))
            else:
                ha = pg.add_highlight_annot(rects)
                ha.set_colors(stroke=color)
            ha.set_info(content=note, title="智能编辑助手")
            ha.update()
            add_card(pg, rects[0], note, cat, color, leader=True)
            placed += 1
            done = True
            break
        if not done:
            unmatched.append(orig)
            add_card(doc[0], None, note, cat, color, leader=False)
    if not findings and overall_text and overall_text.strip():
        add_card(doc[0], None, overall_text.strip(), "审稿意见", (1.0, 0.85, 0.0), leader=False)
    data = doc.tobytes()
    doc.close()
    return data, placed, unmatched


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        data = body if isinstance(body, bytes) else json.dumps(body, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def _read_json(self):
        length = int(self.headers.get("Content-Length", 0))
        return json.loads(self.rfile.read(length)) if length else {}

    def do_GET(self):
        path = self.path.split("?")[0]
        if path in ("/", "/index.html"):
            with open(os.path.join(ROOT, "index.html"), "rb") as f:
                self._send(200, f.read(), "text/html; charset=utf-8")
        elif path == "/api/status":
            try:
                with urllib.request.urlopen(OLLAMA + "/api/tags", timeout=5) as r:
                    tags = json.load(r)
                models = [m["name"] for m in tags.get("models", [])]
                self._send(200, {"online": True, "models": models, "default": DEFAULT_MODEL})
            except Exception as e:
                self._send(200, {"online": False, "error": str(e), "models": [], "default": DEFAULT_MODEL})
        elif path == "/api/kb":
            from urllib.parse import urlparse, parse_qs
            kind = parse_qs(urlparse(self.path).query).get("type", ["sensitive"])[0]
            if kind not in KB_FILES:
                self._send(400, {"error": "unknown type"})
                return
            self._send(200, {"type": kind, "words": read_words(kind)})
        elif path == "/api/projects":
            with _PROJECTS_LOCK:
                data = load_projects()
            data["stage_status"] = STAGE_STATUS
            data["stats"] = compute_stats(data)
            self._send(200, data)
        elif path.startswith("/exports/"):
            from urllib.parse import quote
            name = os.path.basename(path)
            fp = os.path.join(EXPORT_DIR, name)
            if not os.path.isfile(fp):
                self._send(404, {"error": "not found"})
                return
            ctype = "application/pdf" if name.endswith(".pdf") else \
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            with open(fp, "rb") as f:
                data = f.read()
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Disposition", "attachment; filename*=UTF-8''" + quote(name))
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
        else:
            self._send(404, {"error": "not found"})

    def do_POST(self):
        path = self.path.split("?")[0]
        if path == "/api/projects/save":
            try:
                req = self._read_json()
                proj = req.get("project") or {}
                if not (proj.get("name") or "").strip():
                    self._send(400, {"error": "书名不能为空"})
                    return
                with _PROJECTS_LOCK:
                    data = load_projects()
                    stages = data["stages"]
                    pid = proj.get("id") or uuid.uuid4().hex[:12]
                    proj["id"] = pid
                    proj = _reconcile_stages(proj, stages)
                    proj["updated"] = _now()
                    lst = data["projects"]
                    idx = next((i for i, x in enumerate(lst) if x.get("id") == pid), -1)
                    if idx >= 0:
                        proj.setdefault("created", lst[idx].get("created", _now()))
                        lst[idx] = proj
                    else:
                        proj["created"] = _now()
                        lst.append(proj)
                    save_projects(data)
                self._send(200, {"ok": True, "project": proj})
            except Exception as e:
                self._send(500, {"error": str(e)})
            return
        if path == "/api/projects/delete":
            try:
                req = self._read_json()
                pid = req.get("id")
                with _PROJECTS_LOCK:
                    data = load_projects()
                    data["projects"] = [x for x in data["projects"] if x.get("id") != pid]
                    save_projects(data)
                self._send(200, {"ok": True})
            except Exception as e:
                self._send(500, {"error": str(e)})
            return
        if path == "/api/projects/stages":
            try:
                req = self._read_json()
                stages = [str(s).strip() for s in req.get("stages", []) if str(s).strip()]
                if not stages:
                    self._send(400, {"error": "流程环节不能为空"})
                    return
                with _PROJECTS_LOCK:
                    data = load_projects()
                    data["stages"] = stages
                    for p in data["projects"]:
                        _reconcile_stages(p, stages)
                    save_projects(data)
                self._send(200, {"ok": True, "stages": stages})
            except Exception as e:
                self._send(500, {"error": str(e)})
            return
        if path == "/api/projects/import":
            try:
                req = self._read_json()
                incoming = req.get("data") or {}
                stages = incoming.get("stages") or list(DEFAULT_STAGES)
                projects = incoming.get("projects") or []
                mode = req.get("mode", "replace")  # replace | merge
                with _PROJECTS_LOCK:
                    data = load_projects()
                    if mode == "merge":
                        have = {x.get("id") for x in data["projects"]}
                        for p in projects:
                            if not p.get("id"):
                                p["id"] = uuid.uuid4().hex[:12]
                            if p.get("id") in have:
                                data["projects"] = [p if x.get("id") == p["id"] else x for x in data["projects"]]
                            else:
                                data["projects"].append(p)
                        save_projects(data)
                    else:
                        for p in projects:
                            if not p.get("id"):
                                p["id"] = uuid.uuid4().hex[:12]
                            _reconcile_stages(p, stages)
                        save_projects({"stages": stages, "projects": projects})
                self._send(200, {"ok": True, "count": len(projects)})
            except Exception as e:
                self._send(500, {"error": str(e)})
            return
        if path == "/api/annotate_pdf":
            try:
                req = self._read_json()
                result = req.get("result", "")
                findings = parse_findings(result)
                pdf_bytes = None
                if req.get("orig_id"):
                    blob, ext = load_original(req["orig_id"])
                    if blob and ext == "pdf":
                        pdf_bytes = blob
                if not pdf_bytes and req.get("pdf_b64"):
                    pdf_bytes = base64.b64decode(req["pdf_b64"])
                if not pdf_bytes:
                    self._send(200, {"error": "未找到原 PDF 文件，请先导入 PDF 原稿后再导出批注版", "count": 0})
                    return
                data, placed, unmatched = annotate_pdf_original(pdf_bytes, findings, result)
                stamp = time.strftime("%Y%m%d_%H%M%S")
                pn = "annotated_original_%s.pdf" % stamp
                with open(os.path.join(EXPORT_DIR, pn), "wb") as f:
                    f.write(data)
                self._send(200, {"pdf_url": "/exports/" + pn, "total": len(findings),
                                 "placed": placed, "unmatched": unmatched})
            except Exception as e:
                self._send(500, {"error": "原PDF批注失败：%s" % e})
            return
        if path == "/api/export":
            try:
                req = self._read_json()
                text = req.get("text", "")
                if not text.strip() and req.get("kind") != "redline":
                    self._send(200, {"error": "暂无可导出的结果"})
                    return
                title = req.get("title", "处理结果")
                docx_data, pdf_data = export_result(title, text, req.get("kind", "text"),
                                                    req.get("orig"), req.get("new"))
                stamp = time.strftime("%Y%m%d_%H%M%S")
                dn, pn = "result_%s.docx" % stamp, "result_%s.pdf" % stamp
                with open(os.path.join(EXPORT_DIR, dn), "wb") as f:
                    f.write(docx_data)
                with open(os.path.join(EXPORT_DIR, pn), "wb") as f:
                    f.write(pdf_data)
                self._send(200, {"docx_url": "/exports/" + dn, "pdf_url": "/exports/" + pn})
            except Exception as e:
                self._send(500, {"error": "导出失败：%s" % e})
            return
        if path == "/api/annotate":
            try:
                req = self._read_json()
                text = req.get("text", "")
                findings = parse_findings(req.get("result", ""))
                docx_bytes = None
                if req.get("orig_id"):
                    blob, ext = load_original(req["orig_id"])
                    if blob and ext == "docx":
                        docx_bytes = blob
                if not docx_bytes and req.get("docx_b64"):
                    docx_bytes = base64.b64decode(req["docx_b64"])
                docx_data, matched, unmatched = annotate_docx(text, docx_bytes, findings, req.get("result", ""))
                pdf_data = make_pdf(text, findings, req.get("title", "稿件审核标注"))
                stamp = time.strftime("%Y%m%d_%H%M%S")
                dn, pn = "annotated_%s.docx" % stamp, "annotated_%s.pdf" % stamp
                with open(os.path.join(EXPORT_DIR, dn), "wb") as f:
                    f.write(docx_data)
                with open(os.path.join(EXPORT_DIR, pn), "wb") as f:
                    f.write(pdf_data)
                self._send(200, {"docx_url": "/exports/" + dn, "pdf_url": "/exports/" + pn,
                                 "total": len(findings), "matched": len(matched),
                                 "unmatched": [f["orig"] for f in unmatched]})
            except Exception as e:
                self._send(500, {"error": "标注失败：%s" % e})
            return
        if path == "/api/extract":
            try:
                req = self._read_json()
                data = base64.b64decode(req.get("data", ""))
                if len(data) > 60 * 1024 * 1024:
                    self._send(413, {"error": "文件过大（限 60MB）"})
                    return
                text, method, ocr_pages = extract_file(req.get("filename", ""), data)
                fn = req.get("filename", "")
                ext = fn.lower().rsplit(".", 1)[-1] if "." in fn else ""
                orig_id = save_original(ext, data) if ext in ("pdf", "docx") else None
                self._send(200, {"text": text, "method": method, "ocr_pages": ocr_pages,
                                 "chars": len(text), "orig_id": orig_id, "orig_ext": ext})
            except Exception as e:
                self._send(500, {"error": "提取失败：%s" % e})
            return
        if path == "/api/kb":
            try:
                req = self._read_json()
                kind = req.get("type", "sensitive")
                if kind not in KB_FILES:
                    self._send(400, {"error": "unknown type"})
                    return
                count = write_words(kind, req.get("words", []))
                self._send(200, {"type": kind, "count": count})
            except Exception as e:
                self._send(500, {"error": str(e)})
            return
        if path != "/api/chat":
            self._send(404, {"error": "not found"})
            return
        try:
            req = self._read_json()
            payload = {
                "model": req.get("model") or DEFAULT_MODEL,
                "messages": req["messages"],
                "stream": True,
                "think": False,
                "keep_alive": req.get("keep_alive", -1),
                "options": {
                    "num_ctx": int(req.get("num_ctx", 8192)),
                    "temperature": float(req.get("temperature", 0.3)),
                },
            }
            upstream = urllib.request.urlopen(
                urllib.request.Request(
                    OLLAMA + "/api/chat",
                    data=json.dumps(payload).encode("utf-8"),
                    headers={"Content-Type": "application/json"},
                ),
                timeout=1800,
            )
        except Exception as e:
            self._send(502, {"error": "无法连接本地模型服务: %s" % e})
            return

        self.send_response(200)
        self.send_header("Content-Type", "application/x-ndjson; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        try:
            for line in upstream:
                self.wfile.write(line)
                self.wfile.flush()
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
            pass
        finally:
            upstream.close()


if __name__ == "__main__":
    print("图书智能编辑助手已启动: http://127.0.0.1:%d" % PORT)
    print("后端模型服务: %s （仅本机通信）" % OLLAMA)
    print("私有词表目录: %s" % KNOW_DIR)
    ThreadingHTTPServer(("127.0.0.1", PORT), Handler).serve_forever()
