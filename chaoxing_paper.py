# -*- coding: utf-8 -*-
"""学习通试题导出核心：同时支持「考试详情」与「作业详情」两种页面。

导出内容：
  - Excel（*.xlsx）：试卷信息 / 题目与答案 / 仅题目（自测卷）
  - Word （*.docx）：排版好的试题 + 答案解析（简答题的图片答案会下载并嵌入 Word）

可作为命令行使用：
  python chaoxing_paper.py "<页面网址>" [-o 输出目录] [--cookie "..."]
"""
import html
import json
import os
import re
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path

import requests
from bs4 import BeautifulSoup

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/131.0 Safari/537.36 Edg/131.0"
)


# ============================================================ Cookie / 请求
def config_dirs():
    """可能存放 Cookie 配置的目录（脚本目录 + 用户主目录）。"""
    dirs = [Path(__file__).resolve().parent, Path.cwd(), Path.home()]
    return dirs


def cookie_from_config():
    for d in config_dirs():
        for name in (".cx_config.json", "ziliao_config.json"):
            p = d / name
            try:
                if p.exists() and p.is_file():
                    data = json.loads(p.read_text(encoding="utf-8"))
                    ck = data.get("cookie", "") if isinstance(data, dict) else ""
                    if ck:
                        return ck
            except Exception:
                pass
    return ""


def cookie_from_browser():
    """从 Edge / Chrome 读取 chaoxing.com 的 Cookie（复制数据库副本，避开浏览器锁定）。"""
    try:
        import browser_cookie3
    except Exception:
        return ""
    local = os.environ.get("LOCALAPPDATA", "")
    candidates = [
        (browser_cookie3.edge, os.path.join(local, r"Microsoft\Edge\User Data\Default\Network\Cookies")),
        (browser_cookie3.chrome, os.path.join(local, r"Google\Chrome\User Data\Default\Network\Cookies")),
    ]
    for fn, db in candidates:
        if not db or not os.path.exists(db):
            continue
        tmp = tempfile.mkdtemp(prefix="ck_")
        try:
            dst = os.path.join(tmp, "Cookies")
            shutil.copy2(db, dst)
            cj = fn(cookie_file=dst, domain_name="chaoxing.com")
            ck = "; ".join(f"{c.name}={c.value}" for c in cj)
            if ck:
                return ck
        except Exception:
            pass
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    return ""


def resolve_cookie(arg=""):
    return arg or cookie_from_config() or cookie_from_browser() or ""


def make_session(cookie_str):
    s = requests.Session()
    s.headers.update({"User-Agent": UA, "Referer": "https://mooc1.chaoxing.com/"})
    if cookie_str:
        for part in cookie_str.split(";"):
            if "=" in part:
                k, v = part.split("=", 1)
                s.cookies.set(k.strip(), v.strip(), domain=".chaoxing.com")
    return s


def fetch_page(sess, url, timeout=30):
    r = sess.get(url, timeout=timeout, allow_redirects=True)
    return r


# ============================================================ 解析
def rich_text(el):
    """取元素文本，保留 <br>、<p/> 的换行并规整空白。"""
    if el is None:
        return ""
    s = el.decode_contents()
    s = re.sub(r"(?is)<br\s*/?>", "\n", s)
    s = re.sub(r"(?is)</p\s*>", "\n", s)
    s = re.sub(r"(?is)</div\s*>", "\n", s)
    s = re.sub(r"(?is)<[^>]+>", "", s)
    s = html.unescape(s).replace("\xa0", " ")
    lines = [ln.rstrip() for ln in s.split("\n")]
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    out = []
    for ln in lines:
        if not ln.strip() and out and not out[-1].strip():
            continue
        out.append(ln)
    return "\n".join(out).strip()


def img_url(src):
    if not src:
        return ""
    src = src.strip()
    if src.startswith("//"):
        src = "https:" + src
    return src


def collect_images(el):
    if el is None:
        return []
    out = []
    for im in el.select("img"):
        u = img_url(im.get("src") or im.get("data-src") or "")
        if u and "popClose" not in u and u not in out:
            out.append(u)
    return out


def detect_kind(url, soup):
    u = url.lower()
    if "work/view" in u or "/work/" in u or "mooc2/work" in u:
        return "作业详情"
    if "reversionpaperm" in u or "exam-ans" in u or "exam/test" in u:
        return "考试详情"
    if soup.select_one(".resultNum") or soup.select_one(".knowledgePointBx"):
        return "作业详情"
    return "考试详情"


def flat_text(el):
    """单行标题用：把所有空白压成一个空格。"""
    if el is None:
        return ""
    return re.sub(r"\s+", " ", el.get_text(" ")).strip()


def parse_page(soup, url):
    site_title = soup.select_one("h2.mark_title")
    title = flat_text(site_title) or "学习通试题"

    head_txt = rich_text(soup.select_one(".detailsHead"))
    info = {
        "title": title,
        "kind": detect_kind(url, soup),
        "total": "",
        "full_score": "",
        "time": "",
        "score": "",
        "sections": [],
    }
    m = re.search(r"题量\s*[:：]\s*(\d+)", head_txt)
    if m:
        info["total"] = m.group(1)
    m = re.search(r"满分\s*[:：]\s*([\d.]+)", head_txt)
    if m:
        info["full_score"] = m.group(1)
    m = re.search(r"(?:考试时间|作答时间)\s*[:：]\s*([^\n]+?)\s*至\s*([^\n]+?)(?:\s+(?:重做|智能分析|收藏))?$", head_txt, re.M)
    if not m:
        m = re.search(r"(?:考试时间|作答时间)\s*[:：]\s*(.+?)\s*至\s*(.+?)(?:\s|$)", head_txt.replace("\n", " "))
    if m:
        info["time"] = f"{m.group(1).strip()} 至 {m.group(2).strip()}"
    res = soup.select_one(".resultNum")
    if res:
        info["score"] = re.sub(r"\s+", "", rich_text(res))

    items = []
    cur_section = ""
    for el in soup.select("h2.type_tit, .questionLi"):
        classes = el.get("class") or []
        if "type_tit" in classes or "questionLi" not in classes:
            cur_section = flat_text(el)
            info["sections"].append({"title": cur_section, "count": 0})
            continue
        q = parse_question(el, len(items) + 1)
        q["section"] = short_section(cur_section)
        items.append(q)
        if info["sections"]:
            info["sections"][-1]["count"] += 1
    if not info["total"]:
        info["total"] = str(len(items))
    return info, items


def short_section(title):
    """'一. 单选题（共47题，61.1分）' -> '一. 单选题'"""
    t = re.sub(r"[（(].*$", "", title or "").strip()
    return t or (title or "")


def parse_question(q, idx):
    h3 = q.select_one("h3.mark_name")
    no = idx
    qtype = ""
    stem = ""
    if h3:
        sh = h3.select_one(".colorShallow")
        if sh:
            qtype = rich_text(sh).strip("()（）")
        cont = h3.select_one(".qtContent")
        if cont is not None:
            stem = rich_text(cont)
        head = rich_text(h3)
        head = re.sub(r"^\s*\d+\s*[\.、．]?\s*", "", head)
        if not stem:
            stem = head
        m = re.match(r"\s*(\d+)", rich_text(h3))
        if m:
            no = int(m.group(1))
    # 题干里可能夹带题型小字，去掉尾部重复的（单选题）等
    stem = re.sub(r"\s*[（(](单选题|多选题|判断题|填空题|简答题|论述题|名词解释|计算题|程序题)[)）]\s*$", "", stem).strip()
    stem_images = collect_images(h3.select_one(".qtContent")) if h3 else []

    options = {}
    for li in q.select(".qtDetail li"):
        t = rich_text(li)
        m = re.match(r"^([A-Z])\s*[\.、．:：]\s*(.*)$", t, re.S)
        if m:
            options[m.group(1)] = m.group(2).strip()
        elif t:
            options[chr(65 + len(options))] = t.strip()

    my_el = q.select_one(".stuAnswerContent")
    ok_el = q.select_one(".rightAnswerContent")
    ans_blocks_my = q.select(".stuAnswerContent")
    ans_blocks_ok = q.select(".rightAnswerContent")
    my_text = "\n".join(x for x in (rich_text(e) for e in ans_blocks_my) if x)
    right_text = "\n".join(x for x in (rich_text(e) for e in ans_blocks_ok) if x)
    my_images, right_images = [], []
    for e in ans_blocks_my:
        for u in collect_images(e):
            if u not in my_images:
                my_images.append(u)
    for e in ans_blocks_ok:
        for u in collect_images(e):
            if u not in right_images:
                right_images.append(u)
    right_images = [u for u in right_images if u not in my_images]

    ana_el = q.select_one(".qtAnalysis")
    analysis = rich_text(ana_el)
    analysis_images = collect_images(ana_el)

    kps = []
    for a in q.select(".know-point a, .knowledgeList a"):
        t = re.sub(r"\s+", " ", a.get_text(" ")).strip()
        if t and t not in kps:
            kps.append(t)
    knowledge = "、".join(kps)

    diff = ""
    for div in q.select(".analysis"):
        t = rich_text(div)
        m = re.search(r"难易度\s*[:：]\s*(.+)", t)
        if m:
            diff = m.group(1).strip()
            break

    score = ""
    sc = q.select_one(".totalScore")
    if sc:
        t = rich_text(sc)
        m = re.search(r"([\d.]+)\s*分", t)
        if m:
            score = m.group(1)

    dui = len(q.select(".marking_dui"))
    cuo = len(q.select(".marking_cuo"))
    verdict = judge(my_text, right_text, my_images, dui, cuo)

    return {
        "no": no,
        "type": qtype,
        "stem": stem,
        "stem_images": stem_images,
        "options": options,
        "my_answer": my_text,
        "my_images": my_images,
        "right_answer": right_text,
        "right_images": right_images,
        "verdict": verdict,
        "score": score,
        "analysis": analysis,
        "analysis_images": analysis_images,
        "knowledge": knowledge,
        "difficulty": diff,
    }


def judge(my_text, right_text, my_images, dui, cuo):
    if not my_text.strip() and not my_images:
        return "未作答"
    if dui and cuo:
        return "部分正确"
    if cuo:
        return "错误"
    if dui:
        return "正确"
    a = re.sub(r"\s+", "", my_text).upper()
    b = re.sub(r"\s+", "", right_text).upper()
    if a and b:
        return "正确" if a == b else "错误"
    return "已作答"


# ============================================================ 图片下载
def download_images(urls, assets_dir, sess=None, prefix="img"):
    """下载图片到 assets_dir，返回 [(url, 本地路径或 None)]"""
    out = []
    if not urls:
        return out
    assets_dir = Path(assets_dir)
    assets_dir.mkdir(parents=True, exist_ok=True)
    for i, u in enumerate(urls, 1):
        if not u:
            continue
        ext = ".png"
        m = re.search(r"\.(png|jpe?g|gif|bmp|webp)(?:\?|$)", u, re.I)
        if m:
            ext = "." + m.group(1).lower().replace("jpeg", "jpg")
        name = f"{prefix}_{i}{ext}"
        dst = assets_dir / name
        if dst.exists() and dst.stat().st_size > 0:
            out.append((u, dst))
            continue
        try:
            r = (sess or requests).get(
                u,
                headers={"User-Agent": UA, "Referer": "https://mooc1.chaoxing.com/"},
                timeout=30,
            )
            if r.status_code == 200 and r.content and r.headers.get("Content-Type", "").startswith("image"):
                dst.write_bytes(r.content)
                out.append((u, dst))
            else:
                out.append((u, None))
        except Exception:
            out.append((u, None))
    return out


# ============================================================ 导出 Excel
def export_xlsx(info, items, path, image_rel=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    image_rel = image_rel or {}
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="1F4E79")
    head_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=11)
    body_font = Font(name="微软雅黑", size=10)
    green_fill = PatternFill("solid", fgColor="E2EFDA")
    red_fill = PatternFill("solid", fgColor="FCE4E4")
    wrap_top = Alignment(wrap_text=True, vertical="top")

    def style_sheet(ws, headers, rows, widths):
        ws.append(headers)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.fill = head_fill
            cell.font = head_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        for r in rows:
            ws.append(r)
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(headers)):
            for cell in row:
                cell.font = body_font
                cell.alignment = wrap_top
                cell.border = border
                if headers[cell.column - 1] == "作答结果":
                    if cell.value == "正确":
                        cell.fill = green_fill
                    elif cell.value in ("错误", "部分正确"):
                        cell.fill = red_fill
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"
        ws.row_dimensions[1].height = 24

    letters = sorted({k for q in items for k in q["options"]}) or ["A"]
    wb = Workbook()

    # 试卷信息
    ws0 = wb.active
    ws0.title = "试卷信息"
    ws0.append(["项目", "内容"])
    for c in ("A1", "B1"):
        ws0[c].fill = head_fill
        ws0[c].font = head_font
        ws0[c].alignment = Alignment(horizontal="center")
    rows0 = [
        ("页面类型", info["kind"]),
        ("名称", info["title"]),
        ("题量", info["total"]),
        ("满分", info["full_score"]),
        ("时间", info["time"]),
        ("得分", info["score"]),
        ("导出时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
    ]
    for sec in info["sections"]:
        rows0.append((sec["title"], f'{sec["count"]} 题'))
    for r in rows0:
        if r[1] != "":
            ws0.append(r)
    for row in ws0.iter_rows(min_row=2, max_row=ws0.max_row, max_col=2):
        for cell in row:
            cell.font = body_font
            cell.alignment = wrap_top
            cell.border = border
    ws0.column_dimensions["A"].width = 26
    ws0.column_dimensions["B"].width = 72

    # 题目与答案
    ws = wb.create_sheet("题目与答案")
    headers = ["序号", "大题", "题型", "题干"] + [f"选项{x}" for x in letters] + \
              ["我的答案", "正确答案", "作答结果", "得分", "答案解析", "知识点", "难易度", "题干图片", "答案图片"]
    rows = []
    for q in items:
        my_img = [image_rel.get(u, u) for u in q["my_images"]]
        ok_img = [image_rel.get(u, u) for u in q["right_images"]]
        rows.append(
            [q["no"], q["section"], q["type"], q["stem"]] +
            [q["options"].get(x, "") for x in letters] +
            [q["my_answer"] or "未作答",
             q["right_answer"] or ("（见答案图片）" if q["right_images"] else ""),
             q["verdict"], q["score"],
             q["analysis"], q["knowledge"], q["difficulty"],
             "\n".join(image_rel.get(u, u) for u in q["stem_images"]),
             "\n".join((ok_img or my_img))]
        )
    widths = [6, 13, 9, 54] + [28] * len(letters) + [16, 18, 10, 7, 44, 20, 13, 22, 22]
    style_sheet(ws, headers, rows, widths)

    # 仅题目（自测/打印）
    ws2 = wb.create_sheet("仅题目")
    headers2 = ["序号", "大题", "题型", "题干"] + [f"选项{x}" for x in letters]
    rows2 = [[q["no"], q["section"], q["type"], q["stem"]] + [q["options"].get(x, "") for x in letters] for q in items]
    style_sheet(ws2, headers2, rows2, [6, 13, 9, 54] + [28] * len(letters))

    wb.save(path)


# ============================================================ 导出 Word
def export_docx(info, items, path, sess=None, assets_dir=None):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(11)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    for sec in doc.sections:
        sec.top_margin = sec.bottom_margin = Pt(54)
        sec.left_margin = sec.right_margin = Pt(60)

    def font_run(run, size=11, bold=False, color=None, mono=False):
        run.font.size = Pt(size)
        run.bold = bold
        fname = "Consolas" if mono else "宋体"
        run.font.name = fname
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        if color:
            run.font.color.rgb = RGBColor.from_string(color)

    def para(text="", size=11, bold=False, color=None, align=None, space_after=4, indent=None, mono=False, name=None):
        p = doc.add_paragraph()
        if align is not None:
            p.alignment = align
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(space_after)
        pf.line_spacing = 1.25
        if indent is not None:
            pf.left_indent = Pt(indent)
        if text:
            r = p.add_run(text)
            font_run(r, size=size, bold=bold, color=color, mono=mono)
        return p

    def picture(p, img_path, max_width_cm=13.5):
        try:
            from PIL import Image
            with Image.open(img_path) as im:
                px_w, px_h = im.size
            if px_w <= 0 or px_h <= 0:
                return False
            native_cm = px_w / 96.0 * 2.54
            width_cm = min(native_cm, max_width_cm)
            run = p.add_run()
            run.add_picture(str(img_path), width=Cm(max(width_cm, 1.2)))
            return True
        except Exception:
            return False

    def add_images(urls, assets_dir, prefix, max_w=13.5):
        if not urls:
            return
        results = download_images(urls, assets_dir, sess, prefix=prefix)
        for u, pth in results:
            if pth and Path(pth).exists():
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.left_indent = Pt(18)
                if not picture(p, pth, max_w):
                    para(f"[图片: {u}]", size=9, color="808080", indent=18, space_after=2)
            else:
                para(f"[图片下载失败: {u}]", size=9, color="808080", indent=18, space_after=2)

    # 标题 + 信息
    para(info["title"], size=18, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)
    meta = []
    if info["total"]:
        meta.append(f'题量：{info["total"]} 题')
    if info["full_score"]:
        meta.append(f'满分：{info["full_score"]}')
    if info["time"]:
        meta.append(f'时间：{info["time"]}')
    if info["score"]:
        meta.append(f'得分：{info["score"]}')
    meta.append(f'导出时间：{datetime.now().strftime("%Y-%m-%d %H:%M")}')
    para("　　".join(meta), size=9.5, color="595959", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12)

    cur_section = None
    for q in items:
        sec = q["section"]
        if sec and sec != cur_section:
            cur_section = sec
            full = ""
            for s in info["sections"]:
                if short_section(s["title"]) == sec:
                    full = s["title"]
                    break
            para(full or sec, size=14, bold=True, space_after=8)

        # 题干
        qtype = f'（{q["type"]}）' if q["type"] else ""
        para(f'{q["no"]}. {qtype}{q["stem"]}', size=11, space_after=2)
        if q["stem_images"]:
            add_images(q["stem_images"], assets_dir, f"q{q['no']}_stem", max_w=12)

        # 选项
        for letter in sorted(q["options"]):
            para(f'{letter}. {q["options"][letter]}', size=10.5, indent=18, space_after=1)

        # 答案区
        my = q["my_answer"].strip()
        right = q["right_answer"].strip()
        if "\n" not in my and "\n" not in right and (my or right):
            line = f'【正确答案】{right or "（见图片）"}'
            if my:
                line += f'　【我的答案】{my}（{q["verdict"]}）'
            if q["difficulty"]:
                line += f'　【难易度】{q["difficulty"]}'
            if q["score"]:
                line += f'　【得分】{q["score"]} 分'
            para(line, size=10, bold=False, color="C00000", space_after=1)
        else:
            # 多行答案（填空题/简答题）
            if right:
                para(f'【正确答案】（{q["verdict"]}）' + (f'　【得分】{q["score"]} 分' if q["score"] else "") +
                     (f'　【难易度】{q["difficulty"]}' if q["difficulty"] else ""), size=10, color="C00000", space_after=1)
                for ln in right.split("\n"):
                    para(ln, size=10, color="C00000", indent=18, space_after=0, mono=(q["type"] in ("简答题", "编程题", "程序题")))
            else:
                head = f'【正确答案】（{q["verdict"]}）'
                if q["score"]:
                    head += f'　【得分】{q["score"]} 分'
                para(head, size=10, color="C00000", space_after=1)
            if q["right_images"]:
                add_images(q["right_images"], assets_dir, f"q{q['no']}_right", max_w=13.5)
            if my:
                para('【我的答案】', size=10, color="1F4E79", space_after=1)
                is_code = q["type"] in ("简答题", "编程题", "程序题")
                for ln in my.split("\n"):
                    para(ln, size=9.5 if is_code else 10.5, color="1F4E79", indent=18, space_after=0, mono=is_code)
                if q["my_images"]:
                    add_images(q["my_images"], assets_dir, f"q{q['no']}_my", max_w=12)

        if q["knowledge"]:
            para(f'【知识点】{q["knowledge"]}', size=10, color="1F4E79", space_after=1)
        if q["analysis"]:
            para(f'【答案解析】{q["analysis"]}', size=10, color="404040", space_after=2)
            if q["analysis_images"]:
                add_images(q["analysis_images"], assets_dir, f"q{q['no']}_ana", max_w=12)
        para("", size=4, space_after=4)

    doc.save(path)


# ============================================================ 主流程
def sanitize(title):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", title or "").strip("_") or "学习通试题"


def run(url, cookie="", out_dir=None, want_xlsx=True, want_docx=True, log=print):
    """抓取并导出。返回 (info, items, 生成文件列表, xlsx数据备用)。"""
    base_dir = Path(out_dir) if out_dir else Path(__file__).resolve().parent / "导出试题"
    base_dir = base_dir.resolve()
    base_dir.mkdir(parents=True, exist_ok=True)

    ck = resolve_cookie(cookie)
    sess = make_session(ck)
    log(f"[i] 正在获取页面：{url[:110]}…")
    r = fetch_page(sess, url)
    log(f"[i] HTTP {r.status_code}，{len(r.text):,} 字符")
    if r.status_code != 200 or len(r.text) < 3000:
        raise RuntimeError(f"页面获取失败（HTTP {r.status_code}）")
    if "login" in r.url.lower() and "exam" not in r.url.lower() and "work" not in r.url.lower():
        raise RuntimeError("被重定向到登录页：Cookie 已失效，请重新获取 Cookie")

    soup = BeautifulSoup(r.text, "lxml")
    info, items = parse_page(soup, r.url)
    if not items:
        raise RuntimeError("没解析到题目：请确认打开的是「考试详情」或「作业详情」页面，且 Cookie 有效")
    log(f'[i] 识别为「{info["kind"]}」：{info["title"]}，共 {len(items)} 题，'
        f'题型：' + "、".join(f"{k}×{v}" for k, v in _count_types(items).items()))

    safe = sanitize(info["title"])
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    assets_dir = base_dir / "图片" / f"{safe}_{stamp}"
    made = []

    if want_xlsx:
        xlsx = base_dir / f"{safe}_试题_{stamp}.xlsx"
        # 先把答案图片落盘，供 xlsx 填路径
        rel_map = {}
        for q in items:
            for u in q["right_images"] + q["my_images"] + q["stem_images"]:
                if u in rel_map:
                    continue
                res = download_images([u], assets_dir, sess, prefix=f"q{q['no']}")
                for _, pth in res:
                    if pth:
                        try:
                            rel_map[u] = str(Path(pth).relative_to(base_dir)).replace("\\", "/")
                        except Exception:
                            rel_map[u] = str(pth)
        export_xlsx(info, items, xlsx, image_rel=rel_map)
        made.append(xlsx)
    if want_docx:
        docx_path = base_dir / f"{safe}_试题_{stamp}.docx"
        export_docx(info, items, docx_path, sess=sess, assets_dir=assets_dir)
        made.append(docx_path)

    for p in made:
        log(f"[✔] 已导出：{p}（{p.stat().st_size:,} 字节）")
    return info, items, made


def _count_types(items):
    d = {}
    for q in items:
        d[q["type"] or "其他"] = d.get(q["type"] or "其他", 0) + 1
    return d


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description="学习通试题导出（支持「考试详情」和「作业详情」页面）")
    ap.add_argument("url", nargs="?", default="", help="考试详情或作业详情页面网址")
    ap.add_argument("--cookie", default="", help="学习通 Cookie（默认自动读取配置/浏览器）")
    ap.add_argument("-o", "--out", default="", help="输出目录")
    ap.add_argument("--no-xlsx", action="store_true")
    ap.add_argument("--no-docx", action="store_true")
    args = ap.parse_args(argv)
    if not args.url:
        args.url = input("请粘贴页面网址：").strip()
    if not args.url:
        print("[✘] 没有网址")
        return 2
    try:
        run(args.url, cookie=args.cookie, out_dir=args.out,
            want_xlsx=not args.no_xlsx, want_docx=not args.no_docx)
    except Exception as e:
        print(f"[✘] 出错：{type(e).__name__}: {e}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
