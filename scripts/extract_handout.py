# -*- coding: utf-8 -*-
"""
extract_handout.py — 北京高中地理讲义 docx → content.json（A类内容，100%讲义直出）

地理讲义是「多讲合集」：用 --lecture N 定位「第N讲」区段（标题→下一讲标题）。
区段内只取「会运用」(H2) 的题目（对齐参考PPT：学知识/考情总览知识讲解不进课件）。

结构（已对第2讲验证）：
  第N讲 标题
   └─[H1] 考情总览              ← 跳过(知识图)
   └─[H1] 考点名(考点一/二...)   ← kaodian
       └─[H2] 学知识            ← 跳过(知识讲解,不进参考PPT)
       └─[H2] 会运用            ← 题目区
           └─[H3] 基础巩固/能力拔高/高考演练   ← 难度档 tier
               └─ N【题源】材料... 🖼 (1)小问 A.B.C.D. (2)...   ← 题
题型：小问后有 A./B./C./D. = 选择题(choice)；含「（X分）」无ABCD = 主观题(essay)
分页对齐参考PPT：每个小问拍平成独立题号，每小问=题目页+揭示/答案页(build阶段)

用法: python3 extract_handout.py <讲义.docx> --lecture 2 -o <outdir>
"""
import argparse, json, re, shutil, zipfile
from pathlib import Path
import docx
from docx.oxml.ns import qn
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl
from docx.text.paragraph import Paragraph
from docx.table import Table

OPT_RE = re.compile(r'[A-D][．.、]')
SUBQ_RE = re.compile(r'^[(（](\d+)[)）]\s*(.*)$')
Q_RE = re.compile(r'^(例)?\s*(\d+)\s*【(.+?)】\s*(.*)$')
SCORE_RE = re.compile(r'[（(]\s*\d+\s*分\s*[)）]')
TIERS = ("基础巩固", "能力拔高", "高考演练")


R_EMBED = qn('r:embed')
R_ID = qn('r:id')
R_LINK = qn('r:link')


def para_images(ch, part):
    """抽段内所有图片媒体名。兼容 DrawingML(a:blip@r:embed) 与 VML(v:imagedata@r:id)。
       地理讲义实测为 VML imagedata（GUID 式 rId）。"""
    out = []
    for el in ch.iter():
        for attr in (R_EMBED, R_ID, R_LINK):
            rId = el.get(attr)
            if rId and rId in part.rels:
                tgt = part.rels[rId].target_ref or ""
                if "image" in tgt and tgt not in out:
                    out.append(tgt)
    return out


def load_items(doc):
    """按文档流返回 items：(kind, style, text, [图片媒体内部名 media/imageX.ext])。"""
    part = doc.part
    items = []
    for ch in doc.element.body.iterchildren():
        if isinstance(ch, CT_P):
            p = Paragraph(ch, doc)
            items.append(["p", p.style.name if p.style else "", p.text.strip(),
                          para_images(ch, part)])
        elif isinstance(ch, CT_Tbl):
            t = Table(ch, doc)
            rows = [[c.text.strip() for c in r.cells] for r in t.rows]
            items.append(["t", "", rows, []])
    return items


def export_images(src, outdir):
    """word/media/* → assets/，返回 {媒体内部名(media/imageN.ext): 导出相对路径}。"""
    z = zipfile.ZipFile(src)
    amap = {}
    adir = Path(outdir) / "assets"
    adir.mkdir(parents=True, exist_ok=True)
    for n in z.namelist():
        if n.startswith("word/media/") and "header" not in n and "footer" not in n:
            base = n.split("word/", 1)[1]            # media/imageN.ext
            out = adir / Path(n).name
            with z.open(n) as f, open(out, "wb") as o:
                shutil.copyfileobj(f, o)
            amap[base] = f"assets/{Path(n).name}"
    return amap


def lecture_region(items, lecture_no):
    """定位「第N讲」区段索引区间 [start, end)。支持 第二讲/第一十讲 等中文数字。"""
    NUM = {"零": 0, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6,
           "七": 7, "八": 8, "九": 9, "十": 10}

    def cn2int(s):
        s = s.strip()
        if s.isdigit():
            return int(s)
        if "十" in s:
            a, _, b = s.partition("十")
            return (NUM.get(a, 1) if a else 1) * 10 + (NUM.get(b, 0) if b else 0)
        return NUM.get(s, -1)

    starts = []
    for i, it in enumerate(items):
        if it[0] == "p":
            m = re.match(r'^第([一二三四五六七八九十0-9]+)讲', it[2])
            if m:
                starts.append((i, cn2int(m.group(1)), it[2]))
    for k, (i, n, title) in enumerate(starts):
        if n == lecture_no:
            end = starts[k + 1][0] if k + 1 < len(starts) else len(items)
            return i, end, title
    raise SystemExit(f"未找到第{lecture_no}讲，已发现讲：{[(n,t[:18]) for _,n,t in starts]}")


def split_options(line):
    """一行含多选项(A．x  B．y …)→拆成列表；否则返回 [整行]。"""
    if len(OPT_RE.findall(line)) < 2:
        return [line.strip()]
    parts, idxs = [], [m.start() for m in OPT_RE.finditer(line)]
    for j, s in enumerate(idxs):
        e = idxs[j + 1] if j + 1 < len(idxs) else len(line)
        seg = line[s:e].strip()
        if seg:
            parts.append(seg)
    return parts


def parse_question_block(paras, src, material_head):
    """paras=题块内除题源行外的段落文本列表。返回 (qtype, material, subqs)。
       subqs=[{stem, options:[...]}], 选择题 options 非空。"""
    material = [material_head] if material_head else []
    subq_idx = [i for i, t in enumerate(paras) if SUBQ_RE.match(t)]
    subqs = []
    if subq_idx:
        material += [t for t in paras[:subq_idx[0]] if t]
        for k, si in enumerate(subq_idx):
            ei = subq_idx[k + 1] if k + 1 < len(subq_idx) else len(paras)
            m = SUBQ_RE.match(paras[si])
            stem_lines, options = [paras[si]], []
            for t in paras[si + 1:ei]:
                if not t:
                    continue
                if len(OPT_RE.findall(t)) >= 1 and OPT_RE.match(t):
                    options += split_options(t)
                else:
                    stem_lines.append(t)
            subqs.append({"stem": "\n".join(stem_lines).strip(), "options": options})
    else:
        # 无编号小问：主观题单问(例3型) — 末尾含「X分」的行作 stem，其余作材料
        q_line = next((t for t in reversed(paras) if SCORE_RE.search(t)), "")
        for t in paras:
            if t == q_line:
                continue
            if t:
                material.append(t)
        if q_line:
            subqs.append({"stem": q_line.strip(), "options": []})
    qtype = "choice" if any(q["options"] for q in subqs) else "essay"
    return qtype, [m for m in material if m], subqs


def parse_lecture(items, start, end, amap):
    title_line = items[start][2]
    m = re.match(r'^第[一二三四五六七八九十0-9]+讲\s*(?:【(.+?)】)?\s*(.*)$', title_line)
    subject = f"【{m.group(1)}】" if m and m.group(1) else ""
    title = (m.group(2).strip() if m else title_line)
    C = {"lecture_no": title_line.split()[0] if title_line.split() else "第X讲",
         "subject": subject, "title": title, "grade": "高三地理",
         "end": {"big": "本节课结束", "small": "下节课我们\n再见啦～"},
         "kaodian": []}

    seg = items[start:end]
    # 标注层级：H1=考点(排除考情总览), H2=会运用门, H3=难度档
    cur_kd = None        # 当前考点 dict
    in_huiyong = False   # 是否在「会运用」子树
    cur_tier = None      # 当前难度档
    cur_q = None         # 当前题块缓存
    pending = []         # 当前题块的段落缓存

    def flush_q():
        nonlocal cur_q, pending
        if cur_q is not None:
            qt, mat, subqs = parse_question_block(
                pending, cur_q["source"], cur_q.pop("_head", ""))
            cur_q["qtype"] = qt
            cur_q["material"] = mat
            cur_q["subqs"] = subqs
            cur_tier["questions"].append(cur_q)
        cur_q, pending = None, []

    for it in seg[1:]:
        kind, style, text, imgs = it
        if kind == "t":
            # 表格暂存到当前题材料(地理题块极少用表，留接口)
            if cur_q is not None and isinstance(text, list):
                pending.append("【表】" + " / ".join(text[0]) if text and text[0] else "【表】")
            continue
        st = style or ""
        if st.startswith("Heading 1"):
            flush_q()
            in_huiyong = False
            cur_tier = None
            if text and text != "考情总览":
                cur_kd = {"name": text, "tiers": []}
                C["kaodian"].append(cur_kd)
            else:
                cur_kd = None
            continue
        if st.startswith("Heading 2"):
            flush_q()
            in_huiyong = (text == "会运用")
            cur_tier = None
            continue
        if st.startswith("Heading 3"):
            flush_q()
            if in_huiyong and cur_kd is not None and text in TIERS:
                cur_tier = {"name": text, "questions": []}
                cur_kd["tiers"].append(cur_tier)
            else:
                cur_tier = None
            continue
        # 正文段落：仅在 会运用→难度档 内处理
        if not (in_huiyong and cur_tier is not None):
            continue
        qm = Q_RE.match(text) if text else None
        if qm:
            flush_q()
            cur_q = {"no": qm.group(2), "is_example": bool(qm.group(1)),
                     "source": qm.group(3).strip(), "images": [],
                     "_head": qm.group(4).strip()}
            pending = []
            for im in imgs:
                if im in amap:
                    cur_q["images"].append(amap[im])
        elif cur_q is not None:
            if text:
                pending.append(text)
            for im in imgs:
                if im in amap and amap[im] not in cur_q["images"]:
                    cur_q["images"].append(amap[im])
    flush_q()
    return C


def flatten_count(C):
    """统计拍平后的小问数(=参考PPT两页式的题数)。"""
    n = 0
    for kd in C["kaodian"]:
        for tr in kd["tiers"]:
            for q in tr["questions"]:
                n += max(1, len(q["subqs"]))
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--lecture", type=int, required=True, help="第几讲(阿拉伯数字)")
    ap.add_argument("-o", "--outdir", required=True)
    a = ap.parse_args()
    outdir = Path(a.outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    doc = docx.Document(a.src)
    items = load_items(doc)
    s, e, title = lecture_region(items, a.lecture)
    amap = export_images(a.src, outdir)
    C = parse_lecture(items, s, e, amap)
    (outdir / "content.json").write_text(
        json.dumps(C, ensure_ascii=False, indent=2), encoding="utf-8")
    nq = sum(len(t["questions"]) for kd in C["kaodian"] for t in kd["tiers"])
    print(f"✅ content.json → {outdir/'content.json'}")
    print(f"   讲：{C['lecture_no']} {C['subject']}{C['title']}")
    for kd in C["kaodian"]:
        tiers = "; ".join(f"{t['name']}×{len(t['questions'])}" for t in kd["tiers"])
        print(f"   考点「{kd['name']}」: {tiers}")
    print(f"   题块数={nq}，拍平小问数(≈两页式题数)={flatten_count(C)}，导出图片={len(amap)}")


if __name__ == "__main__":
    main()
