# -*- coding: utf-8 -*-
"""
build_pptx.py — 北京高中地理「讲义 → 课件」渲染引擎（几何复刻模式，严格对齐参考PPT排版）

核心思路：参考PPT 是人工逐页排版(字号恒 sz20，材料宽/题干Y/图位逐页不同)。
extract_layout.py 已 harvest 全79页每个元素的精确坐标(layout.json)。本引擎按页序 1:1
把「讲义内容 + 参考PPT主观答案 + AI选择答案」回填进参考PPT 每页的精确坐标框：
  · 字号固定取自 layout(恒 sz20)，不做自适应缩放 → 杜绝"忽大忽小"
  · 图按参考PPT 的图矩形放、星按参考PPT 星原位放 → 不重叠/不出框
  · 以参考PPT 为底板继承母版(蓝边框/logo/老师立绘)

输入：--content --answers [--ai] --layout(必需,几何) --style --ref(底板) -o
页序(与参考PPT一致)：封面 → [考点分隔 → [难度档分隔 → 题(选择:题页+揭示页 / 主观:题页+答案页)]]
"""
import argparse, json, re
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from lxml import etree

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
STYLE = {}
IMG_BASE = Path(".")
BLANK_LAYOUT = None
STAR_BLUE = "4B8DB5"
CIRC = "①②③④⑤⑥⑦⑧⑨⑩"


def Sx(key):
    return STYLE["styles"].get(key, {})


# ════════ 文本/图/形状 基础 ════════
def _set_font(run, st, sz_override=None):
    sz = sz_override if sz_override is not None else st.get("sz")
    if sz is not None:
        run.font.size = Pt(sz)
    if st.get("bold") is not None:
        run.font.bold = st["bold"]
    if st.get("color"):
        run.font.color.rgb = RGBColor.from_string(st["color"])
    ea, latin = st.get("ea"), st.get("latin") or st.get("ea")
    rpr = run._r.get_or_add_rPr()
    for tag, v in (("ea", ea), ("latin", latin), ("cs", ea)):
        if v:
            e = rpr.find(f"{{{A_NS}}}{tag}")
            if e is None:
                e = etree.SubElement(rpr, f"{{{A_NS}}}{tag}")
            e.set("typeface", v)


def textbox(slide, box, paras, anchor=None):
    """box={L,T,W,H[,sz]}。paras=[(key,text)] 或 [[(key,text),...]]。字号固定(box.sz 优先于样式表)，不自适应。"""
    bx = slide.shapes.add_textbox(Inches(box["L"]), Inches(box["T"]),
                                  Inches(box["W"]), Inches(box["H"]))
    tf = bx.text_frame
    tf.word_wrap = True
    if anchor:
        tf.vertical_anchor = anchor
    sz_ov = box.get("sz")
    first = True
    for item in paras:
        runs = item if isinstance(item, list) else [item]
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        st0 = Sx(runs[0][0])
        p.alignment = ALIGN.get(st0.get("align", "left"), PP_ALIGN.LEFT)
        if st0.get("ls") is not None:
            p.line_spacing = st0["ls"]          # 行距(参考PPT 正文恒1.5倍,页码/答案标题1.0)
        for key, text in runs:
            if not text:
                continue
            r = p.add_run(); r.text = text
            # 星/AI注释保留自身字号；正文统一用 box.sz(参考PPT恒20)
            use = None if key in ("stars", "ai_note") else sz_ov
            _set_font(r, Sx(key), use)
    return bx


def add_image(slide, path, box):
    rp = path if Path(path).is_absolute() else (IMG_BASE / path)
    if not Path(rp).exists():
        return
    bw, bh = box["W"], box["H"]
    try:
        from PIL import Image
        iw, ih = Image.open(rp).size
        ar = iw / ih
    except Exception:
        ar = bw / bh
    if ar >= bw / bh:
        w, h = bw, bw / ar
    else:
        w, h = bh * ar, bh
    L = box["L"] + (bw - w) / 2
    T = box["T"] + (bh - h) / 2
    slide.shapes.add_picture(str(rp), Inches(L), Inches(T), Inches(w), Inches(h))


def add_star(slide, box):
    sp = slide.shapes.add_shape(MSO_SHAPE.STAR_5_POINT, Inches(box["L"]), Inches(box["T"]),
                                Inches(box["W"]), Inches(box["H"]))
    sp.fill.solid(); sp.fill.fore_color.rgb = RGBColor.from_string(STAR_BLUE)
    sp.line.fill.background()


def set_notes(slide, text):
    if text:
        slide.notes_slide.notes_text_frame.text = text


def blank(prs):
    lay = BLANK_LAYOUT if BLANK_LAYOUT is not None else prs.slide_layouts[6]
    s = prs.slides.add_slide(lay)
    for ph in list(s.placeholders):
        ph._element.getparent().remove(ph._element)
    return s


# ════════ 默认槽位(当某页 layout 缺某角色时兜底) ════════
DEF = {
    "page": {"L": 8.77, "T": 0.22, "W": 1.07, "H": 0.26},
    "center": {"L": 0.5, "T": 3.25, "W": 9.0, "H": 1.01},
    "source": {"L": 0.17, "T": 0.55, "W": 6.66, "H": 0.60},
    "material": {"L": 0.17, "T": 1.02, "W": 9.67, "H": 2.4},
    "stem": {"L": 0.31, "T": 3.52, "W": 9.38, "H": 3.4},
    "ans_label": {"L": 0.73, "T": 2.46, "W": 6.93, "H": 0.44},
    "ans_body": {"L": 0.73, "T": 2.90, "W": 8.92, "H": 4.0},
    "image": {"L": 6.18, "T": 1.19, "W": 3.50, "H": 2.32},
}


def role_box(lay, role, sz=20):
    b = (lay.get("roles", {}) or {}).get(role)
    if not b:
        b = dict(DEF[role])
    b = dict(b)
    b.setdefault("sz", sz)
    return b


# ════════ 渲染单页(content + 参考几何) ════════
def render(prs, spec, lay):
    s = blank(prs)
    roles = lay.get("roles", {})
    # 页码标
    if spec.get("page"):
        textbox(s, role_box(lay, "page", 10), [("page_label", f"讲义第{spec['page']:03d}页")])
    kind = spec["kind"]

    if kind == "center":
        box = role_box(lay, "center", 36)
        textbox(s, box, [(spec["style"], spec["text"])], anchor=MSO_ANCHOR.MIDDLE)
        return s

    if spec.get("source"):
        textbox(s, role_box(lay, "source"), [("source", spec["source"])])

    # 图（按参考PPT 图矩形逐张放；数量不匹配时尽量对齐前N张）
    imgs = spec.get("images", [])
    img_boxes = lay.get("images", []) or [DEF["image"]]
    for k, im in enumerate(imgs):
        add_image(s, im, img_boxes[k] if k < len(img_boxes) else img_boxes[-1])
    # 难度星：内联在题干首行末尾(蓝色文字,属文本流,永不与选项重叠)；星数按参考逐页(基础3/能力4)
    star_n = len(lay.get("stars", [])) or 3
    stars_run = ("stars", "  " + "★" * star_n)

    if kind in ("choice_q", "choice_reveal"):
        if spec.get("material"):
            textbox(s, role_box(lay, "material"), [("material", "\n".join(spec["material"]))])
        reveal = (kind == "choice_reveal")
        ans_letter = (spec.get("answer") or "").strip()[:1] if reveal else ""
        lines = spec["stem"].split("\n")
        paras = [[("stem", lines[0]), stars_run]]   # 题干首行末尾内联难度星
        for ln in lines[1:]:
            paras.append(("stem", ln))
        # 选项横向分组(对齐参考PPT,避免竖排出框)：按最长选项内容长度定每行个数
        opts = spec.get("options", [])
        def _olen(o):
            return len(re.sub(r'\s', '', re.sub(r'^[A-D][．.、]\s*', '', o)))
        maxL = max((_olen(o) for o in opts), default=0)
        per = 4 if maxL <= 4 else (2 if maxL <= 9 else 1)
        sep = "\t\t" if per == 4 else ("\t\t\t" if per == 2 else None)
        for i in range(0, len(opts), per):
            row = []
            for j, opt in enumerate(opts[i:i + per]):
                if j > 0 and sep:
                    row.append(("option", sep))
                key = "answer_correct" if (reveal and opt[:1] == ans_letter) else "option"
                row.append((key, opt))
            paras.append(row)
        textbox(s, role_box(lay, "stem"), paras)
        if reveal:
            ana = spec.get("analysis", "")
            set_notes(s, f"【AI生成·待师审】答案：{spec.get('answer','')}\n解析：{ana}"
                      if spec.get("answer") else "【待补充AI答案】")
        return s

    if kind == "essay_q":
        if spec.get("material"):
            mat = list(spec["material"]); mat[0] = f'{spec["n"]}．{mat[0]}'
            textbox(s, role_box(lay, "material"), [("material", "\n".join(mat))])
        elines = spec["substem"].split("\n")
        epar = [[("stem", elines[0]), stars_run]] + [("stem", x) for x in elines[1:]]
        textbox(s, role_box(lay, "stem"), epar)
        return s

    if kind == "essay_a":
        label = [("answer_label", "参考答案")]
        if spec.get("is_ai"):
            label.append(("ai_note", "  " + STYLE.get("ai_note_text", "")))
        textbox(s, role_box(lay, "ans_label"), [label])
        textbox(s, role_box(lay, "ans_body"), [("answer_body", spec.get("answer") or "（待补充）")])
        return s
    return s


# ════════ 内容序列(与参考PPT 页序一致) ════════
def norm(s):
    s = (s or "").split("\n")[0]
    s = re.sub(r'[（(]\s*\d+\s*分\s*[)）]', '', s)
    s = re.sub(r'^[(（]\s*\d+\s*[)）]', '', s.strip())
    return re.sub(r'[\s　()（）。，、；：;:.,]', '', s)


def build_pages(content, answers, ai):
    essay_idx = {(a.get("source"), a.get("stem_norm")): a for a in answers.get("essay_answers", [])}
    page_map = answers.get("page_by_source", {})
    ai_idx = {(x.get("source"), norm(x.get("stem", ""))): x for x in (ai or {}).get("choice_answers", [])}
    pages = []
    C = content
    cover = f'{C.get("lecture_no","")}  {C.get("subject","")}{C.get("title","")}'.strip()
    pages.append({"kind": "center", "style": "cover_title", "text": cover, "role_kind": "center"})
    KD_CN = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十"]
    for ki, kd in enumerate(C["kaodian"]):
        pages.append({"kind": "center", "style": "kaodian_title",
                      "text": f'考点{KD_CN[ki]}   {kd["name"]}'})
        n = 0
        for tier in kd["tiers"]:
            pages.append({"kind": "center", "style": "tier_title", "text": tier["name"]})
            for q in tier["questions"]:
                page = page_map.get(q.get("source"))
                if q["qtype"] == "choice":
                    for sub in q["subqs"]:
                        n += 1
                        stem = re.sub(r'^[(（]\s*\d+\s*[)）]\s*', f'{n}．', sub["stem"])
                        ai_a = ai_idx.get((q.get("source"), norm(sub["stem"]))) or {}
                        base = {"source": q.get("source"), "material": q.get("material"),
                                "images": q.get("images", []), "stem": stem,
                                "options": sub.get("options", []), "page": page}
                        pages.append({**base, "kind": "choice_q"})
                        pages.append({**base, "kind": "choice_reveal",
                                      "answer": ai_a.get("answer", ""),
                                      "analysis": ai_a.get("analysis", "")})
                else:
                    n += 1
                    for sub in q["subqs"]:
                        pages.append({"kind": "essay_q", "n": n, "source": q.get("source"),
                                      "material": q.get("material"), "images": q.get("images", []),
                                      "substem": sub["stem"], "page": page})
                        a = essay_idx.get((q.get("source"), norm(sub["stem"])))
                        pages.append({"kind": "essay_a", "page": page,
                                      "answer": a["answer"] if a else None, "is_ai": a is None})
    return pages


def setup(ref):
    global BLANK_LAYOUT
    if ref and Path(ref).exists():
        prs = Presentation(ref)
        lst = prs.slides._sldIdLst
        for sid in list(lst):
            try:
                prs.part.drop_rel(sid.get(qn('r:id')))
            except KeyError:
                pass
            lst.remove(sid)
        BLANK_LAYOUT = next((l for l in prs.slide_layouts if l.name == "空白"), prs.slide_layouts[6])
    else:
        prs = Presentation(); BLANK_LAYOUT = None
    prs.slide_width = Inches(STYLE["page"]["w_in"])
    prs.slide_height = Inches(STYLE["page"]["h_in"])
    return prs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--content", required=True)
    ap.add_argument("--answers", required=True)
    ap.add_argument("--ai", default=None)
    ap.add_argument("--layout", required=True, help="extract_layout.py 产出的几何 layout.json")
    ap.add_argument("--ref", default=None, help="参考PPT作底板(继承母版边框/logo/老师立绘)")
    ap.add_argument("--style", required=True)
    ap.add_argument("-o", "--out", required=True)
    a = ap.parse_args()
    global STYLE, IMG_BASE
    STYLE = json.load(open(a.style, encoding="utf-8"))
    IMG_BASE = Path(a.content).resolve().parent
    content = json.load(open(a.content, encoding="utf-8"))
    answers = json.load(open(a.answers, encoding="utf-8"))
    ai = json.load(open(a.ai, encoding="utf-8")) if a.ai and Path(a.ai).exists() else None
    layout = json.load(open(a.layout, encoding="utf-8"))

    pages = build_pages(content, answers, ai)
    if len(pages) != len(layout):
        print(f"⚠️ 页数不匹配：内容{len(pages)}页 vs 参考几何{len(layout)}页 —— 多出的页用兜底槽位")
    prs = setup(a.ref)
    structure = []
    for i, spec in enumerate(pages):
        lay = layout[i] if i < len(layout) else {"roles": {}, "images": [], "stars": []}
        render(prs, spec, lay)
        structure.append({"idx": i, "kind": spec["kind"], "ref_kind": lay.get("kind"),
                          "page": spec.get("page"), "answer": spec.get("answer")})
    Path(a.out).parent.mkdir(parents=True, exist_ok=True)
    prs.save(a.out)
    Path(Path(a.out).parent / "slide_structure.json").write_text(
        json.dumps(structure, ensure_ascii=False, indent=2), encoding="utf-8")
    from collections import Counter
    c = Counter(s["kind"] for s in structure)
    print(f"✅ 课件 → {a.out}  共 {len(structure)} 页（几何复刻参考PPT）")
    print("   页型:", dict(c))


if __name__ == "__main__":
    main()
