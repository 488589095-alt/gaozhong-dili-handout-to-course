# -*- coding: utf-8 -*-
"""
extract_layout.py — 逐页 harvest 参考PPT 的精确排版几何 → layout.json

参考PPT 是人工逐页排版(非固定模版)：字号恒为 sz20，但材料宽度/题干Y/图位置每页不同
(题干位于图下方，图高不同则题干Y不同；无侧图时材料用满宽)。固定槽位必然重叠/出框。
本脚本把每页每个元素的角色 + 精确坐标(L,T,W,H,sz) harvest 出来，build 按页序 1:1 回填，
实现与参考PPT 像素级一致的排版(不忽大忽小/不重叠/不出框)。

角色判定：page(讲义第N页) / source(题源,含•) / ans_label(参考答案) /
          material(楷体) / stem(中宋,非答案页) / ans_body(中宋,答案页) / image / star

用法: python3 extract_layout.py <参考PPT.pptx> -o <out>/layout.json
"""
import argparse, json, re
from pathlib import Path
from pptx import Presentation
from pptx.util import Emu
from pptx.oxml.ns import qn

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
SRC_RE = re.compile(r'\d{4}\s*[•·]\s*\S')


def geom(sh):
    return {"L": round(Emu(sh.left).inches, 3), "T": round(Emu(sh.top).inches, 3),
            "W": round(Emu(sh.width).inches, 3), "H": round(Emu(sh.height).inches, 3)}


def first_run_ea(sh):
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            rpr = r._r.find(f"{{{A_NS}}}rPr")
            if rpr is not None:
                ea = rpr.find(f"{{{A_NS}}}ea")
                if ea is not None:
                    return ea.get("typeface")
            return r.font.name
    return None


def first_run_sz(sh):
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            if r.font.size:
                return round(r.font.size.pt, 1)
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ppt")
    ap.add_argument("-o", "--out", required=True)
    a = ap.parse_args()
    prs = Presentation(a.ppt)
    pages = []
    for si, s in enumerate(prs.slides):
        texts = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        is_answer = any(sh.text_frame.text.strip() == "参考答案" for sh in texts)
        is_content = any("讲义第" in sh.text_frame.text for sh in texts)
        roles = {}
        images, stars = [], []
        for sh in s.shapes:
            if sh.shape_type == 13:          # picture
                images.append(geom(sh)); continue
            nm = sh.name or ""
            if "星" in nm or "Star" in nm:
                stars.append(geom(sh)); continue
            if not (sh.has_text_frame and sh.text_frame.text.strip()):
                continue
            t = sh.text_frame.text.strip()
            ea = first_run_ea(sh) or ""
            box = {**geom(sh), "sz": first_run_sz(sh)}
            if "讲义第" in t and len(t) < 16:
                roles["page"] = box
            elif t == "参考答案":
                roles["ans_label"] = box
            elif SRC_RE.search(t) and len(t) < 40:
                roles["source"] = box
            elif "楷" in ea or "Kai" in ea:
                roles["material"] = box
            elif is_answer:
                roles["ans_body"] = box
            else:
                roles["stem"] = box
        # 页型
        if not is_content:
            kind = "center"          # 封面/考点分隔/难度档分隔(仅一个居中标题)
            ct = next((sh for sh in texts), None)
            if ct:
                roles["center"] = {**geom(ct), "sz": first_run_sz(ct)}
        elif is_answer:
            kind = "essay_a"
        elif "material" in roles and roles.get("stem", {}).get("T", 0) >= 5.5:
            kind = "essay_q"         # 题干在底部(小问)
        else:
            kind = "choice_q"
        pages.append({"idx": si, "kind": kind, "roles": roles,
                      "images": images, "stars": stars})
    Path(a.out).parent.mkdir(parents=True, exist_ok=True)
    Path(a.out).write_text(json.dumps(pages, ensure_ascii=False, indent=2), encoding="utf-8")
    from collections import Counter
    c = Counter(p["kind"] for p in pages)
    print(f"✅ layout.json({len(pages)}页) → {a.out}")
    print("   页型:", dict(c))


if __name__ == "__main__":
    main()
