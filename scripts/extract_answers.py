# -*- coding: utf-8 -*-
"""
extract_answers.py — 从「参考PPT(该讲定稿课件)」harvest 主观题参考答案 + 每题「讲义第NNN页」页码标。

背景：地理讲义(docx/定稿PDF)均无答案；定稿PDF为纯扫描图无文本层。
而参考PPT 是该讲定稿课件，主观题「参考答案」页是现成可抽文本 → harvest 作 A 类真值。
顺带把参考PPT 每页右上的「讲义第NNN页」按题源回填（docx 无页码）。
选择题在参考PPT 无文本答案 → 交由 AI 生成(见 build/ai_scaffold)，本脚本不产出选择题答案。

绑定：答案页紧跟其题目页；题目页含 小问stem+题源+页码 → key=(题源, 规范化stem)。

用法: python3 extract_answers.py <参考PPT.pptx> -o <outdir>/answers.json
"""
import argparse, json, re
from pathlib import Path
from pptx import Presentation

SRC_RE = re.compile(r'\d{4}\s*[•·]\s*\S')          # 题源行: 2024 • 福建龙岩…
PAGE_RE = re.compile(r'讲义第\s*(\d+)\s*页')
SCORE_RE = re.compile(r'[（(]\s*\d+\s*分\s*[)）]')
SUBQ_RE = re.compile(r'^[(（]\s*\d+\s*[)）]')


def norm(s):
    """规范化 stem 用于跨 PPT/docx 匹配：去括号编号/空白/分值/全半角差异。"""
    s = SCORE_RE.sub('', s or '')
    s = re.sub(r'^[(（]\s*\d+\s*[)）]', '', s.strip())
    s = re.sub(r'[\s　()（）。，、；：;:.,]', '', s)
    return s


def slide_texts(slide):
    out = []
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip():
            out.append(sh.text_frame.text.strip())
    return out


def classify(texts):
    """返回 dict: page/source/stem/is_answer/answer。"""
    d = {"page": None, "source": None, "stem": None, "is_answer": False, "answer": None}
    body = []
    for t in texts:
        mp = PAGE_RE.search(t)
        if mp and len(t) < 16:
            d["page"] = int(mp.group(1)); continue
        if t.strip() == "参考答案":
            d["is_answer"] = True; continue
        if SRC_RE.search(t) and len(t) < 40:
            d["source"] = t.strip(); continue
        body.append(t)
    if d["is_answer"]:
        d["answer"] = max(body, key=len) if body else ""
    else:
        # 题目页：小问stem = 含分值或以(N)开头且较短的行；否则最短行
        cands = [t for t in body if SCORE_RE.search(t) or SUBQ_RE.match(t)]
        if cands:
            d["stem"] = min(cands, key=len)
        elif body:
            d["stem"] = min(body, key=len)
    return d


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ppt")
    ap.add_argument("-o", "--out", required=True)
    a = ap.parse_args()
    prs = Presentation(a.ppt)
    answers = []          # [{source, stem, page, answer}]
    page_by_source = {}   # 题源 → 讲义页码(回填choice/essay)
    last_q = None
    for s in prs.slides:
        d = classify(slide_texts(s))
        if d["source"] and d["page"]:
            page_by_source.setdefault(d["source"], d["page"])
        if d["is_answer"]:
            if last_q and d["answer"]:
                answers.append({"source": last_q.get("source"),
                                "stem": last_q.get("stem"),
                                "stem_norm": norm(last_q.get("stem") or ""),
                                "page": last_q.get("page") or d.get("page"),
                                "answer": d["answer"]})
        elif d["stem"]:
            last_q = d
    out = {"essay_answers": answers, "page_by_source": page_by_source}
    Path(a.out).parent.mkdir(parents=True, exist_ok=True)
    Path(a.out).write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"✅ answers.json → {a.out}")
    print(f"   主观题参考答案 harvest×{len(answers)}；页码映射×{len(page_by_source)}")
    for x in answers[:3]:
        print(f"   - [{x['source']}] {(x['stem'] or '')[:24]} → {x['answer'][:30]}…")


if __name__ == "__main__":
    main()
