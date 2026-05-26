"""
解析PPT模板的版式结构和Word讲义的章节结构。
输出供Claude确认映射关系的结构化报告。

用法：
    python3 parse_template.py 正课ppt模板.pptx 讲义.docx
"""
import os, sys, re
from pptx import Presentation
from docx import Document

SECTION_KEYWORDS = [
    "你知道吗","学习指南","探索任务","学一学","做一做","例题",
    "补充题","我也会","本讲巩固","思维挑战","知识回顾",
    "榜上有名","前情提要","新知速递","真题速递","计算比拼",
    "学习预告","模块",
]

PH_TYPE_NAMES = {
    1:"BODY", 2:"CHART", 3:"CLIP_ART", 4:"ORG_CHART", 5:"OBJECT",
    7:"PICTURE", 10:"TITLE", 11:"CENTER_TITLE", 12:"SUBTITLE",
    13:"DATE", 14:"FOOTER", 15:"SLIDE_NUMBER",
}

def parse_template(pptx_path):
    prs = Presentation(pptx_path)
    w, h = prs.slide_width, prs.slide_height
    layouts = []
    for layout in prs.slide_layouts:
        phs = []
        for ph in layout.placeholders:
            tf = ph.placeholder_format
            phs.append({
                "idx":   tf.idx,
                "type":  PH_TYPE_NAMES.get(tf.type, f"TYPE_{tf.type}"),
                "left%": round(ph.left/w*100,1) if ph.left is not None else None,
                "top%":  round(ph.top/h*100,1)  if ph.top  is not None else None,
                "w%":    round(ph.width/w*100,1) if ph.width is not None else None,
                "h%":    round(ph.height/h*100,1)if ph.height is not None else None,
            })
        phs.sort(key=lambda p: p["idx"])
        layouts.append({"name": layout.name, "placeholders": phs})
    return layouts

def parse_word_sections(docx_path):
    doc = Document(docx_path)
    found, seen = [], set()
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text: continue
        is_heading = para.style and para.style.name.startswith("Heading")
        for kw in SECTION_KEYWORDS:
            if kw in text and kw not in seen:
                seen.add(kw)
                found.append({"keyword": kw, "sample": text[:60], "heading": is_heading})
    return found

def print_report(pptx_path, docx_path):
    print(f"\n{'═'*70}")
    print(f"模板解析报告  |  {os.path.basename(pptx_path)}  +  {os.path.basename(docx_path)}")
    print(f"{'═'*70}")

    layouts = parse_template(pptx_path)
    print(f"\n▶ 版式列表（共 {len(layouts)} 个）")
    for L in layouts:
        ph_str = "  ".join(
            f"ph[{p['idx']}]={p['type']}({p['w%']}%×{p['h%']}%@{p['left%']}%,{p['top%']}%)"
            for p in L["placeholders"]
        )
        print(f"  {L['name']}")
        print(f"    {ph_str}" if ph_str else "    （无占位符）")

    sections = parse_word_sections(docx_path)
    print(f"\n▶ 讲义章节（按出现顺序）")
    for s in sections:
        flag = "[标题]" if s["heading"] else "      "
        print(f"  {flag} {s['keyword']:12s} → {s['sample']}")

    layout_names = [L["name"] for L in layouts]
    print(f"\n▶ 候选映射（基于名称推断，需Claude结合需求文档确认）")
    for s in sections:
        kw = s["keyword"]
        candidates = [n for n in layout_names if kw in n]
        if candidates:
            print(f"  {kw:12s} → {candidates}")
        else:
            print(f"  {kw:12s} → ⚠ 无直接匹配，需人工指定")

    print(f"\n{'═'*70}")

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("用法: python3 parse_template.py <模板.pptx> <讲义.docx>")
        sys.exit(1)
    print_report(sys.argv[1], sys.argv[2])
